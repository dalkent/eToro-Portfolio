"""
build_site.py — shim for generate_tracker_images.py when daleyvaluations-site
repo is not present (e.g. running from Linux sandbox via Cowork).

Replicates the subset of build_site API that generate_tracker_images.py calls:
  - DEFAULT_DATA_FILE, DEFAULT_PORTFOLIO_FILE
  - load_data(), load_held_tickers(), join_records(), filter_public()
  - fetch_live_prices(), apply_live_prices(), signal_for()
"""
from __future__ import annotations
import json
from datetime import datetime, timezone
from pathlib import Path

import openpyxl

_SCRIPTS_DIR = Path(__file__).resolve().parent
_REPO_DIR    = _SCRIPTS_DIR.parent
_DATA_DIR    = _REPO_DIR / "data"

DEFAULT_DATA_FILE      = str(_DATA_DIR / "eToro_Master.xlsx")
DEFAULT_PORTFOLIO_FILE = str(_DATA_DIR / "combined_portfolio.json")

# 2026-12-02: HOC, ITV, GRG, OXIG, ROR held back from publication after the FTSE 250
# watchlist expansion (single-model or outlier-FCF signals). Remove once reviewed.
# 2026-12-03: VTY held back. Target is a stale analyst consensus (253.8p) after the
# 30 Nov 2026 equity raise warning took the price to ~53p. Remove once the raise is done.
EXCLUDED_TICKERS = {"PSH.L", "III.L", "HOC.L", "ITV.L", "GRG.L", "OXIG.L", "ROR.L", "VTY.L"}
PRICE_CACHE_FILE = _REPO_DIR / ".price_cache.json"
PRICE_CACHE_TTL  = 60  # minutes


import sys
def _load_signals(path):
    """Load signals.py by exact file path, without touching sys.path (adding the
    eToro scripts dir to sys.path made importlib.reload(build_site) in the
    tracker pick up the eToro-side shim instead of this file)."""
    import importlib.util
    if "signals" in sys.modules:
        return sys.modules["signals"]
    p = Path(path) / "signals.py"
    if not p.exists():
        sys.exit(f"ERROR: signals.py not found in {path}. Set ETORO_SCRIPTS_DIR.")
    spec = importlib.util.spec_from_file_location("signals", p)
    mod = importlib.util.module_from_spec(spec)
    sys.modules["signals"] = mod
    spec.loader.exec_module(mod)
    return mod


_signals = _load_signals(_SCRIPTS_DIR)   # single source of the signal rule (2026-10-27)

_CLASS = {"Strong Buy": "strong-buy", "Buy": "buy", "Fair Value": "fair-value",
          "Sell": "sell", "Strong Sell": "strong-sell", "N/A": "na",
          "Under offer": "under-offer"}


def signal_for(vr, method=None, ticker=None):
    """(label, css_class) for the published signal. Rule lives in signals.py;
    ticker enables the under-offer flag (2026-11-16)."""
    label = _signals.signal(vr, method, ticker)
    return label, _CLASS[label]


def load_data(xlsx_path=DEFAULT_DATA_FILE):
    wb   = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    ws_a = wb["Assumptions"]
    gbpusd = 1.34
    for row in ws_a.iter_rows(min_row=3, max_row=6, values_only=True):
        if row[0] == "GBP/USD" and row[1]:
            try: gbpusd = float(row[1])
            except: pass
            break

    ws_t = wb["Tickers"]
    ticker_meta = {}
    for row in ws_t.iter_rows(min_row=2, max_row=400, values_only=True):
        etoro = str(row[3] or "").strip()
        yahoo = str(row[5] or "").strip()
        if not yahoo: continue
        meta = {
            "market":     str(row[6] or "").strip() if len(row) > 6 else "",
            "sector":     str(row[7] or "").strip() if len(row) > 7 else "",
            "asset_type": str(row[8] or "").strip() if len(row) > 8 else "",
        }
        ticker_meta[yahoo] = meta
        if etoro and etoro != yahoo:
            ticker_meta.setdefault(etoro, meta)

    ws_p = wb["Portfolio"]
    portfolio_tickers = set()
    for row in ws_p.iter_rows(min_row=3, max_row=300, values_only=True):
        yahoo = str(row[4] or "").strip()
        if yahoo and yahoo.endswith(".L"):
            portfolio_tickers.add(yahoo)

    stocks = []
    for row in ws_a.iter_rows(min_row=7, max_row=300, values_only=True):
        ticker = row[0]
        if not ticker or not isinstance(ticker, str) or not ticker.endswith(".L"):
            continue
        company     = str(row[1]  or "").strip()
        sector      = str(row[2]  or "").strip()
        beta        = float(row[3])  if row[3]  is not None else None
        wacc        = float(row[4])  if row[4]  is not None else None
        val1        = float(row[8])  if row[8]  is not None else None
        val2        = float(row[9])  if row[9]  is not None else None
        val3        = float(row[10]) if row[10] is not None else None
        blended_gbp = float(row[11]) if row[11] is not None else None
        model       = str(row[12] or "").strip()
        updated     = str(row[13] or "").strip()
        prev_signal = str(row[15] or "").strip()
        curr_signal = str(row[16] or "").strip()
        blended_p   = round(blended_gbp * 100, 1) if blended_gbp else None
        meta        = ticker_meta.get(ticker, {})
        sector_t    = meta.get("sector") or sector
        stocks.append({
            "ticker": ticker, "company": company, "sector": sector,
            "sector_t": sector_t, "market": meta.get("market",""),
            "asset_type": meta.get("asset_type",""), "beta": beta, "wacc": wacc,
            "val1": val1, "val2": val2, "val3": val3,
            "blended_gbp": blended_gbp, "blended_p": blended_p,
            "model": model, "updated": updated,
            "prev_signal": prev_signal, "curr_signal": curr_signal,
            "in_portfolio": ticker in portfolio_tickers,
            "live_price_p": None, "value_ratio": None, "computed_signal": None,
        })
    return {"stocks": stocks, "gbpusd": gbpusd, "portfolio_tickers": portfolio_tickers}


def load_held_tickers(portfolio_file=DEFAULT_PORTFOLIO_FILE):
    """Return set of held Yahoo tickers.
    Primary: combined_portfolio.json (holdings[].yahoo).
    Fallback: eToro_Master.xlsx Portfolio sheet (col index 4 = Yahoo Ticker).
    """
    try:
        with open(portfolio_file, encoding="utf-8") as f:
            raw = f.read().rstrip("\x00\r\n ")
        data = json.loads(raw)
        if isinstance(data, dict) and "holdings" in data:
            tickers = {r.get("yahoo", r.get("ticker","")) for r in data["holdings"] if r.get("yahoo") or r.get("ticker")}
            if tickers:
                return tickers
        if isinstance(data, list):
            tickers = {r.get("ticker","") for r in data if r.get("ticker")}
            if tickers:
                return tickers
    except Exception as e:
        print(f"  combined_portfolio.json unreadable ({e}) — falling back to xlsx Portfolio sheet")

    # Fallback: read Yahoo Ticker column (index 4) from eToro_Master.xlsx Portfolio sheet
    try:
        wb = openpyxl.load_workbook(str(DEFAULT_DATA_FILE), data_only=True)
        ws = wb["Portfolio"]
        tickers = set()
        for row in ws.iter_rows(min_row=3, max_row=300, values_only=True):
            yahoo = str(row[4] or "").strip()
            if yahoo:
                tickers.add(yahoo)
        print(f"  Loaded {len(tickers)} held tickers from xlsx Portfolio sheet.")
        return tickers
    except Exception as e2:
        print(f"  WARNING: xlsx fallback also failed ({e2})")
        return set()


def join_records(data):
    return data["stocks"]


def filter_public(stocks):
    out = []
    for s in stocks:
        if s.get("market") != "FTSE": continue
        if s.get("asset_type") != "Equity": continue
        if s.get("sector_t") == "Corp Bonds": continue
        if not s.get("curr_signal"): continue
        if (s.get("model") or "").strip().lower() == "no valuation": continue
        if s.get("ticker") in EXCLUDED_TICKERS: continue
        out.append(s)
    return out


def _read_price_cache():
    if not PRICE_CACHE_FILE.exists():
        return {}
    try:
        raw = json.loads(PRICE_CACHE_FILE.read_text(encoding="utf-8"))
        cached_at = datetime.fromisoformat(raw.get("cached_at", "2000-01-01T00:00:00+00:00"))
        age_mins  = (datetime.now(timezone.utc) - cached_at).total_seconds() / 60
        if age_mins > PRICE_CACHE_TTL:
            return {}
        return raw.get("prices", {})
    except Exception:
        return {}


_FX_CACHE = {}


def to_pence(yf_ticker, close):
    """Convert a Yahoo close to pence. Most LSE lines quote in GBp, but some
    (e.g. IHG.L since its switch to USD) quote in USD, EUR or GBP. Added 2026-12-03."""
    try:
        cur = (yf_ticker.fast_info.get("currency") or "GBp")
    except Exception:  # noqa: BLE001
        cur = "GBp"
    if cur in ("GBp", "GBX"):
        return round(float(close), 2)
    if cur == "GBP":
        return round(float(close) * 100, 2)
    if cur in ("USD", "EUR"):
        import yfinance as yf
        pair = f"GBP{cur}=X"
        if pair not in _FX_CACHE:
            h = yf.Ticker(pair).history(period="5d").dropna(subset=["Close"])
            _FX_CACHE[pair] = float(h["Close"].iloc[-1]) if not h.empty else None
        fx = _FX_CACHE[pair]
        if fx:
            print(f"  {getattr(yf_ticker, 'ticker', '?')}: quoted in {cur}, converted at {pair} {fx:.4f}")
            return round(float(close) / fx * 100, 2)
    print(f"  WARNING: {getattr(yf_ticker, 'ticker', '?')} quoted in {cur}; price left unconverted")
    return round(float(close), 2)


def fetch_live_prices(stocks, force_refresh=False):
    cache = {} if force_refresh else _read_price_cache()
    tickers_needed = {s["ticker"] for s in stocks}
    prices = {t: cache[t] for t in tickers_needed if t in cache}
    missing = [t for t in tickers_needed if t not in prices]
    if missing:
        try:
            import yfinance as yf
            print(f"  Fetching {len(missing)} prices from Yahoo Finance...")
            for ticker in missing:
                try:
                    _t = yf.Ticker(ticker)
                    hist = _t.history(period="5d").dropna(subset=["Close"])
                    if not hist.empty:
                        prices[ticker] = to_pence(_t, hist["Close"].iloc[-1])
                except Exception as e:
                    print(f"  Failed {ticker}: {e}")
        except ImportError:
            print("  WARNING: yfinance not available")
    covered = sum(1 for t in tickers_needed if t in prices)
    print(f"  Prices: {covered}/{len(tickers_needed)} ({len(tickers_needed)-covered} missing)")
    return prices


def apply_live_prices(stocks, prices):
    for s in stocks:
        p = prices.get(s["ticker"])
        if p is not None:
            s["live_price_p"] = p
        if s.get("live_price_p") and s.get("blended_p") and s["live_price_p"] > 0:
            s["value_ratio"] = round(s["blended_p"] / s["live_price_p"], 3)
        else:
            s["value_ratio"] = None
    return stocks
