#!/usr/bin/env python3
"""US pilot valuation. Runs on a saved snapshot, never on live data.

Uses the UK engine's own functions and constants (scripts/valuation.py and
scripts/signals.py, both unchanged), so the lens is the same in both markets.
What differs from the engine's present US route:
  1. business-type blend instead of the winsorised mean
  2. US financials use the financial models
  3. foreign reporters' statements are converted to dollars (Yahoo already
     gives EPS in dollars for US listings, see check_eps_currency in the tests)
  4. entry test: three positive FCF years (non-financials) and positive
     trailing EPS, else "Not rated"
  5. analyst consensus is never used
Stock based compensation is reported as a side test, not deducted.

Usage: python us/us_model.py us/snapshots/2026-12-25.json
"""
import json, sys
from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
sys.path[:0] = [str(HERE), str(HERE.parent / "scripts")]
import signals as S
import valuation as V
from universe import (ARCHETYPE_OVERRIDE, BIG_NAMES, HOLDINGS, NO_METHOD,
                      NONFINANCIAL, PAIRS, UK_TICKERS, US_TICKERS)

NAN = float("nan")


def ok(v):
    return v is not None and v == v and v > 0


class SnapTicker:
    """Stands in for yf.Ticker, serving the snapshot."""
    data = {}

    def __init__(self, ticker):
        self._d = self.data[ticker]
        self.info = self._d["info"]

    def _df(self, key):
        rows = self._d[key]
        cols = sorted({c for r in rows.values() for c in r}, reverse=True)
        return pd.DataFrame([[r.get(c, NAN) for c in cols] for r in rows.values()],
                            index=list(rows), columns=pd.to_datetime(cols))

    cashflow = property(lambda s: s._df("cashflow"))
    balance_sheet = property(lambda s: s._df("balance_sheet"))
    income_stmt = property(lambda s: s._df("income_stmt"))


def to_usd_rate(currency, fx):
    """Dollars per unit of the reporting currency."""
    c = (currency or "USD").upper()
    if c == "USD":
        return 1.0
    rate = fx.get(f"{c}USD=X")
    if not rate:
        raise ValueError(f"no {c}/USD rate in the snapshot")
    return rate


def fcf_years(stock):
    """Up to three years of FCF to equity, newest first, on the engine's
    definition for US GAAP filers (OCF less capex; interest is inside OCF).
    Interest booked in financing is deducted, as in get_fcf_per_share()."""
    cf = stock.cashflow
    find = lambda *w: next((l for l in cf.index if all(x in l.lower() for x in w)), None)
    # Newest wins: Yahoo can leave a stale "Operating Cash Flow" row (KTOS stops
    # at 2021) while the continuing-operations row is up to date.
    rows = [l for l in ("Operating Cash Flow", "Cash Flow From Continuing Operating Activities")
            if l in cf.index and cf.loc[l].notna().any()]
    if not rows:
        return [], []
    ocf = max(rows, key=lambda l: cf.loc[l].dropna().index.max())
    capex = find("capital", "expenditure")
    o = cf.loc[ocf].dropna().iloc[:3]
    pick = lambda l: (cf.loc[l].reindex(o.index).fillna(0) if l else pd.Series(0.0, index=o.index))
    paid, rec = find("interest paid", "cff"), find("interest received", "cfi")
    f = o - pick(capex).abs() - pick(paid).abs() + (pick(rec).abs() if paid else 0)
    sbc = pick("Stock Based Compensation" if "Stock Based Compensation" in cf.index else None)
    return [float(x) for x in f], [float(x) for x in sbc]


def dividend(info, price):
    """Engine's dividend chain: rate, else yield x price cross-checked with trailing."""
    if info.get("dividendRate"):
        return info["dividendRate"]
    a = (info.get("dividendYield") or 0) / 100 * price
    b = info.get("trailingAnnualDividendRate") or 0
    if a and b:
        return min(a, b) if max(a, b) / min(a, b) > 1.25 else a
    return a or b


def value(tk, fx):
    st = SnapTicker(tk)
    i = st.info
    price = i.get("currentPrice") or i["regularMarketPrice"]
    sector, industry = i.get("sector") or "", i.get("industry") or ""
    rate = to_usd_rate(i.get("financialCurrency"), fx)
    shares = i.get("sharesOutstanding") or 0
    # Dual-class companies: sharesOutstanding is one class, the statements cover all.
    implied = i.get("impliedSharesOutstanding") or 0
    if implied > shares * 1.02:
        shares = implied
    conv = lambda v: v * rate if v is not None else None
    fwd, trail = i.get("forwardEps"), i.get("trailingEps")   # dollars already
    div = dividend(i, price)
    beta = i.get("beta") or 1.0
    r = {"ticker": tk, "name": i.get("shortName") or tk, "sector": sector, "industry": industry,
         "price": price, "rate_used": None, "fin_currency": i.get("financialCurrency"),
         "fwd_eps": fwd, "trail_eps": trail, "div": div, "shares": shares, "components": {},
         "target": None, "vr": None, "signal": "Not rated", "method": None, "why": None,
         "implied_g": None, "flags": [], "vr_sbc": None, "fcf_ps": None, "sbc_pct_fcf": None}

    fin = None if tk in NONFINANCIAL else V.get_fin_subsector(tk, sector, industry)
    if tk in NO_METHOD:
        r["why"] = NO_METHOD[tk]
        return r

    # Entry test, on inputs only
    fails = [] if ok(trail) else ["trailing earnings not positive"]
    years, sbc = ([], []) if fin else fcf_years(st)
    if not fin:
        if len(years) < 3:
            fails.append(f"only {len(years)} cash flow years")
        elif min(years) <= 0:
            fails.append("a negative cash flow year in the last three")
    keep, ratio, near = S.eps_guard(fwd, trail)

    if fin:
        ke = V.estimate_ke(beta, False)
        r["rate_used"] = ke
        if fin in V.FIN_BLEND_WEIGHTS:
            comps, target, method, _, _ = V.val_financial_blend(
                fin, ke, conv(i.get("bookValue")), div, trail, fwd)
        elif fin == "Capital Markets":
            nd = (i.get("totalDebt") or 0) - (i.get("totalCash") or 0)
            target, method = V.val_capital_markets(conv(i.get("ebitda")) or NAN, conv(nd), shares)
            comps = {"ev_ebitda": target}
        else:
            d, e, rim, target, method = V.val_other_financial(
                ke, div, trail or NAN, conv(i.get("bookValue")) or NAN, i.get("returnOnEquity") or NAN)
            comps = {"book": rim, "ddm": d, "ern": e}
    else:
        wacc = V.estimate_wacc(beta, False, sector)
        r["rate_used"] = wacc
        dcf = NAN
        if years and shares:
            mean = float(np.mean(years)) * rate / shares
            r["fcf_ps"] = mean
            if mean > 0:
                r["sbc_pct_fcf"] = float(np.mean(sbc)) * rate / shares / mean
                g = V.reverse_dcf_growth(price, mean, wacc)
                r["implied_g"] = None if g != g else g
            if min(years) > 0:
                dcf = V.dcf_value(mean, wacc)
                rs = [years[k] / np.mean(np.delete(years, k)) for k in range(len(years))] if len(years) > 2 else []
                bad = [x for x in rs if x < V.FCF_OUTLIER_LOW or x > V.FCF_OUTLIER_HIGH]
                if bad:
                    r["flags"].append(f"unusual cash flow year ({min(bad, key=lambda x: min(x, 1/x)):.2f}x)")
        ddm = V.ddm_value(div, wacc) if ok(div) and sector not in V.SKIP_DDM_SECTORS else NAN
        epv = V.epv_value(fwd or trail) if keep else NAN
        comps = {"dcf": dcf, "ddm": ddm, "epv": epv}
        arch = NONFINANCIAL.get(tk) or ARCHETYPE_OVERRIDE.get(tk) or V.SECTOR_DEFAULT_ARCHETYPE.get(sector)
        target, method = V.apply_archetype_blend(dcf, ddm, epv, arch) if arch else (NAN, "no archetype")
        if ok(dcf) and ok(target):   # side test: share based pay deducted from cash flow
            after = r["fcf_ps"] * (1 - r["sbc_pct_fcf"])
            t2, _ = V.apply_archetype_blend(V.dcf_value(after, wacc) if after > 0 else NAN, ddm, epv, arch)
            r["vr_sbc"] = round(t2 / price, 2) if ok(t2) else None

    r["components"] = {k: round(float(v), 2) for k, v in comps.items() if ok(v)}
    r["method"] = method
    if near:
        r["flags"].append(f"earnings check borderline ({ratio:.2f}x)")
    if not keep and ok(trail):
        r["flags"].append("earnings model dropped: forecast and past earnings too far apart")
    if ok(target):
        r["target"], r["vr"] = round(float(target), 2), round(float(target) / price, 2)
    if fails:
        r["why"] = "; ".join(fails)
        r["would_be"] = S.raw_signal(r["vr"]) if r["vr"] else None
    elif r["vr"] is None:
        r["why"] = "no model produced a value"
    else:
        r["signal"] = S.raw_signal(r["vr"])
        if S.is_single_source(method) or len(r["components"]) == 1:
            r["flags"].append("rests on one model")
    return r


def engine_replay(tickers, fx):
    """The live engine, untouched, on the same snapshot (baseline and UK side)."""
    V.yf.Ticker = SnapTicker
    V.log = lambda *_: None
    out = {}
    for tk in tickers:
        row = dict(yf_ticker=tk, etoro_ticker=tk, company=tk, sector="", sub_sector=UK_COL_O.get(tk, ""),
                   blend_override="", eps_override_gbp=None)
        out[tk] = V.value_ticker(row, fx["GBPUSD=X"], fx["EURGBP=X"])
    return out


# Tickers sheet col O for the pair companies (read from the live run of 25 Dec 2026)
UK_COL_O = {"BP.L": "Capex cyclical", "SHEL.L": "Capex cyclical", "BATS.L": "Mature compounder",
            "VOD.L": "Restructuring"}


def run(path):
    snap = json.loads(Path(path).read_text(encoding="utf-8"))
    SnapTicker.data = snap["tickers"]
    fx = snap["fx"]
    us = {t: value(t, fx) for t in US_TICKERS if t in snap["tickers"]}
    base = engine_replay([t for t in us], fx)
    uk = engine_replay([t for t in UK_TICKERS if t in snap["tickers"]], fx)
    keys = ("Current Price", "Target Price", "Value_Ratio", "Signal", "FCF_Flag", "Implied_Growth",
            "Int_Val_DCF", "Int Val Div", "Int Val PE")
    slim = lambda d: {k: v and {a: v[a] for a in keys} for k, v in d.items()}
    out = {"snapshot": Path(path).name, "fetched_at": snap["fetched_at"], "us": us,
           "engine_us": slim(base), "engine_uk": slim(uk)}
    # Second ratio, shown beside the signal and never used for it (Neil, 26 Dec 2026):
    # net buybacks added to the dividend model, both markets.
    import buyback_test as B
    second = B.ratios(B.adjusted(snap["tickers"], fx, False), fx)
    for t, r in us.items():
        r["vr_buybacks"] = second[t][0] if r["signal"] != "Not rated" else None
    for t, r in out["engine_uk"].items():
        r["vr_buybacks"] = second[t][0]
    dest = HERE / "results" / Path(path).name
    dest.parent.mkdir(exist_ok=True)
    dest.write_text(json.dumps(out, indent=1, default=float), encoding="utf-8")
    return out


if __name__ == "__main__":
    o = run(sys.argv[1])
    print(f"{'':6}{'price':>9}{'target':>9}{'ratio':>7}  {'signal':12}{'implied':>8}{'SBC':>6}  method / why")
    for t, r in o["us"].items():
        g = f"{r['implied_g']:.0%}" if r["implied_g"] is not None else "-"
        print(f"{t:6}{r['price']:9.2f}{r['target'] or 0:9.2f}{r['vr'] or 0:7.2f}  {r['signal']:12}{g:>8}{r['vr_sbc'] or 0:6.2f}  {r['why'] or r['method']} {r['components']} {r['flags'] or ''}")
