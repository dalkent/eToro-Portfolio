#!/usr/bin/env python3
"""
generate_factsheet.py
─────────────────────
Builds the monthly investor Factsheet (desktop + mobile HTML) for the eToro
portfolio and writes it to the Upload folder as a DRAFT for review.

Inputs
  factsheet/returns_history.csv   monthly portfolio returns (%), one row per
                                  complete month, Sep 2022 onwards. Tracked in git.
  factsheet/template_*.html       layout, style and fixed wording of the live
                                  Factsheet with {{PLACEHOLDERS}}.
  data/combined_portfolio.json    holdings snapshot (eToro rows + eToro cash).
  data/etoro_master.json          sector / market per ticker.
  Yahoo Finance (yfinance)        SPY and ISF.L month-end prices + dividends.

New month's return and the eToro risk score come from Neil's eToro profile:
  * --inputs FILE   JSON written by the scheduled task, e.g.
        {"gains": <body of GET /api/v2/portfolios/dalkent13/gain/monthly>,
         "risk_score": 3}
    ("gains" may be the whole response body or just its "gains" list;
     risk_score comes from /api/v2/portfolios/dalkent13/rankings?period=CurrYear)
  * --return PCT    manual override for --month's return (e.g. -3.0)
  * --risk-score N  manual override for the risk score
Only complete months are used: the month the Factsheet is dated in is never
added. Never feed it the connector's rankings-based "summary" figures.

Outputs (UPLOAD_DIR unless --out-dir)
  Dalkent13_Factsheet_DRAFT.html, Dalkent13_Factsheet_mobile_DRAFT.html
  Factsheet change note YYYY-MM-DD.md   (every text/number change vs live)
Older drafts are moved to "Upload/Factsheet drafts archive/" first. The live
files (Dalkent13_Factsheet.html / _mobile.html) are only ever read.

Usage
  python scripts/generate_factsheet.py --inputs factsheet_inputs.json
  python scripts/generate_factsheet.py --month 2026-11 --risk-score 3 --date 2026-12-02
  python scripts/generate_factsheet.py --month 2026-12 --return 1.9 --risk-score 3
"""
from __future__ import annotations

import argparse
import base64
import csv
import difflib
import io
import json
import re
import shutil
import sys
import warnings
from datetime import date, datetime
from html.parser import HTMLParser
from pathlib import Path

warnings.filterwarnings("ignore")

sys.path.insert(0, str(Path(__file__).resolve().parent))
from paths import REPO_DIR, DATA_DIR, UPLOAD_DIR  # noqa: E402

import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402

FS_DIR = REPO_DIR / "factsheet"
HISTORY_CSV = FS_DIR / "returns_history.csv"
TEMPLATES = {"desktop": FS_DIR / "template_desktop.html",
             "mobile": FS_DIR / "template_mobile.html"}
LIVE_NAMES = {"desktop": ["Dalkent13_Factsheet.html", "Dalkent13_Factsheet (1).html"],
              "mobile": ["Dalkent13_Factsheet_mobile.html", "Dalkent13_Factsheet_mobile (1).html"]}
DRAFT_NAMES = {"desktop": "Dalkent13_Factsheet_DRAFT.html",
               "mobile": "Dalkent13_Factsheet_mobile_DRAFT.html"}

RISK_FREE = 0.049            # shown on the Factsheet as "vs 4.9% risk-free"
SPX, FTSE = "SPY", "ISF.L"   # total-return proxies (dividends reinvested)

# Brand Identity v2. Chart lines: portfolio copper, S&P 500 graphite (dashed), FTSE 100 slate (dotted).
COPPER, INK, SLATE = "#b85d19", "#1a1d23", "#5a6270"
ASSET_COLOURS = [("UK Equities", INK), ("US Equities", SLATE),
                 ("Corp Bond ETF", COPPER), ("Crypto (BTC)", "#e0a77c"),
                 ("International", "#b4bac3"), ("Cash", "#d6d0bf")]
# US-listed holdings that are not US companies (shown as "International").
# Add new ones here when bought. Everything else on NYSE/NASDAQ = US Equities.
INTERNATIONAL_US_LISTED = {"UMC", "SHOP", "ONON"}
# Display names where the master sheet's name reads badly (live Factsheet wording).
NAME_OVERRIDES = {"III.L": "3i Group plc"}
SECTORS_SHOWN = 7            # top N sectors, rest grouped as "Other", then Cash
# Sector rows that are the same holdings as an asset-allocation slice: shown
# with the same rounded % in both charts.
SHARED_SLICES = {"Corp Bonds": "Corp Bond ETF", "Crypto": "Crypto (BTC)", "Cash": "Cash"}

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
          "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
MONTHS_LONG = ["January", "February", "March", "April", "May", "June", "July",
               "August", "September", "October", "November", "December"]


# ── small helpers ──────────────────────────────────────────────────────────
def pct(x: float, dp: int = 1, sign: bool = True) -> str:
    v = round(x * 100, dp)
    if v == 0:
        v = 0.0
    return f"{v:+.{dp}f}%" if sign else f"{v:.{dp}f}%"


def cls(x: float) -> str:
    return "pos" if x >= 0 else "neg"


def month_end(ym: str) -> pd.Timestamp:
    return pd.Period(ym, "M").to_timestamp(how="end").normalize()


def long_date(d: date) -> str:
    return f"{d.day} {MONTHS_LONG[d.month - 1]} {d.year}"


def short_date(d: date) -> str:
    return f"{d.day} {MONTHS[d.month - 1]} {d.year}"


def prev_month(d: date) -> str:
    p = pd.Period(d, "M") - 1
    return str(p)


def largest_remainder(weights: dict[str, float], total: int = 100) -> dict[str, int]:
    """Round shares to integers that add up to exactly `total`."""
    s = sum(weights.values())
    raw = {k: v / s * total for k, v in weights.items()}
    out = {k: int(np.floor(v)) for k, v in raw.items()}
    short = total - sum(out.values())
    for k in sorted(raw, key=lambda k: raw[k] - out[k], reverse=True)[:short]:
        out[k] += 1
    return out


# ── returns history ────────────────────────────────────────────────────────
def load_history() -> dict[str, float]:
    with open(HISTORY_CSV, newline="") as f:
        return {r["month"]: float(r["return_pct"]) for r in csv.DictReader(f)}


def save_history(hist: dict[str, float], sources: dict[str, str]) -> None:
    old_src = {}
    with open(HISTORY_CSV, newline="") as f:
        old_src = {r["month"]: r.get("source", "") for r in csv.DictReader(f)}
    with open(HISTORY_CSV, "w", newline="") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow(["month", "return_pct", "source"])
        for m in sorted(hist):
            w.writerow([m, f"{hist[m]:.2f}", sources.get(m) or old_src.get(m, "")])


def parse_gains(obj) -> dict[str, float]:
    """eToro gain/monthly → {YYYY-MM: pct}. First entry is dated the last day of
    its month (2022-09-30), the rest the 1st (2022-10-01): both map to that month."""
    if isinstance(obj, str):
        obj = json.loads(obj)
    if isinstance(obj, dict) and "body" in obj:          # whole execute-read result
        obj = obj["body"]
        if isinstance(obj, str):
            obj = json.loads(obj)
    gains = obj["gains"] if isinstance(obj, dict) else obj
    return {g["date"][:7]: round(float(g["gain"]) * 100, 2) for g in gains}


def update_history(args, fs_date: date, notes: list[str]) -> tuple[dict[str, float], str]:
    hist = load_history()
    sources: dict[str, str] = {}
    current_month = str(pd.Period(fs_date, "M"))
    target = args.month or prev_month(fs_date)
    if target >= current_month:
        sys.exit(f"--month {target} is not complete on {fs_date}: only complete months are used.")

    if args.inputs_data.get("gains") is not None:
        api = parse_gains(args.inputs_data["gains"])
        for m, v in sorted(api.items()):
            if m >= current_month or m > target:
                continue                                   # partial / future month
            if m not in hist:
                hist[m] = v
                sources[m] = "etoro_api"
                notes.append(f"Added {m}: {v:+.2f}% from eToro gain/monthly.")
            elif abs(hist[m] - v) > 0.005:
                msg = (f"{m}: history has {hist[m]:+.2f}%, eToro now says {v:+.2f}%. "
                       f"History kept; check the Stats tab.")
                if args.strict:
                    sys.exit(f"STOP (--strict): eToro revised a past month. {msg} Nothing written.")
                notes.append("WARNING " + msg)
    if args.ret is not None:
        if target in hist and abs(hist[target] - args.ret) > 0.005:
            notes.append(f"{target}: manual override {args.ret:+.2f}% replaces {hist[target]:+.2f}%.")
        hist[target] = float(args.ret)
        sources[target] = "manual"

    months = pd.period_range(min(hist), target, freq="M").astype(str)
    missing = [m for m in months if m not in hist]
    if missing:
        sys.exit(f"Returns history has no value for {', '.join(missing)}. "
                 f"Pass --return for {target} or --inputs with the eToro gains.")
    args.pending_history = (hist, sources)   # saved only after the drafts are written
    return {m: hist[m] for m in months}, target


# ── benchmarks ────────────────────────────────────────────────────────────
def benchmark_monthly(first: str, last: str) -> pd.DataFrame:
    """Monthly total returns. SPY: Yahoo adjusted close. ISF.L: Yahoo's adjusted
    close treats the pence dividends as pounds (adjustment ~100x too small), so
    total return is rebuilt from close + dividends reinvested on the ex-date."""
    import yfinance as yf
    start = (pd.Period(first, "M") - 2).to_timestamp().date()
    end = (pd.Period(last, "M") + 1).to_timestamp().date() + pd.Timedelta(days=5)
    out = {}
    for t in (SPX, FTSE):
        h = yf.Ticker(t).history(start=str(start), end=str(end), auto_adjust=False, actions=True)
        if h.empty:
            sys.exit(f"No Yahoo data for {t}.")
        h.index = h.index.tz_localize(None)
        if t == SPX:                                   # Yahoo's adjusted close is right for SPY
            tr = h["Adj Close"]
        else:
            c, d = h["Close"], h.get("Dividends", pd.Series(0, index=h.index))
            tr = ((c + d.fillna(0)) / c.shift(1)).fillna(1).cumprod()
        if tr.index.max() < month_end(last) - pd.Timedelta(days=5):
            sys.exit(f"Yahoo data for {t} ends {tr.index.max():%d %b %Y}: {last} is not complete there yet.")
        me = tr.resample("ME").last()
        me.index = me.index.to_period("M").astype(str)
        if last not in me.index:
            sys.exit(f"Yahoo has no {last} month-end for {t} yet.")
        out[t] = me.pct_change()
    df = pd.DataFrame(out)
    months = pd.period_range(first, last, freq="M").astype(str)
    return df.loc[months]


# ── metrics ────────────────────────────────────────────────────────────────
def compute_metrics(r: pd.Series, b: pd.DataFrame) -> dict:
    n = len(r)
    tot = float((1 + r).prod() - 1)
    cagr = (1 + tot) ** (12 / n) - 1
    sd = r.std(ddof=1)
    sharpe = (r.mean() * 12 - RISK_FREE) / (sd * np.sqrt(12))       # arithmetic, sample sd
    var95 = -float(np.percentile(r, 5, method="linear"))            # historical, interpolated
    spx = b[SPX]
    beta = float(np.cov(r, spx, ddof=1)[0, 1] / spx.var(ddof=1))
    years = sorted({m[:4] for m in r.index})
    annual = {}
    for y in years:
        idx = [m for m in r.index if m.startswith(y)]
        annual[y] = {"port": float((1 + r[idx]).prod() - 1),
                     "spx": float((1 + b.loc[idx, SPX]).prod() - 1),
                     "ftse": float((1 + b.loc[idx, FTSE]).prod() - 1),
                     "months": idx}
    return dict(n=n, total=tot, cagr=cagr, sharpe=sharpe, var95=var95, beta=beta,
                pos=int((r > 0).sum()), annual=annual,
                si_spx=float((1 + spx).prod() - 1), si_ftse=float((1 + b[FTSE]).prod() - 1))


# ── holdings ───────────────────────────────────────────────────────────────
def load_holdings() -> dict:
    cp = json.loads((DATA_DIR / "combined_portfolio.json").read_text(encoding="utf-8"))
    master = json.loads((DATA_DIR / "etoro_master.json").read_text(encoding="utf-8"))
    tick = {o["eToro Ticker"]: o for o in master["sheets"]["tickers"]["objects"]}
    port = {o["eToro Ticker"]: o for o in master["sheets"]["portfolio"]["objects"]}
    H = [h for h in cp["holdings"] if h.get("broker") == "eToro"]
    cash = float(cp["by_broker"]["etoro"]["cash_gbp"])
    invested = sum(h["value_gbp"] for h in H)
    total = invested + cash

    asset = {k: 0.0 for k, _ in ASSET_COLOURS}
    sectors: dict[str, float] = {}
    unknown = []
    for h in H:
        t, v = h["ticker"], h["value_gbp"]
        tk, pf = tick.get(t, {}), port.get(t, {})
        sector = pf.get("Sector") or tk.get("Sector") or "Other"
        market = tk.get("Market", "")
        if not tk:
            unknown.append(t)
        sectors[sector] = sectors.get(sector, 0) + v
        if sector == "Corp Bonds":
            asset["Corp Bond ETF"] += v
        elif sector == "Crypto":
            asset["Crypto (BTC)"] += v
        elif market == "FTSE" or t.endswith(".L"):
            asset["UK Equities"] += v
        elif t in INTERNATIONAL_US_LISTED or market not in ("NYSE", "NASDQ"):
            asset["International"] += v
        else:
            asset["US Equities"] += v
    asset["Cash"] = cash

    # Both charts use the same denominator: the whole eToro portfolio incl. cash.
    ranked = sorted(sectors.items(), key=lambda kv: -kv[1])
    shown = dict(ranked[:SECTORS_SHOWN])
    other = sum(v for _, v in ranked[SECTORS_SHOWN:])
    if other:
        shown["Other"] = shown.get("Other", 0) + other
    shown["Cash"] = cash
    asset_pct = largest_remainder({k: v for k, v in asset.items() if v > 0})
    pinned = {k: asset_pct[a] for k, a in SHARED_SLICES.items() if k in shown and a in asset_pct}
    rest = largest_remainder({k: v for k, v in shown.items() if k not in pinned},
                             total=100 - sum(pinned.values()))
    sector_pct = {k: pinned.get(k, rest.get(k)) for k in shown}

    top = sorted(H, key=lambda h: -h["value_gbp"])[:10]
    top10 = [{"name": NAME_OVERRIDES.get(h["ticker"]) or port.get(h["ticker"], {}).get("Company Name") or h["name"],
              "ticker": h["ticker"], "weight": h["value_gbp"] / total,
              "pnl": h["roi"] / 100} for h in top]

    markets = sum(1 for k in ("UK Equities", "US Equities", "International", "Crypto (BTC)") if asset[k] > 0)
    gen = datetime.fromisoformat(cp["generated_at"]).date()
    return dict(count=len(H), asset=asset_pct,
                asset_raw=asset, sectors=sector_pct, top10=top10,
                markets=markets, as_of=gen, unknown=unknown)


# ── charts ─────────────────────────────────────────────────────────────────
def _png(fig, dpi) -> str:
    import matplotlib.pyplot as plt
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, facecolor="white")
    plt.close(fig)
    return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()


def growth_chart(r: pd.Series, b: pd.DataFrame, base_month: str) -> str:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.ticker import MultipleLocator
    import brand_2027  # loads the kit fonts and sets Inter for chart text

    x = [month_end(base_month)] + [month_end(m) for m in r.index]
    def idx(s):
        return np.concatenate([[100.0], 100 * (1 + s.values).cumprod()])
    p, s, f = idx(r), idx(b[SPX]), idx(b[FTSE])

    fig, ax = plt.subplots(figsize=(10.67, 3.47))
    fig.subplots_adjust(left=0.035, right=0.985, top=0.96, bottom=0.09)
    lo = 25 * np.floor((min(p.min(), s.min(), f.min()) - 5) / 25) - 5
    hi = max(p.max(), s.max(), f.max()) + 6
    ax.fill_between(x, lo, p, color=COPPER, alpha=0.08, lw=0)
    ax.plot(x, f, color=SLATE, lw=2.4, ls=(0, (1, 1.6)), dash_capstyle="round")
    ax.plot(x, s, color=INK, lw=2.4, ls=(0, (5, 3)))
    ax.plot(x, p, color=COPPER, lw=2.8, solid_joinstyle="round")
    ax.set_ylim(lo, hi)
    ax.set_xlim(x[0] - pd.Timedelta(days=10), x[-1] + pd.Timedelta(days=10))
    ax.yaxis.set_major_locator(MultipleLocator(25))
    ticks = [d for i, d in enumerate(x) if i % 6 == 0]
    ax.set_xticks(ticks, [f"{MONTHS[d.month - 1]} {d.year}" for d in ticks])
    ax.grid(axis="y", color="#e6e6e6", lw=0.9)
    ax.set_axisbelow(True)
    for sp in ax.spines.values():
        sp.set_visible(False)
    ax.tick_params(colors="#555", labelsize=11, length=0, pad=4)
    return _png(fig, dpi=150)


def allocation_chart(asset: dict[str, int]) -> str:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    labels = [k for k, _ in ASSET_COLOURS if asset.get(k)]
    colours = [c for k, c in ASSET_COLOURS if asset.get(k)]
    fig, ax = plt.subplots(figsize=(2.5, 2.5))
    fig.subplots_adjust(0, 0, 1, 1)
    ax.pie([asset[k] for k in labels], colors=colours, startangle=90, counterclock=True,
           wedgeprops=dict(width=0.42, edgecolor="white", linewidth=1.5))
    ax.set_aspect("equal")
    return _png(fig, dpi=200)


# ── HTML pieces ────────────────────────────────────────────────────────────
def heat_class(v: float) -> str:
    """Bands that reproduce the live Factsheet's colouring (|r| ≥ 6, ≥ 3, else)."""
    if v >= 6: return "h5p"
    if v >= 3: return "h2p"
    if v >= 0: return "h0p"
    if v > -3: return "h0n"
    if v > -6: return "h2n"
    return "h5n"


def heat_rows(hist: dict[str, float], annual: dict, ind: str) -> str:
    rows = []
    for y, a in annual.items():
        cells = []
        for m in range(1, 13):
            key = f"{y}-{m:02d}"
            if key in hist:
                v = round(hist[key], 1)
                cells.append(f'<td class="{heat_class(hist[key])}">{v:+.1f}</td>')
            else:
                cells.append('<td class="hna"></td>')
        lines = [f"{ind}<tr>", f'{ind}  <td class="yr">{y}</td>']
        for i in range(0, 12, 4):
            lines.append(f"{ind}  " + "".join(cells[i:i + 4]))
        lines.append(f'{ind}  <td class="ann {cls(a["port"])}">{pct(a["port"])}</td>')
        lines.append(f"{ind}</tr>")
        rows.append("\n".join(lines))
    return "\n" + "\n".join(rows)


def bench_rows(m: dict, variant: str, ind: str) -> str:
    years = list(m["annual"])
    out = []
    for i, y in enumerate(years):
        a = m["annual"][y]
        label = y
        if i == 0 and len(a["months"]) < 12:
            label = f"{y}*"
        elif i == len(years) - 1 and len(a["months"]) < 12:
            label = f"{y} YTD"
        out.append(f'{ind}<tr><td>{label}</td>' + "".join(
            f'<td class="{cls(a[k])}">{pct(a[k])}</td>' for k in ("port", "spx", "ftse")) + "</tr>")
    si = (pct(m["total"]), pct(m["si_spx"]), pct(m["si_ftse"]))
    if variant == "desktop":
        out.append(f'{ind}<tr class="si" style="background:#e7e6d6;color:#fff;font-weight:bold;">'
                   f'<td style="color:#1a1d23;">Since Inception</td><td style="color:#1a1d23;">{si[0]}</td>'
                   f'<td style="color:#1a1d23;">{si[1]}</td><td style="color:#1a1d23;">{si[2]}</td></tr>')
    else:
        out.append(f"{ind}<tr><td>Since Inception</td><td>{si[0]}</td><td>{si[1]}</td><td>{si[2]}</td></tr>")
    return "\n" + "\n".join(out)


def pie_rows(asset: dict[str, int], ind: str) -> str:
    return "\n" + "\n".join(
        f'{ind}<div class="pie-legend-row"><div class="pie-dot" style="background:{c}"></div>'
        f'<b>{k}</b> {asset[k]}%</div>' for k, c in ASSET_COLOURS if asset.get(k))


def sector_rows(sectors: dict[str, int], ind: str) -> str:
    order = sorted((k for k in sectors if k not in ("Other", "Cash")), key=lambda k: -sectors[k])
    order += [k for k in ("Other", "Cash") if k in sectors]
    scale = min(4.0, 84.0 / max(sectors.values()))   # live: 4x, largest bar never past 84%
    return "\n" + "\n".join(
        f'{ind}<div class="alloc-row"><div class="alloc-label">{k}</div><div class="alloc-bar-wrap">'
        f'<div class="alloc-bar" style="width:{round(sectors[k] * scale)}%"></div></div>'
        f'<div class="alloc-pct">{sectors[k]}%</div></div>' for k in order)


def hold_rows(top10: list[dict], ind: str) -> str:
    esc = lambda s: s.replace("&", "&amp;")
    return "\n" + "\n".join(
        f'{ind}<tr><td>{esc(h["name"])}</td><td>{h["ticker"]}</td>'
        f'<td>{pct(h["weight"], sign=False)}</td>'
        f'<td class="{cls(h["pnl"])}">{pct(h["pnl"])}</td></tr>' for h in top10)


INDENT = {"desktop": {"HEAT": " " * 10, "BENCH": " " * 10, "PIE": " " * 10, "SECTOR": " " * 6, "HOLD": " " * 10},
          "mobile": {"HEAT": " " * 10, "BENCH": " " * 8, "PIE": " " * 8, "SECTOR": " " * 6, "HOLD": " " * 10}}


def render(variant: str, ctx: dict, m: dict, hold: dict, hist: dict, imgs: dict) -> str:
    ind = INDENT[variant]
    vals = dict(ctx)
    vals.update(HEAT_ROWS=heat_rows(hist, m["annual"], ind["HEAT"]),
                BENCH_ROWS=bench_rows(m, variant, ind["BENCH"]),
                PIE_ROWS=pie_rows(hold["asset"], ind["PIE"]),
                SECTOR_ROWS=sector_rows(hold["sectors"], ind["SECTOR"]),
                HOLD_ROWS=hold_rows(hold["top10"], ind["HOLD"]),
                GROWTH_IMG=imgs["growth"], ALLOC_IMG=imgs["alloc"])
    html = TEMPLATES[variant].read_text(encoding="utf-8")
    html = re.sub(r"\{\{([A-Z0-9_]+)\}\}", lambda mm: str(vals[mm.group(1)]), html)
    left = re.findall(r"\{\{[A-Z0-9_]+\}\}", html)
    if left:
        sys.exit(f"Unfilled placeholders in {variant}: {left}")
    return html


# ── change note ────────────────────────────────────────────────────────────
class _Text(HTMLParser):
    BLOCK = {"div", "p", "tr", "h1", "li", "br", "table", "thead", "tbody"}
    def __init__(self):
        super().__init__(); self.lines, self.cur, self.skip = [], [], 0
    def handle_starttag(self, tag, a):
        if tag in ("style", "script"): self.skip += 1
        if tag in self.BLOCK: self.flush()
        if tag == "td": self.cur.append(" | ")
    def handle_endtag(self, tag):
        if tag in ("style", "script"): self.skip -= 1
        if tag in self.BLOCK: self.flush()
    def handle_data(self, d):
        if not self.skip: self.cur.append(d)
    def flush(self):
        t = re.sub(r"\s+", " ", "".join(self.cur)).strip(" |")
        if t: self.lines.append(t)
        self.cur = []


def text_lines(html: str) -> list[str]:
    p = _Text(); p.feed(html); p.flush(); return p.lines


def find_live(variant: str) -> Path | None:
    found = [UPLOAD_DIR / n for n in LIVE_NAMES[variant] if (UPLOAD_DIR / n).exists()]
    return max(found, key=lambda p: p.stat().st_mtime) if found else None


def change_note(fs_date: date, drafts: dict[str, str], notes: list[str], m: dict, target: str) -> str:
    out = [f"# Factsheet change note {fs_date.isoformat()}", "",
           f"Draft built {datetime.now():%Y-%m-%d %H:%M} by scripts/generate_factsheet.py. "
           f"Returns to {target}. Review the two _DRAFT files, then rename them over the live "
           f"files (or ask Claude to) before running the website publish.", ""]
    if notes:
        out += ["## Run notes", ""] + [f"- {n}" for n in notes] + [""]
    for variant, html in drafts.items():
        live = find_live(variant)
        out += [f"## {variant.title()}: changes vs live", ""]
        if not live:
            out += ["Live file not found in Upload; nothing to compare.", ""]
            continue
        out += [f"Compared with `{live.name}` (modified {datetime.fromtimestamp(live.stat().st_mtime):%d %b %Y}).", ""]
        old, new = text_lines(live.read_text(encoding="utf-8")), text_lines(html)
        sm = difflib.SequenceMatcher(a=old, b=new, autojunk=False)
        n = 0
        for op, i1, i2, j1, j2 in sm.get_opcodes():
            if op == "equal":
                continue
            a, b_ = old[i1:i2], new[j1:j2]
            for k in range(max(len(a), len(b_))):
                o = a[k] if k < len(a) else "(none)"
                w = b_[k] if k < len(b_) else "(removed)"
                out.append(f"- {o}  →  {w}")
                n += 1
        if not n:
            out.append("No text changes.")
        out.append("")
    return "\n".join(out)


# ── main ───────────────────────────────────────────────────────────────────
def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--month", help="last complete month to include, YYYY-MM (default: month before --date)")
    ap.add_argument("--return", dest="ret", type=float, help="that month's portfolio return in %% (manual override)")
    ap.add_argument("--risk-score", type=int, help="eToro risk score (1-10)")
    ap.add_argument("--inputs", help="JSON with 'gains' (eToro gain/monthly body) and 'risk_score'")
    ap.add_argument("--date", help="Factsheet date, YYYY-MM-DD (default today)")
    ap.add_argument("--out-dir", default=str(UPLOAD_DIR))
    ap.add_argument("--no-save-history", action="store_true", help="do not write returns_history.csv")
    ap.add_argument("--strict", action="store_true",
                    help="stop before writing anything if eToro revised a past month (scheduled runs)")
    args = ap.parse_args()

    args.inputs_data = json.loads(Path(args.inputs).read_text(encoding="utf-8")) if args.inputs else {}
    fs_date = date.fromisoformat(args.date) if args.date else date.today()
    risk = args.risk_score if args.risk_score is not None else args.inputs_data.get("risk_score")
    if risk is None:
        sys.exit("Risk score missing: pass --risk-score or 'risk_score' in --inputs.")
    notes: list[str] = []

    hist, target = update_history(args, fs_date, notes)
    first = min(hist)
    r = pd.Series(hist) / 100
    b = benchmark_monthly(first, target)
    m = compute_metrics(r, b)
    hold = load_holdings()
    if hold["unknown"]:
        notes.append(f"Not in etoro_master tickers sheet (sector/market guessed): {', '.join(hold['unknown'])}")
    age = (fs_date - hold["as_of"]).days
    if age > 7:
        notes.append(f"WARNING combined_portfolio.json is {age} days old ({hold['as_of']}). Run the sync first.")

    start_p, end_p = pd.Period(first, "M"), pd.Period(target, "M")
    base = start_p - 1
    end_dt = month_end(target).date()
    first_year = annual0 = m["annual"][first[:4]]["months"]
    ctx = dict(
        FACTSHEET_DATE=long_date(fs_date), FACTSHEET_MONTH=f"{MONTHS_LONG[fs_date.month - 1]} {fs_date.year}",
        TOTAL_RETURN_INT=pct(m["total"]), TOTAL_CLS=cls(m["total"]),
        PERIOD_DASH=f"{MONTHS[start_p.month - 1]} {start_p.year} to {MONTHS[end_p.month - 1]} {end_p.year}",
        CAGR=pct(m["cagr"]), CAGR_CLS=cls(m["cagr"]), RISK_SCORE=risk,
        HOLDINGS_COUNT=hold["count"], MARKETS_COUNT=hold["markets"],
        CHART_BASE=short_date(month_end(str(base)).date()),
        DATA_TO=short_date(end_dt), DATA_TO_SHORT=f"{end_dt.day} {MONTHS[end_dt.month - 1]}",
        LAST_YEAR=target[:4],
        PARTIAL_2022=f"{MONTHS[int(annual0[0][5:]) - 1]}-{MONTHS[int(annual0[-1][5:]) - 1]}",
        SHARPE=f"{m['sharpe']:.2f}", RF=f"{RISK_FREE * 100:.1f}%", VAR95=f"{m['var95'] * 100:.1f}%",
        PROFIT_PCT=f"{round(m['pos'] / m['n'] * 100)}%", PROFIT_N=m["pos"], MONTHS_N=m["n"],
        BETA=f"{m['beta']:.1f}",
        BETA_NOTE="Low market sensitivity" if m["beta"] < 0.7 else
                  ("Moderate market sensitivity" if m["beta"] < 1.1 else "High market sensitivity"),
        SI_PORT=pct(m["total"]), SI_SPX=pct(m["si_spx"]), SI_FTSE=pct(m["si_ftse"]),
        START_MONTH=f"{MONTHS[start_p.month - 1]} {start_p.year}",
        HOLDINGS_DATE=short_date(hold["as_of"]),
    )
    imgs = {"growth": growth_chart(r, b, str(base)), "alloc": allocation_chart(hold["asset"])}

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    drafts = {v: render(v, ctx, m, hold, hist, imgs) for v in TEMPLATES}
    for v, html in drafts.items():
        if re.search(r"[£$€]\s?\d", re.sub(r"data:image/png;base64,[^\"]+", "", html)):
            sys.exit(f"{v}: a money amount slipped into the HTML; refusing to write.")

    # Archive any previous drafts, then write. Live files are never written.
    arch = out_dir / "Factsheet drafts archive"
    for v, name in DRAFT_NAMES.items():
        p = out_dir / name
        if p.exists():
            arch.mkdir(exist_ok=True)
            stamp = datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y-%m-%d-%H%M")
            shutil.move(str(p), str(arch / f"{p.stem} {stamp}.html"))
            notes.append(f"Previous {name} moved to '{arch.name}/{p.stem} {stamp}.html'.")
    for v, html in drafts.items():
        dest = out_dir / DRAFT_NAMES[v]
        assert dest.name.endswith("_DRAFT.html")
        dest.write_text(html, encoding="utf-8")
        print(f"wrote {dest}")
    if not args.no_save_history:
        save_history(*args.pending_history)
    note_path = out_dir / f"Factsheet change note {fs_date.isoformat()}.md"
    note_path.write_text(change_note(fs_date, drafts, notes, m, target), encoding="utf-8")
    print(f"wrote {note_path}")

    print(json.dumps({
        "period": ctx["PERIOD_DASH"], "total": pct(m["total"]), "cagr": ctx["CAGR"],
        "si_spx": ctx["SI_SPX"], "si_ftse": ctx["SI_FTSE"], "sharpe": ctx["SHARPE"],
        "var95": ctx["VAR95"], "profitable": f"{m['pos']}/{m['n']}", "beta": round(m["beta"], 3),
        "annual": {y: [pct(a[k]) for k in ("port", "spx", "ftse")] for y, a in m["annual"].items()},
        "asset": hold["asset"], "sectors": hold["sectors"]}, indent=1))
    for n in notes:
        print("note:", n)
    return 0


if __name__ == "__main__":
    sys.exit(main())
