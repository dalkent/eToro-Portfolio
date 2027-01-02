#!/usr/bin/env python3
"""
valuation.py
────────────
Consolidated valuation script — replaces daily_ftse_valuation.py + intl_valuation.py.

Reads ALL tickers from the "Yahoo Finance Ticker" column of the Tickers sheet
in eToro_Master.xlsx, so adding a new ticker to the sheet is all you need to do.

For each ticker:
  • FTSE (.L)  → sector-routed valuation, output in GBP (£)
       – Banks          : Two-stage DDM (45%) + P/B Excess Returns (35%) + Earnings Cap (20%)
       – Gen Insurance  : P/Tangible Book adjusted for Combined Ratio
       – Life Insurance : EPS capitalisation (Ke)
       – Asset Mgmt     : Justified P/B (60%) + Earnings Cap (40%)
       – PE/Alternatives: NAV × 1.10 premium; fallback EPS/Ke
       – Capital Markets: EV/EBITDA @ 16×
       – Other fin.     : DDM + EPV + Residual Income
       – Non-financial  : DCF + DDM + EPV (3-model blend)
  • US / Intl  → DCF where profitable, else analyst consensus, output in USD ($)
  • Skip       → BTC, ETFs, CASH (no fundamental valuation possible)

Writes results to:
  • Assumptions sheet in eToro_Master.xlsx  (cols E, I, J, K, L, M, N)
  • Reports/ftse_report.csv
  • Reports/intl_report.csv

Usage:
  python valuation.py

Optional env var:
  FTSE_VALUATION_DISCORD_WEBHOOK  — Discord notification on completion
"""

import sys, os, time, csv, requests
import numpy as np
import pandas as pd
import yfinance as yf
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill

sys.path.insert(0, str(Path(__file__).resolve().parent))
import signals as _signals   # single source of the signal rule (2026-10-27)
import dividends as _dividends   # single source of the DDM dividend (2026-12-30)

if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

# ── Paths ─────────────────────────────────────────────────────────────────────
BASE_DIR     = Path(__file__).parent.parent
DATA_DIR     = BASE_DIR / "data"
REPORTS_DIR  = BASE_DIR / "Reports"
LOGS_DIR     = BASE_DIR / "logs"
# OneDrive CSV mirror is PC-only. On the Mac a Windows path would become a
# stray folder named "C:\Users\..." in the working directory, so it is skipped
# there unless ONEDRIVE_DIR is set explicitly. (2026-12-10)
_onedrive_env = os.environ.get("ONEDRIVE_DIR")
ONEDRIVE_DIR = (Path(_onedrive_env) if _onedrive_env
                else Path(r"C:\Users\Neil\OneDrive\Personal\Etoro") if sys.platform == "win32"
                else None)
MASTER       = DATA_DIR / "eToro_Master.xlsx"
LOG_FILE     = LOGS_DIR / "valuation_run.log"

REPORTS_DIR.mkdir(exist_ok=True)
LOGS_DIR.mkdir(exist_ok=True)

DISCORD_WEBHOOK = os.getenv("FTSE_VALUATION_DISCORD_WEBHOOK")

# ── Logging ───────────────────────────────────────────────────────────────────
LOG_MAX_BYTES = 5 * 1024 * 1024   # rotate valuation_run.log above 5 MB (keeps one .1 file)

def _rotate_log():
    """If the log has grown past LOG_MAX_BYTES, move it to valuation_run.log.1
    (replacing any older .1) so the live log starts fresh. Max ~10 MB on disk."""
    try:
        if LOG_FILE.exists() and LOG_FILE.stat().st_size > LOG_MAX_BYTES:
            os.replace(LOG_FILE, LOG_FILE.with_name(LOG_FILE.name + ".1"))
    except OSError as e:
        print(f"WARN: could not rotate {LOG_FILE.name}: {e}")

def log(msg: str):
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{ts}] {msg}"
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(line + "\n")
    print(line)

# ── Styling ───────────────────────────────────────────────────────────────────
INPUT_BLUE = Font(color="FF0000FF", name="Arial", size=10)
UPDATED_GREEN = Font(color="FF059669", name="Arial", size=10)
NORMAL_FONT   = Font(name="Arial", size=10)
RIGHT  = Alignment(horizontal="right",  vertical="center")
CENTER = Alignment(horizontal="center", vertical="center")

def _set_blue(ws, row, col, value, fmt=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font = INPUT_BLUE
    c.alignment = RIGHT
    if fmt: c.number_format = fmt

# ── Constants ─────────────────────────────────────────────────────────────────
WACC_DEFAULT     = 0.09
GROWTH_5Y        = 0.05
TERMINAL_GROWTH  = 0.025
PE_MULTIPLE      = 15           # conservative normalised P/E for EPV
# Discount-rate inputs, shared by estimate_wacc() and estimate_ke() so the two
# can never drift apart. Quarterly review: at each scheduled review rf is set
# to market (rounded to 0.1pp); between reviews a 0.5pp move triggers an update.
# Review 2027-01-02: UK 10yr gilt 5.14-5.16%, US 10yr Treasury 5.21% (31 Dec close).
#   The gilt sources straddle the 5.1/5.2 rounding line; the cautious side was taken.
#   Previous: 0.054 UK / 0.049 US (set 2026-11-06: gilt 5.42%, UST 4.84-4.89%).
# ERP held at 5.0%: not trimmed to offset higher rf. Next review: Apr 2027.
RF_UK            = 0.052        # UK 10yr gilt
RF_US            = 0.052        # US 10yr Treasury
ERP              = 0.05         # equity risk premium
# Lease-adjusted FCF (2026-10-27). Under IFRS 16 lease principal repayments sit
# in financing cash flow, so OCF - capex overstated FCF for lease-heavy names
# (WTB, BRBY, JD, VOD, airlines, retailers) while EPV (post-IFRS 16 EPS) already
# bore the lease cost. Yahoo has no lease-repayment cash-flow line, so the proxy
# is the balance-sheet "Current Capital Lease Obligation" (principal due in the
# next 12 months), deducted from each year's FCF. Set False to switch off.
LEASE_ADJUST_FCF = True
# FCF outlier year (2026-11-16). A year below FCF_OUTLIER_LOW or above
# FCF_OUTLIER_HIGH x the mean of the other two is an outlier (same bounds as
# the EPS safeguard). "flag": mean unchanged, Investigate reason only.
# "median": use the median of the three years when an outlier is present.
FCF_OUTLIER_MODE = "flag"
FCF_OUTLIER_LOW  = 0.5   # separate lines so build_site.py can read them
FCF_OUTLIER_HIGH = 2.0
GBP_USD          = 1.34         # fallback — script reads live rate from Assumptions!B3
EUR_GBP          = 0.845        # fallback — script fetches live rate from yfinance (EURGBP=X)

SKIP_ASSET_TYPES = {"ETF", "Crypto", "Cash", "Bond"}
SKIP_TICKERS     = {"BTC", "CASH", "LQDE.L"}   # no fundamental valuation

# Financial sub-sector routing — all use Ke (cost of equity) not WACC
# Maps from yfinance industry string → display sub-sector used for routing
FIN_INDUSTRY_MAP = {
    "Banks - Regional":                  "Banks",
    "Banks - Diversified":               "Banks",
    "Insurance - Life":                  "Life Insurance",
    "Insurance - Diversified":           "General Insurance",
    "Insurance - Property & Casualty":   "General Insurance",
    "Insurance - Specialty":             "General Insurance",
    "Asset Management":                  "Asset Management",
    "Financial Data & Stock Exchanges":  "Capital Markets",
    "Mortgage Finance":                  "Financial Services",
}

# Ticker-level overrides (take precedence over industry map)
FIN_TICKER_MAP = {
    "LLOY.L": "Banks",           "BARC.L": "Banks",
    "HSBA.L": "Banks",           "STAN.L": "Banks",
    "NWG.L":  "Banks",
    "ADM.L":  "General Insurance", "AV.L":  "General Insurance",
    "BEZ.L":  "General Insurance", "HSX.L": "General Insurance",
    "PRU.L":  "General Insurance",
    "SLA.L":  "Life Insurance",  "LGEN.L": "Life Insurance",
    "PHX.L":  "Life Insurance",  "JUP.L":  "Asset Management",
    "MNG.L":  "Asset Management","SDR.L":  "Asset Management",
    "ICG.L":  "Asset Management", "3IN.L":  "PE/Alternatives",  # ICG moved 2026-11-03: fee earner, not a NAV vehicle
    "LSE.L":  "Capital Markets",
    # Investment trusts / closed-end vehicles — valued on NAV discount, not P/B
    "FCIT.L": "Closed-end vehicle",
    "SMT.L":  "Closed-end vehicle",  # Scottish Mortgage
    "ATT.L":  "Closed-end vehicle",  # Alliance Trust
    "BRGR.L": "Closed-end vehicle",  # Brunner
    # Added 2026-07-21. Both carry Sub-Sector "Closed-end vehicle" on col O of the
    # Tickers sheet but were absent here, so get_fin_subsector() fell through to the
    # industry map and resolved them to Asset Management. They were being valued on
    # justified P/B + earnings cap instead of NAV less discount.
    # NB: III.L is 3i Group. Do not confuse with 3IN.L (3i Infrastructure) above,
    # which is correctly classified PE/Alternatives.
    "III.L":  "Closed-end vehicle",  # 3i Group
    "PSH.L":  "Closed-end vehicle",  # Pershing Square Holdings
    # Added 2026-07-23. Same fall-through bug as the 2026-07-21 batch: both are
    # investment trusts tagged Asset Management, so they were valued on justified
    # P/B + earnings cap. PCT capitalised its tech-gain-inflated EPS at Ke and spiked
    # to a bogus Strong Buy (blend £16.26 vs ~655p). ALW is the Alliance Trust/Witan
    # merger, so the live ticker is ALW.L; the older ATT.L above is its predecessor.
    "PCT.L":  "Closed-end vehicle",  # Polar Capital Technology Trust
    "ALW.L":  "Closed-end vehicle",  # Alliance Witan (ex Alliance Trust + Witan)
}

# All financial display sub-sectors
FIN_DISPLAY_SECTORS = {
    "Banks", "General Insurance", "Life Insurance",
    "Asset Management", "PE/Alternatives", "Capital Markets",
    "Insurance", "Financial Services", "Closed-end vehicle",
}

# Sectors where FCF / DCF is not meaningful — use specialist financial models instead
SKIP_DCF_SECTORS = FIN_DISPLAY_SECTORS

# ── Financial blend (2026-11-03) ───────────────────────────────────────────────
# Banks, insurers and asset managers are valued on the same three-component
# pattern as non-financials, fully automatic (no per-stock manual inputs):
#   book : excess return on book (banks only). Justified P/B =
#          1 + (ROE - Ke) / (Ke - g), clamped [0.3, 3.0], with ROE = EPS / book.
#   ddm  : cash dividend x (1 + g) / (Ke - g). Same dividend input chain as
#          non-financials. Buybacks deliberately excluded (strict value lens;
#          the profit that funds them is already in book and earnings).
#   ern  : EPS / Ke, forward EPS else trailing, with the same safeguard as the
#          non-financial EPV (dropped if trailing <= 0 or forward/trailing outside
#          0.5x-2x). When dropped, a forward-EPS version feeds the forward signal.
# Book is not used for insurers or asset managers: IFRS 17 understates insurer
# equity (LGEN, ADM trade at ~8x book) and asset managers' value is not on the
# balance sheet. Replaces val_banks / GI / Life / AM, the Sub-Sector
# earnings-anchored blend, the col Q EPS overrides and the LLOY/BARC haircuts.
FIN_BLEND_WEIGHTS = {
    "Banks":             {"book": 0.40, "ddm": 0.30, "ern": 0.30},
    "General Insurance": {"ddm": 0.50, "ern": 0.50},
    "Life Insurance":    {"ddm": 0.70, "ern": 0.30},
    "Asset Management":  {"ddm": 0.50, "ern": 0.50},
}
FIN_SHORT = {"Banks": "Bank", "General Insurance": "GI",
             "Life Insurance": "Life", "Asset Management": "AM"}
BANK_EM_PREMIUM = {"HSBA.L": 0.010, "STAN.L": 0.010}   # extra country risk on Ke

# Capital Markets EV/EBITDA multiple
# 2026-07-22: cut 22.0 -> 16.0. The old 22x was above where exchange/data names
# actually trade (LSEG ~14.6x on statutory EBITDA), so it stamped a Strong Buy on
# the whole sector by default. 16x gives a modest quality premium without baking in
# an aggressive re-rating. Revisit as company-specific if adding true peer compounders.
CM_EV_EBITDA         = 16.0

# FCF-to-earnings conversion by sector (for fallback FCF estimate)
FCF_CONVERSION = {
    "Utilities":          0.85,
    "Consumer Defensive": 0.80,
    "Energy":             0.70,
    "Basic Materials":    0.65,
    "Industrials":        0.75,
}

# Sectors where fallback FCF is too unreliable to use in DCF blending.
# For these sectors, DCF is only included when primary FCF data is available.
# Basic Materials (miners) have highly volatile, cycle-dependent FCF — the
# EPS × conversion proxy produces nonsense when EPS is depressed or distorted.
SKIP_FALLBACK_DCF_SECTORS = {"Basic Materials"}

# Sectors where DDM is unreliable and should be excluded from blending.
# Commodity miners/traders pay variable distributions tied to commodity cycles,
# not stable growing dividends. DDM (which assumes perpetual dividend growth)
# produces misleadingly low valuations when the reported dividendRate is
# depressed or doesn't capture the full distribution (e.g. Glencore pays in
# USD special + base distributions that yfinance may underreport for .L tickers).
# For these sectors, only EPV and primary-method DCF are used.
#
# Energy added 2026-05-14: oil majors pay variable distributions linked to the
# commodity cycle and run material buyback programmes (BP returns 30-40% of
# operating cash flow split between dividend and buyback). A Gordon Growth
# perpetual on the cash dividend overstates valuation when discount rates are
# low and understates it when oil prices are above trend. EPV + DCF is the
# honest blend for Capex cyclicals.
SKIP_DDM_SECTORS = {"Basic Materials", "Energy"}

# Sector-specific beta floor applied inside estimate_wacc. The global floor of
# 0.5 produces implausibly low WACC for commodity cyclicals whose measured
# beta runs negative on rolling 2-3yr windows (oil/index decoupling). Sector
# beta convention puts energy and materials betas at 1.1-1.4 over long windows;
# 1.10 is the conservative lower bound and keeps the model honest without
# over-correcting. Added 2026-05-14.
SECTOR_BETA_FLOOR = {
    "Energy":           1.10,
    "Basic Materials":  1.10,
}

# Allowed Blend Override values for non-financial tickers (col P of Tickers sheet).
# Replaces the site-repo blend_overrides.json quick-fix; spreadsheet is now SoT.
BLEND_OVERRIDES = {
    "drop_dcf", "drop_ddm", "drop_epv",
    "dcf_only", "ddm_only", "epv_only",
}

# ── Non-financial archetype blend weights (2026-05-12 methodology overhaul) ────
# Per-stock weights for DCF / DDM / EPV chosen ex-ante from the business
# archetype. Replaces the equal-weight + outlier-drop blend that produced
# boundary-instability in stocks where the three components disagreed widely
# (e.g. KGF 2026-05-12, 427p → 216p on a 4% EPV move).
#
# Stock-to-archetype assignment lives in col O of the Tickers sheet
# (Sub-Sector). Same column the financial sub-sector classification uses,
# so the financial routing in the FINANCIAL SECTOR VALUATION MODELS branch
# is unaffected. The non-financial branch checks the column AFTER the
# financial-sector routes have already exited.
NONFIN_ARCHETYPE_WEIGHTS = {
    "Mature compounder": {"dcf": 0.50, "ddm": 0.20, "epv": 0.30},
    "Mature cyclical":   {"dcf": 0.20, "ddm": 0.20, "epv": 0.60},
    "Yield anchor":      {"dcf": 0.25, "ddm": 0.50, "epv": 0.25},
    "Capex cyclical":    {"dcf": 0.50, "ddm": 0.25, "epv": 0.25},
    "Restructuring":     {"dcf": 0.00, "ddm": 0.50, "epv": 0.50},
}

# Sector → default archetype map. Applied when a non-financial ticker has no
# explicit Sub-Sector value on col O of the Tickers sheet. Explicit Sub-Sector
# values always override the default. See vault:
# Projects/eToro & Investing/Reference/2026-05-12 Sector Default Archetype Map.md
# for the reasoning behind each default and the known-exception names.
SECTOR_DEFAULT_ARCHETYPE = {
    "Energy":                 "Capex cyclical",
    "Basic Materials":        "Capex cyclical",
    "Utilities":              "Yield anchor",
    "Real Estate":            "Yield anchor",
    "Communication Services": "Yield anchor",
    "Consumer Defensive":     "Mature compounder",
    "Healthcare":             "Mature compounder",
    "Technology":             "Mature compounder",
    "Consumer Cyclical":      "Mature cyclical",
    "Industrials":            "Mature cyclical",
}


def apply_archetype_blend(dcf_v, ddm_v, epv_v, archetype: str) -> tuple:
    """Return (blended_target, method_label) using per-archetype weights.

    Excludes any component whose weight is zero (Restructuring drops DCF) or
    whose value is NaN/non-positive. Remaining weights are renormalised to
    sum to 1.0 so the blend is meaningful even when sector suppression has
    killed a component.

    Yield anchor archetype caps the DCF at 2x max(DDM, EPV). The dividend (DDM)
    and steady-state earnings (EPV) define fair value for a yield name; the DCF
    is a sanity check that should not lead. Without the cap, an outlying DCF
    (e.g. IMB at 9065p vs DDM 3347p / EPV 2747p) would drag the blend well above
    where the yield-anchor philosophy says fair value sits.

    Returns (np.nan, "Archetype:{name}:NoData") if no usable component remains.
    """
    weights = NONFIN_ARCHETYPE_WEIGHTS.get(archetype)
    if weights is None:
        return np.nan, f"Archetype:{archetype}:Unknown"

    # Yield-anchor DCF cap: clamp DCF to at most 2x the higher of DDM/EPV.
    method_suffix = ""

    def _valid(v):
        return v is not None and not (isinstance(v, float) and np.isnan(v)) and v > 0

    if archetype == "Yield anchor" and _valid(dcf_v):
        anchor_candidates = [v for v in [ddm_v, epv_v] if _valid(v)]
        if anchor_candidates:
            anchor_max = max(anchor_candidates)
            if dcf_v > 2 * anchor_max:
                dcf_v = 2 * anchor_max
                method_suffix = "+DCFcap2x"

    components = [
        ("dcf", dcf_v, weights["dcf"]),
        ("ddm", ddm_v, weights["ddm"]),
        ("epv", epv_v, weights["epv"]),
    ]
    usable = []
    for name, val, w in components:
        if w <= 0:
            continue
        if val is None or (isinstance(val, float) and np.isnan(val)) or val <= 0:
            continue
        usable.append((name, val, w))

    if not usable:
        return np.nan, f"Archetype:{archetype}:NoData"

    # Weight redistribution (changed 2026-10-14): DDM never gains weight. When
    # DCF or EPV drops out, its weight moves to the other of the two; DDM keeps
    # its archetype weight. Previously all weights renormalised, so a low-payout
    # dividend could carry 50% (MKS: DDM 57p vs price 413p -> bogus Strong Sell).
    # DDM only takes the whole blend when neither DCF nor EPV is usable.
    ddm_part   = [(n, v, w) for n, v, w in usable if n == "ddm"]
    other_part = [(n, v, w) for n, v, w in usable if n != "ddm"]
    if ddm_part and other_part:
        ddm_w   = ddm_part[0][2]
        other_t = sum(w for _, _, w in other_part)
        usable  = ddm_part + [(n, v, w * (1 - ddm_w) / other_t) for n, v, w in other_part]
    total_weight = sum(w for _, _, w in usable)
    blended = sum(val * w for _, val, w in usable) / total_weight
    weight_str = "/".join(f"{n}:{w*100/total_weight:.0f}%" for n, _, w in usable)
    return float(blended), f"Archetype:{archetype}({weight_str}){method_suffix}"

# ── Read GBP/USD from Assumptions sheet ──────────────────────────────────────
def read_gbp_usd(wb) -> float:
    try:
        val = wb["Assumptions"]["B3"].value
        return float(val) if val else GBP_USD
    except Exception:
        return GBP_USD

# ── Fetch live GBP/USD and store it in Assumptions!B3 ───────────────────────
def refresh_gbp_usd(wb) -> float:
    """Fetch GBP/USD live from Yahoo (GBPUSD=X). If it looks sane (1.0-1.8),
    write it into Assumptions!B3 so the workbook formulas, the JSON cache and
    every dashboard use the same current rate. If the fetch fails, keep the
    last value already in B3."""
    try:
        rate = yf.Ticker("GBPUSD=X").fast_info.last_price
        if rate and 1.0 < rate < 1.8:
            rate = round(float(rate), 4)
            ws = wb["Assumptions"]
            ws["B3"].value = rate
            ws["C3"].value = f"Source: Yahoo GBPUSD=X (live) {datetime.now():%Y-%m-%d %H:%M}"
            log(f"GBP/USD = {rate:.4f} (live, written to Assumptions!B3)")
            return rate
    except Exception as e:
        log(f"GBP/USD live fetch failed: {e}")
    rate = read_gbp_usd(wb)
    log(f"GBP/USD = {rate} (from Assumptions!B3 - live fetch unavailable)")
    return rate

# ── Fetch live EUR/GBP rate from yfinance ────────────────────────────────────
def fetch_eur_gbp() -> float:
    try:
        rate = yf.Ticker("EURGBP=X").fast_info.last_price
        if rate and 0.5 < rate < 1.5:
            log(f"EUR/GBP = {rate:.4f} (live)")
            return float(rate)
    except Exception:
        pass
    log(f"EUR/GBP = {EUR_GBP} (fallback)")
    return EUR_GBP

# ── Currency of the financial statements ──────────────────────────────────────
def statement_rate(src: str, dst: str, gbp_usd: float, eur_gbp: float) -> float:
    """Rate that turns one unit of a company's reporting currency into dst.
    NaN when no rate can be found: the DCF is then dropped, never read 1:1
    (2026-12-30: ONON's Swiss franc cash flow had been read as dollars)."""
    src = "GBP" if src in ("GBp", "GBX", "GBx") else (src or dst).upper()
    if src == dst:
        return 1.0
    if dst == "GBP" and src == "USD":
        return 1 / gbp_usd
    if dst == "GBP" and src == "EUR":
        return eur_gbp
    try:
        rate = float(yf.Ticker(f"{src}{dst}=X").fast_info.last_price)
        if rate > 0:
            return rate
    except Exception as e:
        log(f"  {src}/{dst} rate failed: {e}")
    log(f"  WARNING: no {src}/{dst} rate, cash flow not used")
    return np.nan

# ── Load tickers from Tickers sheet ──────────────────────────────────────────
def load_tickers(wb) -> list[dict]:
    """
    Returns list of dicts:
      {yf_ticker, etoro_ticker, company, sector, market, asset_type, in_portfolio, in_watchlist}
    """
    ws = wb["Tickers"]
    tickers = []
    for row in ws.iter_rows(min_row=3, max_row=400, values_only=True):
        if not row[5]:   # F = Yahoo Finance Ticker — skip if blank
            continue
        yf_t     = str(row[5]).strip()
        asset_t  = str(row[8] or "").strip()   # I = Asset Type
        if asset_t in SKIP_ASSET_TYPES or yf_t in SKIP_TICKERS:
            continue
        # Cols O (14, Sub-Sector), P (15, Blend Override), Q (16, EPS Override in pence)
        # — added 2026-04-30 by financial-sector model fix.
        sub_sector     = str(row[14] or "").strip() if len(row) > 14 else ""
        blend_override = str(row[15] or "").strip() if len(row) > 15 else ""
        eps_override_p = row[16] if len(row) > 16 else None
        if blend_override and blend_override not in BLEND_OVERRIDES:
            log(f"  WARNING: {yf_t} has unknown Blend Override '{blend_override}' — ignored")
            blend_override = ""
        # Convert EPS override from pence → pounds (matches yfinance's GBP convention
        # for diluted EPS on .L tickers). User enters pence to match annual-report convention.
        eps_override_gbp = None
        if eps_override_p not in (None, ""):
            try:
                eps_override_gbp = float(eps_override_p) / 100.0
            except (ValueError, TypeError):
                log(f"  WARNING: {yf_t} has non-numeric EPS Override '{eps_override_p}' — ignored")
        tickers.append({
            "yf_ticker":        yf_t,
            "etoro_ticker":     str(row[3] or yf_t).strip(),   # D
            "company":          str(row[1] or "").strip(),      # B
            "sector":           str(row[7] or "").strip(),      # H
            "market":           str(row[6] or "").strip(),      # G
            "asset_type":       asset_t,
            "in_portfolio":     str(row[9] or "").strip(),      # J
            "in_watchlist":     str(row[10] or "").strip(),     # K
            "sub_sector":       sub_sector,                     # O — financial-sector classification
            "blend_override":   blend_override,                 # P — non-financial blend override
            "eps_override_gbp": eps_override_gbp,                # Q — no longer used (2026-11-03)
        })
    n_sub = sum(1 for t in tickers if t["sub_sector"])
    n_ovr = sum(1 for t in tickers if t["blend_override"])
    n_eps = sum(1 for t in tickers if t["eps_override_gbp"])
    log(f"Loaded {len(tickers)} tickers (skipped ETF/Crypto/Cash/Bond/BTC) "
        f"| {n_sub} Sub-Sector | {n_ovr} Blend Override | {n_eps} EPS Override")
    return tickers

# ── FCF helper ────────────────────────────────────────────────────────────────
def _lease_principal_proxy(stock) -> float:
    """Next-12-month lease principal (reporting currency), 0 if unavailable.
    See LEASE_ADJUST_FCF."""
    try:
        bs = stock.balance_sheet
        if bs is None or bs.empty or "Current Capital Lease Obligation" not in bs.index:
            return 0.0
        s = bs.loc["Current Capital Lease Obligation"].dropna()
        v = float(s.iloc[0]) if len(s) else 0.0
        return abs(v) if v == v else 0.0
    except Exception:
        return 0.0


def get_fcf_per_share(stock: yf.Ticker, sector: str, shares: float, eps: float,
                      lease_adjust: bool = False) -> tuple:
    """
    Returns (fcf_per_share, method, years_used, outlier_ratio)
    method: 'primary' | 'fallback' | 'skip'
    outlier_ratio: the most extreme year / mean-of-the-other-years ratio when
    it falls outside FCF_OUTLIER_LOW..HIGH, else None (2026-11-16).
    """
    if sector in SKIP_DCF_SECTORS:
        return np.nan, "skip", 0, None
    try:
        cf = stock.cashflow
        if cf is None or cf.empty:
            raise ValueError("No cashflow data")
        ocf_label = next((l for l in cf.index if "operating" in l.lower() and "cash" in l.lower()), None)
        capex_label = next((l for l in cf.index if "capital" in l.lower() and "expenditure" in l.lower()), None)
        if not ocf_label:
            raise ValueError("OCF row not found")
        # Years aligned by date (fixed 2026-10-14: OCF and capex were taken
        # independently with dropna(), so a missing year could pair mismatched
        # periods).
        ocf_s      = cf.loc[ocf_label].dropna().iloc[:3]
        if len(ocf_s) == 0:
            raise ValueError("No OCF values")
        ocf_vals   = ocf_s.values
        capex_vals = (cf.loc[capex_label].reindex(ocf_s.index).fillna(0).values
                      if capex_label else np.zeros(len(ocf_vals)))
        # FCF to equity (fixed 2026-10-14): the DCF discounts at a CAPM cost of
        # equity and never deducts debt, so cash flow must be after interest.
        # Where interest paid is classified in financing (most UK names: HBR, NG,
        # BATS, IMB, SHEL, GSK...), OCF is pre-interest and overstated equity
        # value. Deduct it. Where interest sits in operating cash flow (BP, UU)
        # it is already deducted, so the Cff row is absent and nothing changes.
        # Net interest: interest received classified in investing (Cfi) is
        # likewise missing from OCF, so add it back. Net-cash companies (CNA)
        # are not penalised for gross interest paid. Added back wherever interest
        # paid is booked (2026-12-30: CPG and MTLN pay theirs in operating cash
        # flow, so what they received was being left out).
        int_label  = next((l for l in cf.index if "interest paid" in l.lower()
                           and "cff" in l.lower()), None)
        rec_label  = next((l for l in cf.index if "interest received" in l.lower()
                           and "cfi" in l.lower()), None)
        int_vals   = (np.abs(cf.loc[int_label].reindex(ocf_s.index).fillna(0).values)
                      if int_label else np.zeros(len(ocf_vals)))
        rec_vals   = (np.abs(cf.loc[rec_label].reindex(ocf_s.index).fillna(0).values)
                      if rec_label else np.zeros(len(ocf_vals)))
        fcf_vals = ocf_vals - np.abs(capex_vals) - int_vals + rec_vals
        if any(fcf_vals < 0) or shares <= 0:
            raise ValueError("Negative FCF")
        fcf_mean = np.mean(fcf_vals)
        # Outlier-year test (2026-11-16): each year against the mean of the others.
        outlier = None
        if len(fcf_vals) >= 3:
            ratios = [fcf_vals[k] / np.mean(np.delete(fcf_vals, k)) for k in range(len(fcf_vals))]
            worst = min(ratios, key=lambda r: min(r, 1 / r) if r > 0 else 0)
            if worst < FCF_OUTLIER_LOW or worst > FCF_OUTLIER_HIGH:
                outlier = round(float(worst), 2)
                if FCF_OUTLIER_MODE == "median":
                    fcf_mean = float(np.median(fcf_vals))
        # Lease adjustment on the AVERAGE, IFRS (FTSE) reporters only: US GAAP
        # already keeps operating-lease payments inside OCF. Applied after the
        # negative-year check so one weak year does not flip the stock onto the
        # EPS fallback (HBR, AAL in testing).
        if LEASE_ADJUST_FCF and lease_adjust:
            fcf_mean -= _lease_principal_proxy(stock)
            if fcf_mean <= 0:
                raise ValueError("Non-positive lease-adjusted FCF")
        fcf_norm = fcf_mean / shares
        return fcf_norm, "primary", len(fcf_vals), outlier
    except Exception:
        pass
    # Fallback: EPS × conversion ratio
    ratio = FCF_CONVERSION.get(sector)
    if ratio and eps and eps > 0:
        return eps * ratio, "fallback", 0, None
    return np.nan, "skip", 0, None

# ── DCF valuation ─────────────────────────────────────────────────────────────
def dcf_value(fcf: float, wacc: float, g1: float = GROWTH_5Y, g2: float = TERMINAL_GROWTH) -> float:
    pv = 0.0
    for yr in range(1, 6):
        pv += fcf * (1 + g1) ** yr / (1 + wacc) ** yr
    terminal = fcf * (1 + g1) ** 5 * (1 + g2) / (wacc - g2)
    pv += terminal / (1 + wacc) ** 5
    return pv

# ── Reverse DCF (implied expectations) ────────────────────────────────────────
# Added 2026-07-23. Diagnostic only — does NOT feed the Signal. Inverts dcf_value()
# to answer "what 5yr FCF growth does today's price imply?", then grades that
# against a benchmark. Best coverage on profitable-but-expensive names the forward
# models punt to skip/Analyst Consensus (AMD, UMC, Meta, Tesla). Pre-profit names
# with no positive FCF cannot be inverted and return NaN by design.
REVDCF_G_LOW   = -0.30   # implied-growth search floor
REVDCF_G_HIGH  =  0.60   # implied-growth search ceiling
REVDCF_HURDLE  =  0.10   # fallback plausibility benchmark when no consensus/history

# Stale consensus guard (2026-12-17, VTY.L review). The analyst consensus is only a
# fallback for names the models cannot value. After a profit warning or an equity
# raise it can lag the price by months (VTY.L: 204p consensus against a 51.5p price,
# value ratio ~4, labelled Strong Buy). A consensus more than CONSENSUS_MAX_GAP times
# the price, or less than 1/CONSENSUS_MAX_GAP of it, is treated as stale and dropped,
# so the ticker shows "No Valuation" instead of a false signal.
CONSENSUS_MAX_GAP = 2.0

def usable_consensus(target, price, ticker: str):
    """Return the consensus target, or None when it is too far from the price."""
    try:
        t, p = float(target), float(price)
    except (TypeError, ValueError):
        return target
    if not t or not p or np.isnan(t) or np.isnan(p) or t <= 0 or p <= 0:
        return target
    ratio = t / p
    if ratio > CONSENSUS_MAX_GAP or ratio < 1.0 / CONSENSUS_MAX_GAP:
        log(f"  {ticker}: consensus target {t:.4f} is {ratio:.2f}x the price {p:.4f}; "
            f"treated as stale and not used")
        return None
    return target
REVDCF_TOL     =  1e-4   # bisection tolerance, as a fraction of price

def reverse_dcf_growth(price: float, fcf: float, wacc: float,
                       g2: float = TERMINAL_GROWTH) -> float:
    """
    Invert dcf_value(): find the 5yr explicit growth g1 that makes the forward
    DCF equal today's price, holding FCF per share, WACC and terminal growth
    fixed. price and fcf must be in the SAME currency/units.

    Returns implied g1 as a decimal (e.g. 0.12 = 12%), clamped to
    [REVDCF_G_LOW, REVDCF_G_HIGH], or np.nan if inputs are unusable.
    dcf_value is monotonically increasing in g1, so a bisection is exact.
    """
    if not (fcf and fcf > 0 and price and price > 0 and wacc and wacc > g2):
        return np.nan
    lo, hi = REVDCF_G_LOW, REVDCF_G_HIGH
    v_lo = dcf_value(fcf, wacc, lo, g2)
    v_hi = dcf_value(fcf, wacc, hi, g2)
    if price <= v_lo:            # priced below even the floor-growth value
        return REVDCF_G_LOW
    if price >= v_hi:            # priced above the ceiling-growth value
        return REVDCF_G_HIGH
    for _ in range(100):
        mid = (lo + hi) / 2.0
        v = dcf_value(fcf, wacc, mid, g2)
        if abs(v - price) < REVDCF_TOL * price:
            return mid
        if v < price:
            lo = mid
        else:
            hi = mid
    return (lo + hi) / 2.0

def classify_reverse_dcf(implied_g: float, benchmark_g: float | None,
                         g2: float = TERMINAL_GROWTH) -> str:
    """
    Grade the market-implied growth against a benchmark. The caller supplies
    benchmark_g via a cascade: analyst consensus growth first, else the
    company's trailing FCF/earnings growth, else None (falls back to a fixed
    hurdle here). Returns a short verdict for the diagnostic column.
    """
    if implied_g is None or np.isnan(implied_g):
        return "n/a"
    if implied_g <= g2:
        return "Prices ~no growth"          # market pricing flat/decline → cheap
    ref = benchmark_g if (benchmark_g and not np.isnan(benchmark_g)
                          and benchmark_g > 0) else REVDCF_HURDLE
    if implied_g <= ref * 0.7:
        return "Cheap vs expectations"
    if implied_g <= ref * 1.3:
        return "In line"
    if implied_g <= max(ref * 2.0, 0.20):
        return "Demanding"
    return "Priced for perfection"

# ── DDM valuation ─────────────────────────────────────────────────────────────
def ddm_value(div: float, wacc: float, g2: float = TERMINAL_GROWTH) -> float:
    if wacc <= g2 or div <= 0:
        return np.nan
    return div * (1 + g2) / (wacc - g2)

# ── EPV / earnings-power valuation (forward PE) ───────────────────────────────
def epv_value(forward_eps: float, pe_multiple: float = PE_MULTIPLE) -> float:
    if forward_eps and forward_eps > 0:
        return forward_eps * pe_multiple
    return np.nan

# ── WACC estimate from beta ───────────────────────────────────────────────────
def estimate_wacc(beta: float, is_ftse: bool, sector: str | None = None) -> float:
    """
    CAPM-style WACC estimate. Beta is floored to prevent implausibly low discount
    rates from negative or near-zero measured betas.

    Sector-specific floors (Energy, Basic Materials) override the global 0.5
    floor for commodity cyclicals whose measured beta is unstable. See
    SECTOR_BETA_FLOOR comment for rationale. The cap at 2.5 is unchanged.
    """
    rf   = RF_UK if is_ftse else RF_US
    erp  = ERP
    floor = SECTOR_BETA_FLOOR.get(sector or "", 0.5)
    wacc = rf + max(floor, min(beta or 1.0, 2.5)) * erp
    return round(wacc, 4)

# ── Cost of equity (Ke) — used for all financial sub-sectors ─────────────────
def estimate_ke(beta: float, is_ftse: bool) -> float:
    """
    For financial stocks, discount at Ke (equity rate only), not WACC.
    Leverage in banks/insurers is operational, not a capital-structure choice,
    so blending in a cost-of-debt would understate the required return.
    """
    rf  = RF_UK if is_ftse else RF_US
    erp = ERP
    return round(rf + max(0.5, min(beta or 1.0, 2.5)) * erp, 4)

# ── Determine financial sub-sector ───────────────────────────────────────────
def get_fin_subsector(yf_ticker: str, yf_sector: str, yf_industry: str) -> str | None:
    """
    Returns a financial display sub-sector string, or None if not a financial stock.
    Ticker-level map takes precedence; falls back to industry map; then broad sector check.
    """
    if yf_ticker in FIN_TICKER_MAP:
        return FIN_TICKER_MAP[yf_ticker]
    mapped = FIN_INDUSTRY_MAP.get(yf_industry or "")
    if mapped:
        return mapped
    broad = (yf_sector or "").lower()
    if "bank" in broad:
        return "Banks"
    if "insurance" in broad:
        return "General Insurance"
    if "financial" in broad:
        return "Financial Services"
    return None

# ── 3-year average diluted EPS ────────────────────────────────────────────────
def get_eps_3yr_avg(stock: yf.Ticker, fallback_eps) -> float:
    try:
        inc = stock.income_stmt
        if inc is None or inc.empty:
            raise ValueError("No income statement")
        eps_label = next(
            (l for l in inc.index if "diluted" in l.lower() and "eps" in l.lower()), None
        )
        if eps_label is None:
            eps_label = next((l for l in inc.index if "eps" in l.lower()), None)
        if eps_label is None:
            raise ValueError("No EPS row")
        vals = inc.loc[eps_label].iloc[:3].dropna()
        if len(vals) == 0:
            raise ValueError("Empty EPS")
        return float(np.mean(vals))
    except Exception:
        return float(fallback_eps) if fallback_eps and not np.isnan(float(fallback_eps or np.nan)) else np.nan


def label_components(method: str, **parts) -> str:
    """Add the sole surviving component to an equal-weight label, e.g.
    'primary(dcf:100%)', so signals.is_single_source() sees it (2026-12-30)."""
    alive = [k for k, v in parts.items() if v is not None and not np.isnan(v) and v > 0]
    return f"{method}({alive[0]}:100%)" if len(alive) == 1 else method


# ── Apply Blend Override (replaces site-repo blend_overrides.json) ────────────
def apply_blend_override(target: float, override: str,
                          dcf_v, ddm_v, epv_v,
                          current_method: str) -> tuple:
    """
    Returns (overridden_target, method_label_suffix).
    Used for non-financial tickers where the spreadsheet's Blend Override col
    forces a specific subset of the three Vals.
    """
    if not override:
        return target, current_method
    def _clean(v):
        return v if (v is not None and not (isinstance(v, float) and np.isnan(v)) and v > 0) else None
    dcf_v = _clean(dcf_v); ddm_v = _clean(ddm_v); epv_v = _clean(epv_v)
    cands_map = {
        "drop_dcf":  [v for v in (ddm_v, epv_v) if v is not None],
        "drop_ddm":  [v for v in (dcf_v, epv_v) if v is not None],
        "drop_epv":  [v for v in (dcf_v, ddm_v) if v is not None],
        "dcf_only":  [dcf_v] if dcf_v is not None else [],
        "ddm_only":  [ddm_v] if ddm_v is not None else [],
        "epv_only":  [epv_v] if epv_v is not None else [],
    }
    cands = cands_map.get(override, [])
    if not cands:
        return target, f"{current_method}+Override:{override}:NoData"
    return float(np.mean(cands)), f"{current_method}+Override:{override}"

# ══════════════════════════════════════════════════════════════════════════════
# FINANCIAL SECTOR VALUATION MODELS
# ══════════════════════════════════════════════════════════════════════════════

def val_financial_blend(fin_subsector: str, ke: float, book: float, div: float,
                        trail_eps: float, fwd_eps: float) -> tuple:
    """Banks / General Insurance / Life Insurance / Asset Management (2026-11-03).
    All inputs in GBP per share. ke already includes any EM premium.
    Returns (components {book, ddm, ern}, target, method_label, forward_target, forward_label).
    See FIN_BLEND_WEIGHTS for the rules."""
    g = TERMINAL_GROWTH
    weights = FIN_BLEND_WEIGHTS[fin_subsector]
    short = FIN_SHORT[fin_subsector]

    def _ok(v):
        return v is not None and not (isinstance(v, float) and np.isnan(v)) and v > 0

    def _components(eps):
        c = {"book": np.nan, "ddm": np.nan, "ern": np.nan}
        if ke > g:
            if "book" in weights and _ok(book) and _ok(eps):
                roe = eps / book
                c["book"] = book * max(0.3, min(3.0, 1 + (roe - ke) / (ke - g)))
            if _ok(div):
                c["ddm"] = div * (1 + g) / (ke - g)
        if _ok(eps) and ke > 0:
            c["ern"] = eps / ke
        return c

    def _blend(c):
        usable = {k: w for k, w in weights.items() if _ok(c.get(k))}
        if not usable:
            return np.nan, f"Fin:{short}:NoData"
        tw = sum(usable.values())
        tgt = sum(c[k] * w for k, w in usable.items()) / tw
        lbl = "/".join(f"{k}:{w * 100 / tw:.0f}%" for k, w in usable.items())
        return float(tgt), f"Fin:{short}({lbl})"

    # Earnings safeguard - shared with the non-financial EPV (signals.eps_guard)
    f_ok = _ok(fwd_eps)
    if not _signals.eps_guard(fwd_eps, trail_eps)[0]:
        eps = np.nan
    else:
        eps = fwd_eps if f_ok else (trail_eps if _ok(trail_eps) else np.nan)

    comps = _components(eps)
    target, label = _blend(comps)
    fwd_target, fwd_label = np.nan, None
    if not _ok(eps) and f_ok:
        fwd_target, fwd_label = _blend(_components(fwd_eps))   # label kept for the 1-model check (2026-11-23)
    return comps, target, label, fwd_target, fwd_label


def val_investment_trust(stock: "yf.Ticker", shares_outstanding: float,
                         discount_pct: float = 0.05) -> tuple:
    """
    Closed-end vehicle (investment trust) valuation based on NAV per share.

    yfinance's bookValue is unreliable for investment trusts because it uses
    the balance-sheet share count (which may be pre-split) rather than the
    actual shares outstanding.  We compute NAV ourselves:

        NAV/share = Total Stockholders' Equity / sharesOutstanding

    A 5% mean-reversion discount is then applied as a conservative fair value —
    investment trusts should rarely be bought at a premium to NAV.

      Fair value = NAV/share × (1 - discount_pct)

    Returns:
        (nav_per_share, target, method_label)
        nav_per_share — computed NAV per share in GBP
        target        — fair value after discount in GBP
    """
    try:
        bs = stock.balance_sheet
        equity_row = next(
            (r for r in ["Common Stock Equity", "Stockholders Equity",
                         "Total Equity Gross Minority Interest", "Net Tangible Assets"]
             if r in bs.index), None
        )
        if equity_row is None or shares_outstanding is None or shares_outstanding <= 0:
            return np.nan, np.nan, "CEV:NoData"
        equity = float(bs.loc[equity_row].iloc[0])
        if np.isnan(equity) or equity <= 0:
            return np.nan, np.nan, "CEV:NoData"
        nav_per_share = equity / shares_outstanding   # GBP (equity in £, shares = count)
        target = nav_per_share * (1.0 - discount_pct)
        return nav_per_share, target, f"CEV:NAV-{int(discount_pct*100)}pctDiscount"
    except Exception:
        return np.nan, np.nan, "CEV:NoData"


def val_pe_alternatives(book: float, ke: float, eps3: float) -> tuple:
    """
    NAV-based: Book Value × 1.10 quality premium.
    Fallback: EPS_3yr / Ke.
    """
    if book and not np.isnan(book) and book > 0:
        val = book * 1.10
        return val, "PE:NAV"
    if eps3 and not np.isnan(eps3) and eps3 > 0 and ke > 0:
        return eps3 / ke, "PE:EPSCap"
    return np.nan, "PE:NoData"


def val_capital_markets(ebitda: float, net_debt: float, shares: float) -> tuple:
    """
    EV/EBITDA @ CM_EV_EBITDA× for exchange/data businesses with recurring revenue.
    Target = (EBITDA × CM_EV_EBITDA − Net Debt) / Shares
    """
    if (ebitda and not np.isnan(ebitda) and ebitda > 0
            and shares and not np.isnan(shares) and shares > 0):
        ev           = ebitda * CM_EV_EBITDA
        equity_value = ev - float(net_debt if net_debt and not np.isnan(net_debt) else 0)
        val          = equity_value / shares
        return (val if val > 0 else np.nan), "CM:EV/EBITDA"
    return np.nan, "CM:NoData"


def val_other_financial(ke: float, div: float, eps: float, book: float, roe: float) -> tuple:
    """
    Catch-all for financial stocks not matched by a specific sub-sector.
    Blends: DDM + EPV (EPS/Ke) + Residual Income Model.
    Residual Income: B0 × (1 + (ROE − Ke) / (Ke − g))
    """
    g = TERMINAL_GROWTH
    # DDM
    if div and div > 0 and ke > g:
        ddm = div * (1 + g) / (ke - g)
    else:
        ddm = np.nan
    # EPV
    epv = (eps / ke) if (eps and not np.isnan(eps) and eps > 0 and ke > 0) else np.nan
    # Residual Income
    if (book and not np.isnan(book) and book > 0 and roe and not np.isnan(roe)
            and ke > g):
        rim = book * (1 + (roe - ke) / (ke - g))
        rim = rim if rim > 0 else np.nan
    else:
        rim = np.nan

    vals = [v for v in [ddm, epv, rim] if v is not None and not np.isnan(v) and v > 0]
    target = float(np.mean(vals)) if vals else np.nan
    return ddm, epv, rim, target, "Fin:DDM+EPV+RIM"

# ═══════════════════════════════════════════════════════════════════════════════
# MAIN VALUATION LOOP
# ═══════════════════════════════════════════════════════════════════════════════
def value_ticker(row: dict, gbp_usd: float, eur_gbp: float = EUR_GBP) -> dict | None:
    """
    Fetch data from yfinance and run valuations for one ticker.
    Returns a result dict or None on failure.
    """
    yf_t    = row["yf_ticker"]
    sector  = row["sector"]
    is_ftse = yf_t.endswith(".L")

    try:
        stock = yf.Ticker(yf_t)
        info  = stock.info
        if not info or not info.get("regularMarketPrice"):
            log(f"  {yf_t}: no price data — skipping")
            return None
    except Exception as e:
        log(f"  {yf_t}: yfinance error — {e}")
        return None

    price       = info.get("currentPrice") or info.get("regularMarketPrice") or 0
    beta        = info.get("beta") or 1.0
    fwd_eps     = info.get("forwardEps")
    trail_eps   = info.get("trailingEps")
    div_rate    = info.get("dividendRate") or 0
    fwd_pe      = info.get("forwardPE")
    # sharesOutstanding covers the London line only. Rio Tinto is dual listed, so
    # its whole-group cash flow was divided by 1,255m shares instead of 1,627m
    # (2026-12-30). US lines too: ONON, RBLX and SHOP have a second share class.
    shares      = info.get("impliedSharesOutstanding") or info.get("sharesOutstanding") or 0
    sector      = info.get("sector") or sector
    industry    = info.get("industry") or ""
    company     = info.get("longName") or info.get("shortName") or row["company"]
    currency    = info.get("currency", "GBp" if is_ftse else "USD")

    # ── Helper: convert a yfinance price/target from its native currency to GBP ──
    # Most FTSE .L stocks quote in GBp (pence); divide by 100 → GBP.
    # A few .L stocks (e.g. IHG.L, MTLN.L) quote in USD or EUR on yfinance.
    def _to_gbp(value, src_currency=currency):
        """Convert a yfinance per-share value to GBP based on its source currency."""
        if value is None or (isinstance(value, float) and np.isnan(value)):
            return value
        # Check ORIGINAL case first: yfinance uses "GBp" for pence, "GBP" for pounds
        if src_currency == "GBp" or src_currency == "GBX" or src_currency == "GBx":
            return value / 100              # pence → pounds
        src = (src_currency or "GBP").upper()
        if src == "GBP":
            return value                    # already pounds
        elif src == "USD":
            return value / gbp_usd          # USD → GBP
        elif src == "EUR":
            return value * eur_gbp          # EUR → GBP
        else:
            log(f"  WARNING: unknown currency '{src_currency}' for {yf_t}, treating as GBp")
            return value / 100              # fallback: assume pence

    # Yahoo gives forwardEps, trailingEps and bookValue in the QUOTE currency
    # (pounds for lines quoted in pence), whatever the company reports in. Only
    # the financial statements are in the reporting currency. From 14 Oct to
    # 30 Dec 2026 these fields were converted from the reporting currency too,
    # so USD reporters' earnings and book value came out 21% low and EUR
    # reporters' 17% low. Proof: EDV.L showed 2.68 for twelve months when it had
    # earned $3.38 in nine; HSBA.L bookValue 7.57 x 1.27 = its $9.64 TNAV.
    def _info_to_gbp(v):
        if v is None or (isinstance(v, float) and np.isnan(v)):
            return np.nan
        return v if currency in ("GBp", "GBX", "GBx", "GBP") else _to_gbp(v)

    # ── Dividend fallback (2026-10-14) ────────────────────────────────────────
    # Yahoo stopped populating `dividendRate` on 2026-10-14, which silently
    # set DDM to NaN for every ticker and dropped it from all archetype blends
    # (46 signals flipped in one run). dividendYield x price reproduces the old
    # dividendRate almost exactly (ULVR 1.656 vs 1.65, IMB 1.685 vs 1.67), so
    # it is the primary fallback. trailingAnnualDividendRate is the second
    # fallback; it can arrive in the reporting currency (ULVR in EUR), so it is
    # converted via financialCurrency. Output is GBP for FTSE, USD otherwise,
    # matching the dividendRate convention.
    # Cross-check (added 2026-10-14): Yahoo's dividendYield can be wrong
    # (LAND.L showed 14.35% vs ~6.5% actual). When yield x price and the
    # trailing dividend disagree by more than 25%, take the lower of the two.
    div_source = "dividendRate"
    # dividendRate is in pounds for lines quoted in pence, but in the quote
    # currency for the USD and EUR lines (CPG, IHG, MTLN). Fixed 2026-12-30:
    # those were read as pounds, overstating the DDM by 18% to 27%.
    if div_rate and is_ftse and currency not in ("GBp", "GBX", "GBx", "GBP"):
        div_rate = _to_gbp(div_rate)
    if not div_rate:
        _from_yield = None
        _dy = info.get("dividendYield")
        if _dy and _dy > 0 and price:
            _dy = _dy / 100   # yfinance returns percent (3.5 = 3.5%, 0.89 = 0.89%)
            _px = _to_gbp(price) if is_ftse else price
            _from_yield = _dy * _px
        _from_trail = None
        _tr = info.get("trailingAnnualDividendRate")
        if _tr and _tr > 0:
            _fc = (info.get("financialCurrency") or ("GBP" if is_ftse else "USD"))
            _from_trail = _to_gbp(_tr, _fc if _fc != "GBp" else "GBP") if is_ftse else _tr
        if _from_yield and _from_trail:
            if max(_from_yield, _from_trail) / min(_from_yield, _from_trail) > 1.25:
                div_rate = min(_from_yield, _from_trail)
                div_source = (f"min(yield*price={_from_yield:.4f}, "
                              f"trailing={_from_trail:.4f}) - sources disagree")
            else:
                div_rate = _from_yield
                div_source = "dividendYield*price"
        elif _from_yield:
            div_rate = _from_yield
            div_source = "dividendYield*price"
        elif _from_trail:
            div_rate = _from_trail
            div_source = "trailingAnnualDividendRate"
        else:
            div_source = "none"
    # Check the headline rate against dividends actually paid (2026-12-30).
    # Payments are in the quote currency. Rules live in dividends.py.
    try:
        _dv = stock.dividends
        _paid = [(d.date(), _to_gbp(float(a)) if is_ftse else float(a)) for d, a in _dv.items()]
    except Exception as e:
        log(f"  {yf_t}: dividend history failed - {e}")
        _paid = None
    div_rate, _how, div_note = _dividends.resolve(yf_t, div_rate, _paid)
    if div_source != "dividendRate" or _how != "payments":
        log(f"  {yf_t}: dividend {div_rate:.4f} from {_how} (headline: {div_source})")
    if div_note:
        log(f"  {yf_t}: CHECK DIVIDEND - {div_note}")

    book_value  = info.get("bookValue")          # used by financial models
    roe         = info.get("returnOnEquity")      # used by financial models
    ebitda      = info.get("ebitda")              # used by Capital Markets model
    total_debt  = info.get("totalDebt") or 0
    total_cash  = info.get("totalCash") or 0
    net_debt    = total_debt - total_cash

    wacc = estimate_wacc(beta, is_ftse, sector)
    _fcf_rev = np.nan   # FCF per share in output currency, for the reverse DCF
    fcf_outlier = None  # outlier-year ratio from get_fcf_per_share (2026-11-16)
    ke   = estimate_ke(beta, is_ftse)            # cost of equity for financial stocks

    # ── Determine if this is a financial sub-sector stock ─────────────────────
    fin_subsector = get_fin_subsector(yf_t, sector, industry) if is_ftse else None

    # ── 3-year average EPS (PE/Alternatives fallback only) ────────────────────
    eps3 = get_eps_3yr_avg(stock, trail_eps) if fin_subsector else np.nan
    # Components passed to the Investigate check; the financial blend replaces
    # these keys with book/ddm/ern (2026-11-03).
    inv_components = None
    # Forward (recovery-case) target, added 2026-10-27. Stays NaN unless the
    # earnings safeguard dropped EPV and forward EPS is usable; then the
    # forward target is the same blend with EPV on forward EPS.
    epv_fwd_raw = np.nan
    fwd_target  = np.nan
    fwd_method  = None   # blend label of the forward target (2026-11-23)

    analyst_target_raw = info.get("targetMeanPrice")

    # ══════════════════════════════════════════════════════════════════════════
    # FINANCIAL SECTOR ROUTING (FTSE only)
    # ══════════════════════════════════════════════════════════════════════════
    if is_ftse and fin_subsector:
        financial_currency = (info.get("financialCurrency") or "GBP").upper()
        price_out = round(_to_gbp(price), 4)   # native currency → GBP

        # analyst target is in the same currency as currentPrice → convert to GBP
        analyst_target = round(_to_gbp(analyst_target_raw), 4) if analyst_target_raw else None
        analyst_target = usable_consensus(analyst_target, price_out, yf_t)

        # Statement figures (3yr EPS) are in the reporting currency. Yahoo's EPS
        # and book value are not: they go through _info_to_gbp. div_rate is GBP.
        def _fin_to_gbp(v):
            if v is None or (isinstance(v, float) and np.isnan(v)):
                return np.nan
            return v * statement_rate(financial_currency, "GBP", gbp_usd, eur_gbp)
        bv_gbp = _info_to_gbp(book_value) if book_value else None
        e3_gbp = _fin_to_gbp(eps3)

        # ── Route to sub-sector model ──────────────────────────────────────
        dcf_out = None   # financial stocks don't use DCF
        fcf_method = fin_subsector

        if fin_subsector in FIN_BLEND_WEIGHTS:
            ke += BANK_EM_PREMIUM.get(yf_t, 0.0)   # in ke itself, so the stored rate is the one used
            comps, target, fcf_method, fwd_target, fwd_method = val_financial_blend(
                fin_subsector, ke, bv_gbp, div_rate or 0,
                _info_to_gbp(trail_eps), _info_to_gbp(fwd_eps))
            def _c(v):
                return round(float(v), 4) if v is not None and not np.isnan(v) and v > 0 else None
            dcf_out = _c(comps["book"])   # col I: book excess-return value (banks)
            ddm_out = _c(comps["ddm"])    # col J: DDM at Ke
            epv_out = _c(comps["ern"])    # col K: EPS / Ke
            inv_components = {"book": dcf_out, "ddm": ddm_out, "ern": epv_out}
        elif fin_subsector == "Closed-end vehicle":
            # Compute NAV/share from balance sheet equity ÷ sharesOutstanding.
            # Do NOT use bookValue — yfinance uses the pre-split share count from
            # the balance sheet, which overstates NAV/share by the split factor.
            nav_val, target, fcf_method = val_investment_trust(stock, shares)
            # Balance-sheet equity is in the reporting currency (fixed 2026-10-15:
            # PSH.L reports in USD, so a $86.36 NAV was compared with a GBP price,
            # giving VR 2.17 instead of ~1.62).
            if financial_currency == "USD":
                nav_val, target = nav_val / gbp_usd, target / gbp_usd
            elif financial_currency == "EUR":
                nav_val, target = nav_val * eur_gbp, target * eur_gbp
            ddm_out = round(float(nav_val), 4) if nav_val and not np.isnan(nav_val) and nav_val > 0 else None
            epv_out = round(float(target),  4) if target  and not np.isnan(target)  and target  > 0 else None

        elif fin_subsector == "PE/Alternatives":
            target, fcf_method = val_pe_alternatives(bv_gbp or np.nan, ke, e3_gbp)
            ddm_out = None
            epv_out = round(float(target), 4) if target and not np.isnan(target) and target > 0 else None

        elif fin_subsector == "Capital Markets":
            # ebitda and net_debt: if USD company, convert
            ebitda_gbp   = (ebitda   / gbp_usd) if ebitda   and financial_currency == "USD" else ebitda
            net_debt_gbp = (net_debt / gbp_usd) if net_debt and financial_currency == "USD" else net_debt
            target, fcf_method = val_capital_markets(
                ebitda_gbp or np.nan, net_debt_gbp or np.nan, shares
            )
            ddm_out = None
            epv_out = round(float(target), 4) if target and not np.isnan(target) and target > 0 else None

        else:  # Financial Services catch-all
            ddm_val, epv_val, rim_val, target, fcf_method = val_other_financial(
                ke, div_rate or 0, _info_to_gbp(trail_eps), bv_gbp or np.nan, roe or np.nan
            )
            ddm_out = round(float(ddm_val), 4) if ddm_val and not np.isnan(ddm_val) and ddm_val > 0 else None
            epv_out = round(float(epv_val), 4) if epv_val and not np.isnan(epv_val) and epv_val > 0 else None
            # Residual income value into col I (2026-11-16, site audit): it is in the
            # target, so it must be shown with the other two parts.
            dcf_out = round(float(rim_val), 4) if rim_val and not np.isnan(rim_val) and rim_val > 0 else None

        # Fallback to analyst consensus if model returned nothing
        if target is None or (isinstance(target, float) and np.isnan(target)):
            target = analyst_target
            if not target:
                fcf_method = "No Valuation"
            else:
                fcf_method += "+Analyst"

        def clean_gbp(v):
            return round(float(v), 4) if v is not None and not np.isnan(float(v or np.nan)) and float(v) > 0 else None

        tgt_out      = clean_gbp(target)
        out_currency = "GBP"

    # ══════════════════════════════════════════════════════════════════════════
    # STANDARD (NON-FINANCIAL) VALUATION  — FTSE + US/Intl
    # ══════════════════════════════════════════════════════════════════════════
    else:
        # ── FCF / DCF ─────────────────────────────────────────────────────────
        # FIX: pass shares (actual count), not shares/price — the old code inflated
        # FCF per share by ~500x for FTSE stocks (price in pence) and ~100x for US stocks.
        fcf, fcf_method, fcf_yrs, fcf_outlier = get_fcf_per_share(stock, sector, shares, trail_eps or 0,
                                                    lease_adjust=is_ftse)
        fcf_src = fcf_method   # 'primary' | 'fallback' | 'skip' (2026-11-16: recorded in the label)
        if not is_ftse and fcf_src == "primary":   # statement currency -> quote currency
            fcf *= statement_rate(info.get("financialCurrency"), currency.upper(), gbp_usd, eur_gbp)
            if np.isnan(fcf):
                fcf_method = "skip"
        dcf_val = np.nan
        if not np.isnan(fcf) and fcf > 0:
            dcf_val = dcf_value(fcf, wacc)

        # ── DDM ───────────────────────────────────────────────────────────────
        ddm_val = ddm_value(div_rate, wacc) if div_rate and div_rate > 0 else np.nan

        # ── EPV ───────────────────────────────────────────────────────────────
        # Normalised P/E (PE_MULTIPLE) x EPS. Never the market's own forward P/E.
        # Fixed 2026-10-14: the original line was fwd_eps * min(fwd_pe, 22.5).
        # Yahoo's forwardPE is price / forwardEps, so whenever forward P/E was
        # under 22.5x that expression returned the share price itself (69 of 80
        # archetype names). EPV was not an independent valuation; it anchored
        # every blend to the market price. Present since the 2026-04-13 initial
        # commit.
        # Guard (added 2026-10-14): EPV is 'current earnings forever'. When
        # current earnings are not a reliable guide, EPV is dropped (not capped):
        #   - trailing EPS zero/negative (ENOG -$0.83 vs fwd $1.94; VTY -156p)
        #   - forward and trailing EPS more than 2x apart in either direction
        #     (BRBY 6p vs 56p: a 2x cap gave EPV 180p and a bogus Strong Sell;
        #     HBR 12c vs 62c would otherwise inflate on a recovery forecast).
        # Rule lives in signals.eps_guard (shared with financials, 2026-11-09).
        if not _signals.eps_guard(fwd_eps, trail_eps)[0]:
            epv_val = np.nan
        else:
            epv_val = epv_value(fwd_eps or trail_eps)
        # Forward case: when the guard dropped EPV, keep an EPV on forward EPS
        # for the second (forward) signal only. Never enters the model target.
        if np.isnan(epv_val) and fwd_eps and fwd_eps > 0:
            epv_fwd_raw = epv_value(fwd_eps)

        # ── Currency normalisation + blended target ───────────────────────────
        #
        # yfinance unit conventions for .L (FTSE) stocks:
        #   currentPrice          → GBp (pence)     ← divide by 100 → GBP
        #   targetMeanPrice       → GBp (pence)     ← divide by 100 → GBP
        #   dividendRate          → GBP (pounds)    ← already GBP, no division
        #   forwardEps/trailingEps→ GBP (pounds)    ← already GBP, no division
        #       (USD and EUR lines: the quote currency, converted by _info_to_gbp)
        #   cashflow statement    → company financial currency (GBP or USD)
        #       primary FCF from USD companies → divide by gbp_usd → GBP
        #       fallback FCF (trail_eps-based) → already GBP
        #
        # For non-FTSE (US/intl): all per-share data is in USD, no conversion needed.

        analyst_target = round(_to_gbp(analyst_target_raw), 4) if (analyst_target_raw and is_ftse) else analyst_target_raw

        if is_ftse:
            financial_currency = (info.get("financialCurrency") or "GBP").upper()
            price_out = round(_to_gbp(price), 4)   # native currency → GBP
            analyst_target = usable_consensus(analyst_target, price_out, yf_t)

            # A DCF from the cash flow statement is in the reporting currency.
            # EPV, and a DCF from the EPS fallback, are built on Yahoo's EPS, which
            # is in the quote currency (see _info_to_gbp). Fixed 2026-12-30: all of
            # them were converted from the reporting currency.
            def _rep_to_gbp(v):
                if v is None or (isinstance(v, float) and np.isnan(v)):
                    return np.nan
                return v * statement_rate(financial_currency, "GBP", gbp_usd, eur_gbp)

            _dcf_to_gbp = _info_to_gbp if fcf_src == "fallback" else _rep_to_gbp

            if not np.isnan(dcf_val) and dcf_val > 0:
                dcf_val_gbp = _dcf_to_gbp(dcf_val)
            else:
                dcf_val_gbp = np.nan
            epv_val = _info_to_gbp(epv_val)
            epv_fwd = _info_to_gbp(epv_fwd_raw)

            # For sectors where fallback FCF is unreliable (e.g. Basic Materials),
            # suppress the DCF entirely unless primary cashflow data was used.
            if sector in SKIP_FALLBACK_DCF_SECTORS and fcf_method == "fallback":
                dcf_val_gbp = np.nan

            # For sectors where DDM is unreliable (e.g. Basic Materials — commodity
            # miners/traders with variable distributions), suppress DDM from blending.
            if sector in SKIP_DDM_SECTORS:
                ddm_val = np.nan

            # ── Non-financial blend ───────────────────────────────────────────
            # Resolution order:
            #   1. Explicit Sub-Sector (col O) matching a non-fin archetype → use it.
            #   2. Blank Sub-Sector but Sector matches SECTOR_DEFAULT_ARCHETYPE → use the default.
            #   3. Otherwise → fall back to equal-weight + winsorise (the legacy default).
            #
            # Archetype weights are documented in NONFIN_ARCHETYPE_WEIGHTS and in
            # vault: Projects/eToro & Investing/Reference/2026-05-12 Archetype
            # Assignment Proposal.md and ...Sector Default Archetype Map.md.
            archetype = row.get("sub_sector", "")
            archetype_source = "explicit"
            if not (archetype and archetype in NONFIN_ARCHETYPE_WEIGHTS):
                sector_default = SECTOR_DEFAULT_ARCHETYPE.get(sector, "")
                if sector_default:
                    archetype = sector_default
                    archetype_source = "sector-default"
                else:
                    archetype = ""

            if archetype and archetype in NONFIN_ARCHETYPE_WEIGHTS:
                target, fcf_method_label = apply_archetype_blend(
                    dcf_val_gbp, ddm_val, epv_val, archetype
                )
                if archetype_source == "sector-default":
                    fcf_method_label = f"{fcf_method_label}[sector-default]"
                if not np.isnan(epv_fwd) and epv_fwd > 0:
                    fwd_target, fwd_method = apply_archetype_blend(
                        dcf_val_gbp, ddm_val, epv_fwd, archetype
                    )
                if np.isnan(target) and analyst_target:
                    target = analyst_target
                    fcf_method = "Analyst Consensus"
                elif np.isnan(target):
                    fcf_method = "No Valuation"
                else:
                    fcf_method = fcf_method_label
                    # DCF from the earnings fallback (2026-11-16, site audit): say so in the
                    # label, as +DCFcap2x does, so pages describe the DCF correctly.
                    if (fcf_src == "fallback" and not np.isnan(dcf_val_gbp) and dcf_val_gbp > 0
                            and "dcf" in _signals._blend_weights(fcf_method)):
                        fcf_method = f"{fcf_method}+DCFfallback"
            else:
                # Default path: winsorise outliers (clamp at median*3 / median/3)
                # rather than dropping them. Dropping caused boundary instability
                # (KGF 2026-05-12: 427p → 216p on unchanged components). The
                # winsorised mean is what unclassified tickers use until the
                # archetype framework is extended to the wider universe.
                vals = [v for v in [dcf_val_gbp, ddm_val, epv_val]
                        if not np.isnan(v) and v > 0]
                if vals:
                    if len(vals) > 1:
                        med = float(np.median(vals))
                        upper, lower = med * 3, med / 3
                        vals = [min(max(v, lower), upper) for v in vals]
                    target = float(np.mean(vals))
                    fcf_method = label_components(fcf_method, dcf=dcf_val_gbp, ddm=ddm_val, epv=epv_val)
                elif analyst_target:
                    target = analyst_target
                    fcf_method = "Analyst Consensus"
                else:
                    target = np.nan
                    fcf_method = "No Valuation"

            # ── Apply Blend Override from Tickers!P (legacy, 2026-04-30) ──────
            # Per-stock subset switches (drop_dcf, ddm_only, etc). Retained for
            # backward compatibility with tickers that have an override set but
            # not yet been moved to the archetype framework. If both an archetype
            # AND an override are present, the archetype wins and the override
            # is logged as ignored.
            override = row.get("blend_override", "")
            if override and target is not None and not np.isnan(target):
                if archetype and archetype in NONFIN_ARCHETYPE_WEIGHTS:
                    log(f"  {row.get('yf_ticker', '?')}: Blend Override "
                        f"'{override}' ignored (archetype '{archetype}' takes precedence)")
                else:
                    target, fcf_method = apply_blend_override(
                        target, override, dcf_val_gbp, ddm_val, epv_val, fcf_method
                    )

            def clean_gbp(v):
                return round(float(v), 4) if v is not None and not np.isnan(v) and v > 0 else None

            dcf_out = clean_gbp(dcf_val_gbp)
            if dcf_out and fcf and not np.isnan(fcf) and fcf > 0:
                _fcf_rev = _dcf_to_gbp(fcf)
            ddm_out = clean_gbp(ddm_val)
            epv_out = clean_gbp(epv_val)
            tgt_out = clean_gbp(target) if target and not np.isnan(target) else None
            out_currency = "GBP"

        else:
            # Non-FTSE: all metrics in USD — only the shares bug fix above was needed.
            # Winsorise outliers (mirroring the FTSE branch) instead of dropping them,
            # so the blend is stable across the 3x boundary.
            analyst_target = usable_consensus(analyst_target_raw, price, yf_t)
            vals = [v for v in [dcf_val, ddm_val, epv_val] if not np.isnan(v) and v > 0]
            if vals:
                if len(vals) > 1:
                    med = float(np.median(vals))
                    upper, lower = med * 3, med / 3
                    vals = [min(max(v, lower), upper) for v in vals]
                target = float(np.mean(vals))
                fcf_method = label_components(fcf_method, dcf=dcf_val, ddm=ddm_val, epv=epv_val)
            elif analyst_target:
                target = analyst_target
                fcf_method = "Analyst Consensus"
            else:
                target = np.nan
                fcf_method = "No Valuation"

            # Apply Blend Override (rare for non-FTSE but symmetric with FTSE branch)
            override = row.get("blend_override", "")
            if override and target is not None and not np.isnan(target):
                target, fcf_method = apply_blend_override(
                    target, override, dcf_val, ddm_val, epv_val, fcf_method
                )

            def clean(v):
                return round(v, 4) if not np.isnan(v) and v > 0 else None
            price_out  = round(price, 4)
            dcf_out    = clean(dcf_val)
            if dcf_out and fcf and not np.isnan(fcf) and fcf > 0:
                _fcf_rev = fcf
            ddm_out    = clean(ddm_val)
            epv_out    = clean(epv_val)
            tgt_out    = clean(target) if not np.isnan(target) else None
            out_currency = "USD"

    value_ratio = round(tgt_out / price_out, 2) if tgt_out and price_out else None

    # Market-implied growth (wired in 2026-10-14; functions added 2026-07-23).
    # The 5yr FCF growth today's price needs under the model's own DCF, graded
    # against the model's flat 5% assumption. Diagnostic only, not the signal.
    implied_g, rev_verdict = np.nan, ""
    if _fcf_rev and not np.isnan(_fcf_rev) and _fcf_rev > 0 and price_out:
        implied_g   = reverse_dcf_growth(price_out, _fcf_rev, wacc)
        rev_verdict = classify_reverse_dcf(implied_g, GROWTH_5Y)

    # Signal - thresholds and the single-source cap live in signals.py
    # (2026-10-27) so every output uses the same rule.
    if value_ratio:
        signal = _signals.raw_signal(value_ratio)
    else:
        signal = "No Signal"

    # Single-component cap (added 2026-10-14, switched OFF 2026-10-27 via
    # signals.CAP_SINGLE_SOURCE; single-source names are now flagged instead).
    # Original rationale: when only one of DCF/DDM/EPV
    # survives the archetype blend, no Strong Buy / Strong Sell. One model
    # cannot carry a high-conviction call. Same for the Analyst Consensus
    # fallback, which is a single outside view rather than the model.
    if value_ratio and signal != _signals.signal(value_ratio, fcf_method):
        signal = _signals.signal(value_ratio, fcf_method)
        fcf_method = f"{fcf_method}+SingleComponent"

    # Forward (recovery-case) signal + Investigate flag (2026-10-27). Where no
    # forward target exists the forward view equals the model view.
    if fwd_target is not None and not np.isnan(fwd_target) and fwd_target > 0 and price_out:
        fwd_tgt_out = round(float(fwd_target), 4)
        fwd_vr      = round(fwd_tgt_out / price_out, 2)
        fwd_signal  = _signals.signal(fwd_vr)
    else:
        fwd_tgt_out, fwd_signal = tgt_out, signal
    # Investigate: reasons string (rules in signals.investigate_reasons)
    _reasons = _signals.investigate_reasons(
        signal, fwd_signal, fcf_method,
        inv_components or {"dcf": dcf_out, "ddm": ddm_out, "epv": epv_out}, value_ratio,
        # Near-guard flag only where earnings feed the target (not NAV, EV/EBITDA or book methods)
        eps_ratio=(None if str(fcf_method).startswith(("CEV:", "CM:", "PE:"))
                   else _signals.eps_guard(fwd_eps, trail_eps)[1]),
        ticker=yf_t,
        # Only where the DCF actually feeds the target
        fcf_ratio=(fcf_outlier if "dcf" in _signals._blend_weights(fcf_method)
                   or str(fcf_method).startswith("primary") else None),   # "primary" = winsorised mean, DCF included
        # Forward blend label, only when a separate forward target exists (2026-11-23)
        forward_method=(fwd_method if fwd_tgt_out is not None and fwd_tgt_out != tgt_out else None))
    if div_note:   # 2026-12-30: dividend needs a check by hand (dividends.py)
        _reasons.append(f"check dividend ({div_note})")
    investigate_flag = "; ".join(_reasons) if _reasons else None

    # Sanity check: if target < price, signal must never be Buy or Strong Buy
    if value_ratio and tgt_out and price_out and tgt_out < price_out:
        assert signal not in ("Strong Buy", "Buy"), (
            f"Signal inversion detected for {yf_t}: target={tgt_out} < price={price_out} "
            f"but signal='{signal}' (value_ratio={value_ratio}). "
            f"Check that value_ratio = target/price, not price/target."
        )

    # Under offer (2026-11-16): the published signal is replaced; target,
    # components and forward view stay in the sheet as the deal-break reference.
    if _signals.is_under_offer(yf_t):
        signal = _signals.UNDER_OFFER

    # Both in output currency (2026-12-30: was pounds over pence for .L stocks)
    yield_ = round(div_rate / price_out * 100, 2) if div_rate and price_out else 0
    subsector_label = fin_subsector or ""

    log(f"  {yf_t:<12} [{subsector_label or 'Standard':<20}] price={price_out}  target={tgt_out}  ratio={value_ratio}  → {signal}")

    # Compute Val 4 + sub-sector for the return dict (only meaningful for
    # financial-sector tickers; blank/None for everything else).
    val4_out = None       # earnings-anchored method retired 2026-11-03
    norm_eps_out = None
    sub_sector_label = row.get("sub_sector", "")
    return {
        "Ticker":        yf_t,
        "etoro_ticker":  row["etoro_ticker"],
        "Name":          company,
        "Sector":        sector,
        "Fin_Subsector": subsector_label,
        "Sub_Sector":    sub_sector_label,            # Tickers!O — financial classification
        "Normalised_EPS": norm_eps_out,                # GBP per share
        "Val4_EarnAnch": val4_out,                     # retired 2026-11-03, always None
        "Blend_Override": row.get("blend_override", ""),
        "Beta":          round(info.get("beta"), 3) if info.get("beta") else None,
        "WACC":          f"{wacc*100:.2f}%",
        "Ke":            f"{ke*100:.2f}%",
        "Current Price": price_out,
        "raw_price":     round(_to_gbp(price) * 100, 4) if (is_ftse and currency and currency != "GBp") else price,  # always GBp for FTSE, USD for US
        "price_currency": currency,
        "Target Price":  tgt_out,
        "Value_Ratio":   value_ratio,
        "Signal":        signal,
        "Int_Val_DCF":   dcf_out,
        "Int Val Div":   ddm_out,
        "Int Val PE":    epv_out,
        "Analyst_Target": analyst_target_raw,
        "Yield":         f"{yield_:.2f}%",
        "FCF_Flag":      fcf_method,
        "Implied_Growth": (round(float(implied_g), 4) if implied_g is not None
                           and not np.isnan(implied_g) else None),
        "Rev_Verdict":   rev_verdict,
        "Forward_Target": fwd_tgt_out,                 # recovery case, GBP (2026-10-27)
        "Forward_Signal": fwd_signal,
        "Investigate":    investigate_flag,
        "Currency":      out_currency,
        "is_ftse":       is_ftse,
    }


# ── Update Assumptions sheet ─────────────────────────────────────────────────
def update_assumptions(wb, results: list[dict]):
    ws = wb["Assumptions"]
    gbp_usd = read_gbp_usd(wb)

    # Build ticker → row map
    ticker_row = {}
    for row in ws.iter_rows(min_row=7, max_row=300):
        if row[0].value:
            ticker_row[str(row[0].value).strip()] = row[0].row

    now_str   = datetime.now().strftime("%Y-%m-%d %H:%M")
    updated   = 0
    skipped   = []

    # ── Step 1: Roll current signal → Previous Signal (col P) BEFORE updating ──
    # This preserves what the signal was before today's run, enabling Daily Summary
    # to highlight changes. Only roll if Current Signal (col Q) is already populated.
    rolled = 0
    for row in ws.iter_rows(min_row=7, max_row=300):
        q_cell = row[16] if len(row) > 16 else None   # col Q = index 16 (1-based col 17)
        p_cell = row[15] if len(row) > 15 else None   # col P = index 15 (1-based col 16)
        if q_cell and p_cell and q_cell.value:
            p_cell.value = q_cell.value
            rolled += 1
    log(f"Assumptions: rolled {rolled} signals P←Q (prev←current)")

    # Headers for the market-implied growth columns (row 6 is the column header)
    if ws.cell(row=6, column=21).value != "Implied 5yr Growth":
        ws.cell(row=6, column=21).value = "Implied 5yr Growth"
        ws.cell(row=6, column=22).value = "Market Expectation"
    # Forward signal columns (W, X, Y), added 2026-10-27
    for _col, _hdr in ((23, "Forward Target"), (24, "Forward Signal"), (25, "Investigate")):
        if ws.cell(row=6, column=_col).value != _hdr:
            ws.cell(row=6, column=_col).value = _hdr

    for r in results:
        etoro_t = r["etoro_ticker"]
        # Yahoo ticker as a fallback: SN.L's eToro ticker was entered as "F", so
        # its row was skipped without a word from March to December 2026.
        row_num = ticker_row.get(etoro_t) or ticker_row.get(r["Ticker"])
        if not row_num:
            skipped.append(etoro_t)
            continue

        is_ftse  = r["is_ftse"]
        fmt      = "£#,##0.00" if is_ftse else "$#,##0.00"

        # col B = Company Name
        name = r.get("Name", "")
        if name:
            c = ws.cell(row=row_num, column=2, value=name)
            c.font = NORMAL_FONT

        # col C = Sector (prefer financial sub-sector label for financial stocks)
        sector_label = r.get("Fin_Subsector") or r.get("Sector", "")
        if sector_label:
            c = ws.cell(row=row_num, column=3, value=sector_label)
            c.font = NORMAL_FONT

        # col D = Beta
        c = ws.cell(row=row_num, column=4)
        c.value = r.get("Beta")   # None clears it (2026-12-30: BBOX kept an old beta)
        c.font = NORMAL_FONT
        c.number_format = "0.000"

        # Financials are discounted at Ke, which carries the HSBA/STAN premium
        wacc_str = r.get("Ke" if r.get("Fin_Subsector") else "WACC", "")
        try:
            wacc_val = float(wacc_str.replace("%","")) / 100
            _set_blue(ws, row_num, 5, wacc_val, "0.00%")  # E
        except Exception:
            pass

        # Always write the component, including None. Fixed 2026-10-14: the old
        # 'if v is not None' guard left last-good DCF/DDM/EPV values in the sheet
        # when a component was suppressed or unavailable (GLEN DCF 0.258 shown
        # while the blend ran on EPV alone), so the sheet and JSON no longer
        # matched the blend actually used.
        # NB openpyxl ws.cell(value=None) does not clear a cell, so set .value
        # explicitly.
        for col, key in [(9,"Int_Val_DCF"), (10,"Int Val Div"), (11,"Int Val PE")]:
            _set_blue(ws, row_num, col, r.get(key), fmt)
            ws.cell(row=row_num, column=col).value = r.get(key)

        # col L = Python/Analyst target
        # None clears it (2026-12-30: VTY, FXPO and ACHR showed "No Valuation"
        # beside a target left over from an earlier run).
        tgt = r.get("Target Price")
        _set_blue(ws, row_num, 12, tgt, fmt)
        ws.cell(row=row_num, column=12).value = tgt

        # col M = FCF method
        c = ws.cell(row=row_num, column=13, value=r.get("FCF_Flag",""))
        c.font = INPUT_BLUE; c.alignment = CENTER

        # col N = last updated
        c = ws.cell(row=row_num, column=14, value=now_str)
        c.font = UPDATED_GREEN; c.alignment = CENTER

        # ── Step 2: Write Current Signal (col Q) AFTER updating values ──
        signal = r.get("Signal", "")
        if signal:
            c = ws.cell(row=row_num, column=17, value=signal)
            c.font  = UPDATED_GREEN
            c.alignment = CENTER

        # ── Step 3: Write financial-sector model-fix columns (R, S, T) ──
        # 2026-04-30 — added by the financial-sector model fix.
        sub_sector = r.get("Sub_Sector", "")
        if sub_sector:
            c = ws.cell(row=row_num, column=18, value=sub_sector)
            c.font = INPUT_BLUE; c.alignment = CENTER
        # Cols S, T (normalised EPS, earnings-anchored value) retired 2026-11-03.
        # Written blank every run so old values do not linger.
        for _col in (19, 20):
            ws.cell(row=row_num, column=_col).value = r.get(
                "Normalised_EPS" if _col == 19 else "Val4_EarnAnch")

        # ── Step 4: Market-implied growth (cols U, V), added 2026-10-14 ──
        c = ws.cell(row=row_num, column=21)
        c.value = r.get("Implied_Growth")
        c.font = INPUT_BLUE; c.number_format = "0.0%"
        c = ws.cell(row=row_num, column=22)
        c.value = r.get("Rev_Verdict") or None
        c.font = INPUT_BLUE; c.alignment = CENTER

        # ── Step 5: Forward signal (cols W, X, Y), added 2026-10-27 ──
        c = ws.cell(row=row_num, column=23)
        c.value = r.get("Forward_Target")
        c.font = INPUT_BLUE; c.number_format = fmt
        c = ws.cell(row=row_num, column=24)
        c.value = r.get("Forward_Signal") or None
        c.font = INPUT_BLUE; c.alignment = CENTER
        c = ws.cell(row=row_num, column=25)
        c.value = r.get("Investigate")
        c.font = INPUT_BLUE; c.alignment = CENTER

        updated += 1

    log(f"Assumptions: updated {updated} rows")
    if skipped:
        log(f"WARNING: valued but no Assumptions row, so not saved: {', '.join(skipped)}")


# ── Save CSVs ─────────────────────────────────────────────────────────────────
def save_csvs(results: list[dict]):
    ftse_rows = [r for r in results if r["is_ftse"]]
    intl_rows = [r for r in results if not r["is_ftse"]]

    ftse_cols = ["Ticker","Name","Fin_Subsector","WACC","Ke","Int Val Div","Int Val PE","Int_Val_DCF",
                 "Target Price","Current Price","Value_Ratio","Yield","Signal","FCF_Flag"]
    intl_cols = ["Ticker","Name","Sector","Current Price","Target Price","Value_Ratio",
                 "Signal","FCF_Flag","Yield","Analyst_Target","WACC"]

    def _write(path, rows, cols):
        with open(path, "w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
            w.writeheader()
            w.writerows(rows)
        log(f"Saved {path.name} ({len(rows)} rows)")

    _write(REPORTS_DIR / "ftse_report.csv",  ftse_rows, ftse_cols)
    _write(REPORTS_DIR / "intl_report.csv",  intl_rows, intl_cols)

    # Mirror to OneDrive if available (PC only, see ONEDRIVE_DIR)
    if ONEDRIVE_DIR is None:
        return
    try:
        ONEDRIVE_DIR.mkdir(parents=True, exist_ok=True)
        _write(ONEDRIVE_DIR / "ftse_report.csv", ftse_rows, ftse_cols)
        _write(ONEDRIVE_DIR / "intl_report.csv", intl_rows, intl_cols)
    except Exception as e:
        log(f"OneDrive save skipped: {e}")


# ── Discord notification ──────────────────────────────────────────────────────
def notify_discord(results: list[dict]):
    if not DISCORD_WEBHOOK:
        return
    strong_buys  = [r["Ticker"] for r in results if r["Signal"] == "Strong Buy"]
    strong_sells = [r["Ticker"] for r in results if r["Signal"] == "Strong Sell"]
    msg = (
        f"**Valuation Run Complete** — {datetime.now().strftime('%Y-%m-%d %H:%M')}\n"
        f"Tickers valued: {len(results)}\n"
        f"Strong Buys ({len(strong_buys)}): {', '.join(strong_buys[:10])}\n"
        f"Strong Sells ({len(strong_sells)}): {', '.join(strong_sells[:10])}"
    )
    try:
        requests.post(DISCORD_WEBHOOK, json={"content": msg, "username": "Valuation Bot"}, timeout=10)
    except Exception as e:
        log(f"Discord notification failed: {e}")


# ── Fallback price updater ────────────────────────────────────────────────────
# Maps eToro tickers that need a different Yahoo Finance symbol for price lookup
PRICE_YF_OVERRIDE = {
    "BTC":  "BTC-USD",
    "ETH":  "ETH-USD",
    "SOL":  "SOL-USD",
}

def update_fallback_prices(wb, results: list[dict]):
    """
    Writes live prices into column N (Manual Price Override) of the Tickers sheet
    for every ticker — both those processed by valuation.py and those skipped
    (ETFs, Crypto, Bonds, Cash).

    The Portfolio L formula checks Tickers!N first before falling back to
    STOCKHISTORY, so these values ensure prices display correctly even when
    Microsoft's data feed is unavailable or returns bad data.

    Price units written to Tickers N:
      FTSE (.L) stocks → GBp (pence)  — same unit as STOCKHISTORY returns
      US / intl stocks → USD
      Crypto (BTC etc.)→ USD
      ETFs (.L)        → GBp (pence)

    Results from the valuation loop already carry raw_price (the yfinance price
    before any unit conversion), so no extra network calls are needed for those
    tickers.  Skipped tickers (ETFs, Crypto, Bonds) are fetched separately.
    """
    ws = wb["Tickers"]

    # ── Build lookup: yf_ticker → (row_number, market, asset_type) ────────────
    ticker_info = {}   # yf_ticker (col F) → (row, market, asset_type)
    for row in ws.iter_rows(min_row=3, max_row=400):
        yf_t    = str(row[5].value or "").strip()   # col F = Yahoo Finance Ticker
        market  = str(row[6].value or "").strip()   # col G = Market
        asset_t = str(row[8].value or "").strip()   # col I = Asset Type
        etoro_t = str(row[3].value or "").strip()   # col D = eToro Ticker
        if yf_t:
            ticker_info[yf_t] = {
                "row":      row[5].row,
                "market":   market,
                "asset":    asset_t,
                "etoro":    etoro_t,
            }

    if not ticker_info:
        log("update_fallback_prices: no tickers found in Tickers sheet")
        return

    written = 0
    fetched = 0
    skipped = 0

    # ── Step 1: write prices for tickers already processed by valuation loop ──
    # raw_price = original yfinance price (GBp for FTSE, USD for US/intl)
    results_map = {r["Ticker"]: r["raw_price"] for r in results if r.get("raw_price")}
    for yf_t, info in ticker_info.items():
        if yf_t in results_map:
            raw = results_map[yf_t]
            if raw and raw > 0:
                ws.cell(row=info["row"], column=14).value = round(float(raw), 4)
                written += 1

    log(f"  Fallback prices from valuation results: {written} tickers written")

    # ── Step 2: fetch prices for SKIPPED tickers (ETF, Crypto, Bond, Cash) ────
    skipped_rows = {
        yf_t: info for yf_t, info in ticker_info.items()
        if yf_t not in results_map
    }
    log(f"  Fetching prices for {len(skipped_rows)} skipped tickers (ETFs, Crypto, etc.)...")

    for yf_t, info in skipped_rows.items():
        etoro_t = info["etoro"]
        market  = info["market"]
        asset_t = info["asset"]

        # Resolve the actual yfinance symbol (handle crypto overrides)
        yf_sym = PRICE_YF_OVERRIDE.get(etoro_t) or PRICE_YF_OVERRIDE.get(yf_t) or yf_t
        if not yf_sym:
            skipped += 1
            continue

        try:
            stock = yf.Ticker(yf_sym)
            price = stock.fast_info.last_price
            if not price or price <= 0:
                skipped += 1
                continue

            # For FTSE ETFs/bonds: yfinance returns GBp (pence) — write as-is
            # For US/crypto: yfinance returns USD — write as-is
            ws.cell(row=info["row"], column=14).value = round(float(price), 4)
            fetched += 1
            time.sleep(0.2)   # polite delay for skipped tickers

        except Exception as e:
            log(f"  Price fetch failed for {yf_t} ({yf_sym}): {e}")
            skipped += 1

    log(f"  Fallback prices fetched for skipped tickers: {fetched} written, {skipped} unavailable")
    log(f"  Tickers N column updated: {written + fetched} total prices written")


# ── Update Tickers sheet metadata (Company Name + Sector) ────────────────────
def update_tickers_metadata(wb, results: list[dict]):
    """
    Writes Company Name (col B) and Sector (col H) back to the Tickers sheet
    for all tickers — processed tickers use data already fetched by the valuation
    loop; skipped tickers (ETFs, Crypto, Bonds) are fetched separately.
    """
    ws = wb["Tickers"]

    # Build lookup: yf_ticker → row_number
    ticker_rows = {}
    for row in ws.iter_rows(min_row=3, max_row=400):
        yf_t = str(row[5].value or "").strip()   # col F = Yahoo Finance Ticker
        if yf_t:
            ticker_rows[yf_t] = row[5].row

    if not ticker_rows:
        log("update_tickers_metadata: no tickers found in Tickers sheet")
        return

    updated = 0

    # ── Step 1: write metadata for tickers already processed by valuation loop ──
    results_map = {r["Ticker"]: r for r in results}
    for yf_t, row_num in ticker_rows.items():
        r = results_map.get(yf_t)
        if not r:
            continue
        name   = r.get("Name", "")
        sector = r.get("Sector", "")
        if name:
            c = ws.cell(row=row_num, column=2, value=name)
            c.font = NORMAL_FONT
        if sector:
            c = ws.cell(row=row_num, column=8, value=sector)
            c.font = NORMAL_FONT
        if name or sector:
            updated += 1

    log(f"  Tickers metadata: {updated} rows updated from valuation results")

    # ── Step 2: fetch metadata for skipped tickers (ETFs, Crypto, Bonds, Cash) ──
    skipped_tickers = [yf_t for yf_t in ticker_rows if yf_t not in results_map]
    log(f"  Fetching metadata for {len(skipped_tickers)} skipped tickers...")
    fetched = 0
    for yf_t in skipped_tickers:
        row_num = ticker_rows[yf_t]
        try:
            stock = yf.Ticker(yf_t)
            info  = stock.info or {}
            name   = info.get("longName") or info.get("shortName") or ""
            sector = info.get("sector") or ""
            if name:
                c = ws.cell(row=row_num, column=2, value=name)
                c.font = NORMAL_FONT
            if sector:
                c = ws.cell(row=row_num, column=8, value=sector)
                c.font = NORMAL_FONT
            if name or sector:
                fetched += 1
            time.sleep(0.3)
        except Exception as e:
            log(f"  Metadata fetch failed for {yf_t}: {e}")

    log(f"  Tickers metadata: {fetched} skipped tickers updated from yfinance")


# ── Main ──────────────────────────────────────────────────────────────────────
def main():
    _rotate_log()
    log("=" * 60)
    log("valuation.py  starting")
    log("=" * 60)

    if not MASTER.exists():
        log(f"ERROR: {MASTER} not found")
        sys.exit(1)

    wb      = openpyxl.load_workbook(str(MASTER))
    gbp_usd = refresh_gbp_usd(wb)
    eur_gbp = fetch_eur_gbp()

    tickers = load_tickers(wb)
    log(f"Processing {len(tickers)} tickers...\n")

    results = []
    for i, row in enumerate(tickers, 1):
        log(f"[{i}/{len(tickers)}] {row['yf_ticker']}")
        result = value_ticker(row, gbp_usd, eur_gbp)
        if result:
            results.append(result)
        time.sleep(0.4)   # be polite to Yahoo Finance

    log(f"\nValuation complete: {len(results)}/{len(tickers)} tickers valued")

    # Update Assumptions sheet
    update_assumptions(wb, results)

    # Write live prices to Tickers!N (Manual Price Override) for ALL tickers.
    # Processed tickers use the price already fetched above (no extra calls).
    # Skipped tickers (ETFs, Crypto, Bonds) are fetched separately.
    # Portfolio L reads Tickers!N first, so this acts as a reliable fallback
    # whenever STOCKHISTORY returns bad/stale data.
    log("Writing fallback prices to Tickers!N...")
    update_fallback_prices(wb, results)

    # Write Company Name and Sector back to Tickers sheet for all tickers
    log("Writing Company Name and Sector to Tickers sheet...")
    update_tickers_metadata(wb, results)

    # Save workbook
    wb.save(str(MASTER))
    log(f"Saved → {MASTER}")

    # Save CSVs
    save_csvs(results)

    # Discord
    notify_discord(results)

    # Summary
    signals = {}
    for r in results:
        signals[r["Signal"]] = signals.get(r["Signal"], 0) + 1
    log("\nSignal summary:")
    for sig, count in sorted(signals.items(), key=lambda x: x[1], reverse=True):
        log(f"  {sig:<15} {count}")

    log("\nvaluation.py complete.")


if __name__ == "__main__":
    main()
