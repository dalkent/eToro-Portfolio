#!/usr/bin/env python3
"""
reverse_dcf.py — standalone reverse-DCF diagnostic (NOT part of eToro.bat).

What it does
------------
For each current holding, it reads the forward DCF (Val 1) and WACC that the
main pipeline already wrote into data/etoro_master.json, backs out the implied
free cash flow per share (your forward DCF always uses the GROWTH_5Y constant,
so this inversion is exact), fetches the live price from Yahoo, and solves for
the 5-year growth rate the market is currently pricing in. It then grades that
implied growth against a benchmark.

Why it's built this way
-----------------------
Reusing Val 1 keeps units consistent automatically: Val 1 is in GBP for FTSE
names and USD for US names, and the price is converted to match (Yahoo quotes
.L tickers in pence, so we divide by 100). No FCF re-derivation, no branch-by-
branch unit handling. It also imports the engine functions from valuation.py,
so there is a single source of truth for the maths.

Safe to run any time. It only reads files and Yahoo; it writes nothing back to
the workbook or JSON, so it cannot affect eToro.bat.

Usage
-----
    python scripts\\reverse_dcf.py
"""
import json
import sys
from pathlib import Path

import yfinance as yf

SCRIPTS = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPTS))
from valuation import (                      # engine — single source of truth
    dcf_value,
    reverse_dcf_growth,
    classify_reverse_dcf,
    GROWTH_5Y,
    TERMINAL_GROWTH,
)

DATA = SCRIPTS.parent / "data"

# Sectors where Val 1 is NOT a plain FCF DCF (banks use DDM, etc.) or where a
# DCF is meaningless. Reverse DCF only applies to FCF-based valuations.
NON_DCF_SECTORS = {
    "Banks", "General Insurance", "Life Insurance", "Asset Management",
    "Capital Markets", "Closed-end vehicle", "Financial Services",
    "PE/Alternatives", "Corp Bonds", "Crypto",
}


def held_tickers() -> dict:
    """Return {yahoo_ticker: name} for current holdings."""
    cp = json.loads((DATA / "combined_portfolio.json").read_text(encoding="utf-8"))
    out = {}
    for h in cp.get("holdings", []):
        y = h.get("yahoo") or h.get("ticker")
        if y:
            out[y] = h.get("name", "")
    return out


def is_nan(x) -> bool:
    return x is None or x != x        # NaN != NaN


def main() -> None:
    master = json.loads((DATA / "etoro_master.json").read_text(encoding="utf-8"))
    vals = {r["Ticker"]: r for r in master["assumptions"]["valuations"]}
    held = held_tickers()

    rows = []
    for t, name in sorted(held.items()):
        r = vals.get(t)
        if not r:
            continue
        sector = r.get("Sector") or ""
        val1 = r.get("Val 1 (DCF / Banks:DDM)")
        wacc = r.get("WACC")
        if sector in NON_DCF_SECTORS:
            continue
        if not val1 or not wacc or wacc <= TERMINAL_GROWTH:
            continue

        # Back out the effective FCF/share from the pipeline's forward DCF.
        # dcf_value is linear in fcf, so fcf = Val1 / shape(wacc, GROWTH_5Y).
        shape = dcf_value(1.0, wacc, GROWTH_5Y, TERMINAL_GROWTH)
        if not shape or shape <= 0:
            continue
        fcf_eff = val1 / shape

        tk = yf.Ticker(t)
        try:
            px = tk.fast_info.last_price
        except Exception as e:                       # noqa: BLE001
            rows.append([t, sector, round(val1, 2), f"{wacc*100:.1f}%",
                         None, "n/a", f"price error: {e}"])
            continue
        if px is None:
            rows.append([t, sector, round(val1, 2), f"{wacc*100:.1f}%",
                         None, "n/a", "no live price"])
            continue

        price = px / 100.0 if t.endswith(".L") else px   # Yahoo .L is in pence
        implied = reverse_dcf_growth(price, fcf_eff, wacc)

        # Benchmark cascade: consensus growth proxy -> None (function uses hurdle).
        bench = None
        try:
            bench = tk.info.get("earningsGrowth")   # rough 1yr proxy; refine later
        except Exception:                           # noqa: BLE001
            bench = None

        verdict = classify_reverse_dcf(implied, bench)
        impg = "n/a" if is_nan(implied) else f"{implied*100:+.0f}%"
        rows.append([t, sector, round(val1, 2), f"{wacc*100:.1f}%",
                     round(price, 2), impg, verdict])

    # ---- print table ----
    hdr = f"{'Ticker':10}{'Sector':20}{'DCF V1':>9}{'WACC':>7}{'Price':>10}{'ImpliedG':>10}  Verdict"
    print(hdr)
    print("-" * len(hdr))
    order = {"Priced for perfection": 0, "Demanding": 1, "In line": 2,
             "Cheap vs expectations": 3, "Prices ~no growth": 4, "n/a": 5}
    for row in sorted(rows, key=lambda x: order.get(x[6], 9)):
        t, sector, val1, wacc, price, impg, verdict = row
        print(f"{t:10}{sector[:18]:20}{str(val1):>9}{wacc:>7}"
              f"{str(price):>10}{impg:>10}  {verdict}")
    print(f"\n{len(rows)} FCF-based holdings evaluated. "
          "Financials, trusts, crypto and bonds are skipped by design.")


if __name__ == "__main__":
    main()
