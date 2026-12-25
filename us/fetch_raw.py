#!/usr/bin/env python3
"""Save raw Yahoo data for the US pilot to us/snapshots/YYYY-MM-DD.json.

Reads and writes nothing outside the us/ folder: no workbook, no Drive, no site.
Usage: python us/fetch_raw.py
"""
import json, sys, time
from datetime import datetime, timezone
from pathlib import Path

import yfinance as yf

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from universe import FX, UK_TICKERS, US_TICKERS


def frame(df):
    """Statement -> {row label: {period end: value}}, blanks dropped."""
    if df is None or df.empty:
        return {}
    return {str(ix): {str(c)[:10]: float(v) for c, v in row.items() if v == v and v is not None}
            for ix, row in df.iterrows()}


def fetch(ticker):
    t = yf.Ticker(ticker)
    info = {k: v for k, v in (t.info or {}).items()
            if isinstance(v, (int, float, str, bool)) and k != "longBusinessSummary"}
    if not info.get("regularMarketPrice"):
        raise ValueError("no price")
    return {"info": info, "cashflow": frame(t.cashflow),
            "balance_sheet": frame(t.balance_sheet), "income_stmt": frame(t.income_stmt)}


def main():
    out = {"fetched_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
           "yfinance": yf.__version__, "fx": {}, "tickers": {}, "errors": {}}
    for f in FX:
        try:
            out["fx"][f] = float(yf.Ticker(f).fast_info.last_price)
        except Exception as e:
            out["errors"][f] = repr(e)
    for tk in US_TICKERS + UK_TICKERS:
        for attempt in range(3):
            try:
                out["tickers"][tk] = fetch(tk)
                out["errors"].pop(tk, None)
                break
            except Exception as e:
                out["errors"][tk] = repr(e)
                time.sleep(3 * (attempt + 1))
        print(tk, "ok" if tk in out["tickers"] else out["errors"][tk], flush=True)
        time.sleep(0.5)
    path = HERE / "snapshots" / f"{datetime.now():%Y-%m-%d}.json"
    path.parent.mkdir(exist_ok=True)
    path.write_text(json.dumps(out, indent=1), encoding="utf-8")
    print(f"{path.name}: {len(out['tickers'])} saved, {len(out['errors'])} errors")


if __name__ == "__main__":
    main()
