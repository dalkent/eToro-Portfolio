"""Quarterly rate review: what would a new risk-free rate do to every signal?

Values each ticker twice on the same fetched data, at the old and the new rates,
and writes a before/after CSV. Read only: never saves the workbook, never posts.

  python scripts/rate_review.py --old 0.054 0.049 --new 0.052 0.052 --out review.csv
  (each pair is UK then US; --only TICKER ... for a quick check)
"""
import argparse, csv, functools, sys, time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import openpyxl
import valuation as v

FIELDS = ["Ticker", "Company", "Market", "Held", "Price", "Target before", "Target after",
          "Change %", "Ratio before", "Ratio after", "Signal before", "Signal after",
          "Forward signal before", "Forward signal after", "Method"]


def value_at(row, rates, fx):
    v.RF_UK, v.RF_US = rates
    return v.value_ticker(dict(row), *fx)


def compare(row, old, new, fx):
    b, a = value_at(row, old, fx), value_at(row, new, fx)
    if not b or not a:
        return None
    tb, ta = b["Target Price"], a["Target Price"]
    return dict(zip(FIELDS, [
        b["Ticker"], b["Name"], "UK" if b["is_ftse"] else "US/intl",
        row["in_portfolio"], b["Current Price"], tb, ta,
        round((ta / tb - 1) * 100, 2) if tb and ta else None,
        b["Value_Ratio"], a["Value_Ratio"], b["Signal"], a["Signal"],
        b["Forward_Signal"], a["Forward_Signal"], a["FCF_Flag"]]))


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--old", nargs=2, type=float, required=True, metavar=("UK", "US"))
    p.add_argument("--new", nargs=2, type=float, required=True, metavar=("UK", "US"))
    p.add_argument("--only", nargs="*")
    p.add_argument("--out", required=True)
    args = p.parse_args()

    v.log = lambda *a: None
    v.yf.Ticker = functools.lru_cache(maxsize=None)(v.yf.Ticker)   # same data for both passes
    wb = openpyxl.load_workbook(str(v.MASTER))                     # never saved
    fx = (v.refresh_gbp_usd(wb), v.fetch_eur_gbp())
    rows, failed = [], []
    for row in v.load_tickers(wb):
        if args.only and row["yf_ticker"] not in args.only:
            continue
        try:
            r = compare(row, args.old, args.new, fx)
        except Exception as e:                                     # report it, keep going
            r = None
            print(f"ERROR {row['yf_ticker']}: {e}")
        rows.append(r) if r else failed.append(row["yf_ticker"])
        time.sleep(0.4)
    with open(args.out, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, FIELDS); w.writeheader(); w.writerows(rows)
    moved = [r for r in rows if r["Signal before"] != r["Signal after"]]
    print(f"{len(rows)} valued, {len(failed)} not valued {failed}, {len(moved)} signals move, FX {fx}")
    for r in moved:
        print(r["Ticker"], r["Signal before"], "->", r["Signal after"], r["Ratio before"], r["Ratio after"])


if __name__ == "__main__":
    main()
