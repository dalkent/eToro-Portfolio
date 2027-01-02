#!/usr/bin/env python3
"""Side test: count net buybacks alongside dividends in the dividend model.

The cash flow and earnings models already capture buybacks (cash flow is counted
before it is paid out, and earnings per share uses the reduced share count).
Only the dividend model misses them. Here its input becomes total payout:
    dividend + net buybacks (repurchases less issues, three-year average)
"net of pay" also takes off share based pay, since buybacks that only offset
staff shares return nothing. Payout is capped at average free cash flow
(non-financials) or net income (financials), so borrowed payouts don't count.
Applied to both markets the same way. Reported only: nothing is adopted here.

Usage: python us/buyback_test.py us/snapshots/2026-12-25.json
"""
import copy, json, sys
from pathlib import Path

import us_model as M


def avg(rows, name, n=3):
    row = rows.get(name) or {}
    v = [x for _, x in sorted(row.items(), reverse=True)[:n] if x is not None and x == x]
    return sum(v) / len(v) if v else 0.0


def payout(tk, d, net_of_pay):
    """(net buyback, cash dividends) in reporting currency, after the cap."""
    cf = d["cashflow"]
    div = -avg(cf, "Cash Dividends Paid") or -avg(cf, "Common Stock Dividend Paid")
    net = -avg(cf, "Net Common Stock Issuance")
    if net_of_pay:
        net -= avg(cf, "Stock Based Compensation")
    fin = d["info"].get("sector") == "Financial Services" and tk not in M.NONFINANCIAL
    cap = avg(d["income_stmt"], "Net Income") if fin else avg(cf, "Free Cash Flow")
    return max(0.0, min(net, cap - div)), div


def adjusted(tickers, fx, net_of_pay):
    out = copy.deepcopy(tickers)
    for tk, d in out.items():
        i = d["info"]
        bb, div = payout(tk, d, net_of_pay)
        # Companies that pay no dividend have no dividend model to correct.
        price = i.get("currentPrice") or i["regularMarketPrice"]
        uk = tk.endswith(".L")
        px = price / 100 if i.get("currency") == "GBp" else price
        now = i.get("dividendRate") or (i.get("dividendYield") or 0) / 100 * px
        if bb <= 0 or not now:
            continue
        sh = max(i.get("sharesOutstanding") or 0, i.get("impliedSharesOutstanding") or 0)
        cur = (i.get("financialCurrency") or "USD").upper()
        usd = M.to_usd_rate(cur, fx) if cur != "GBP" else fx["GBPUSD=X"]
        per_share = bb * usd / sh / (fx["GBPUSD=X"] if uk else 1)
        # Current dividend plus buyback per share, never a multiple of past
        # dividends: Nvidia and Vodafone have both reset theirs.
        for f in ("dividendRate", "dividendYield", "trailingAnnualDividendRate"):
            if i.get(f):
                i[f] *= 1 + per_share / now
        d["_note"] = (round(now, 2), round(per_share, 2))
    return out


def ratios(tickers, fx):
    M.SnapTicker.data = tickers
    r = {t: (M.value(t, fx)["vr"], M.value(t, fx)["signal"]) for t in M.US_TICKERS}
    for t, v in M.engine_replay(M.UK_TICKERS, fx).items():
        r[t] = (round(v["Value_Ratio"], 2), v["Signal"])
    return r


if __name__ == "__main__":
    snap = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    fx, base = snap["fx"], snap["tickers"]
    a = ratios(base, fx)
    adj = [adjusted(base, fx, f) for f in (False, True)]
    b, c = (ratios(x, fx) for x in adj)
    print(f"{'':7}{'now':>6}{'+bb':>6}{'net pay':>8}  signals")
    for t in a:
        if a[t][1] == "Not rated":
            continue
        ch = "" if a[t][1] == b[t][1] == c[t][1] else "  <-- changes"
        print(f"{t:7}{a[t][0]:6.2f}{b[t][0]:6.2f}{c[t][0]:8.2f}  {a[t][1]} / {b[t][1]} / {c[t][1]}{ch}  {adj[0][t].get("_note", "")}")
    print("pairs, UK cheaper:", [sum(x[u][0] > x[s][0] for u, s in M.PAIRS) for x in (a, b, c)])
