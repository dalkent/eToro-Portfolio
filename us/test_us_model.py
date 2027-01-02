"""Checks on the first snapshot. Run: python us/test_us_model.py"""
import json
import us_model as M

snap = M.HERE / "snapshots" / "2026-12-25.json"
out = M.run(snap)
raw, us = json.loads(snap.read_text()), out["us"]

# 1. The untouched engine replayed on the snapshot gives the signals the live
#    run published on 25 Dec 2026, so the replay is faithful.
LIVE = {"BP.L": "Strong Buy", "SHEL.L": "Buy", "BARC.L": "Strong Buy", "NWG.L": "Strong Buy",
        "BATS.L": "Strong Buy", "GSK.L": "Fair Value", "AZN.L": "Strong Sell", "ULVR.L": "Sell",
        "TSCO.L": "Sell", "CCH.L": "Strong Sell", "BA.L": "Strong Sell", "VOD.L": "Strong Sell"}
assert {k: v["Signal"] for k, v in out["engine_uk"].items()} == LIVE

# 2. check_eps_currency: for a foreign reporter listed in the US, Yahoo's EPS
#    matches net income per share in dollars better than in the home currency.
for t, d in raw["tickers"].items():
    i = d["info"]
    cur = i.get("financialCurrency")
    if t.endswith(".L") or cur == "USD":
        continue
    home = i["netIncomeToCommon"] / (i["totalRevenue"] / i["revenuePerShare"])
    usd = home * raw["fx"][f"{cur}USD=X"]
    assert abs(i["trailingEps"] - usd) < abs(i["trailingEps"] - home), t

# 3. Entry test and consensus rules
assert us["KTOS"]["signal"] == "Not rated" and "negative cash flow" in us["KTOS"]["why"]
for r in us.values():
    assert "Consensus" not in str(r["method"])
    assert (r["signal"] == "Not rated") == bool(r["why"])
print("all checks passed")
