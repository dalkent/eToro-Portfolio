# US valuation pilot (offline)

Separate from the live pipeline. Nothing here writes to the workbook, Drive or the website, and `scripts/` is unchanged on this branch.

1. `python us/fetch_raw.py` on the Mac saves raw Yahoo data to `us/snapshots/`.
2. `python us/us_model.py us/snapshots/YYYY-MM-DD.json` values the 38 US stocks and replays the live engine on the 12 UK pair companies, writing `us/results/`.
3. `python us/test_us_model.py` runs the checks.

Universe, routing and the entry test were fixed on 25 December 2026, before the first run. Log any later change with its reason.

## Findings from the first run (25 December 2026)

- Yahoo gives EPS in dollars for foreign companies listed in the US, so only the cash flow statement is converted (On, Swiss francs). The plan first assumed EPS needed converting too.
- `sharesOutstanding` covers one share class only. For dual-class companies the pilot uses `impliedSharesOutstanding`. The live engine doesn't, so its cash flow per share is too high for Shopify, Roblox and similar.
- Yahoo's "Operating Cash Flow" row can be stale (Kratos stops at 2021). The pilot uses the newest row. The live engine doesn't.
- Coca-Cola's 2025 cash flow includes a one-off 6.1bn dollar payment for fairlife. Adding it back doesn't change its signal.
- Deducting share based pay changes one signal (PepsiCo, Fair Value to Sell). It is reported, not applied.
