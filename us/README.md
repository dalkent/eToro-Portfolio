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

## Buybacks (26 December 2026)

`python us/buyback_test.py us/snapshots/2026-12-25.json` adds net buybacks to the dividend model in both markets. The cash flow and earnings models already include them.

- 4 of 30 rated US signals change (JPMorgan, Bank of America, Procter & Gamble, McDonald's) and 3 of 12 UK (Unilever, Tesco, Vodafone). The UK stays cheaper in 9 of 12 pairs.
- UK value ratios rise at least as much as US ones, so buybacks don't explain the gap.
- Vodafone goes from Strong Sell to Strong Buy, because half its target rests on the dividend model and its recent buybacks look temporary. A three year average can't tell a lasting buyback from a one-off.
- Decided by Neil, 26 December: signals stay as they are, and `vr_buybacks` is reported as a second ratio for display on the US pages.

## Filings check (26 December 2026)

Ten stocks: Apple, JPMorgan, Bank of America, Chevron, ExxonMobil, Philip Morris, Walmart, Procter & Gamble, Johnson & Johnson, Verizon. Compared with SEC data and company releases: three years of cash flow, trailing EPS, current dividend and share count (book value for the banks). They match to within about 2%, apart from:

- Johnson & Johnson capital spending: Yahoo includes purchased intangibles. On the filing's own line the ratio is 0.65, not 0.63.
- Verizon 2025 capital spending: 17.5bn in Yahoo, 17.0bn in the company's release. 2023 and 2024 not checked.
- Walmart trailing EPS is a quarter behind (2.76 against 2.62). It only feeds the entry test and the earnings guard.
- ExxonMobil's share count was only checked against March.
- Bank of America's book value was not checked.

None changes a signal. Forward EPS, which drives the earnings model, is an analyst forecast, so filings can't confirm it.
