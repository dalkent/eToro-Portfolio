"""US pilot universe and routing. Fixed on 25 Dec 2026, BEFORE the first run.

Routing follows the UK rules: sector default first, explicit override only where
the business does not match its sector label. Do not edit an entry because of
the signal it produces; log the reason and date for any change.
"""

# (UK ticker, US ticker), chosen by Neil 25 Dec 2026
PAIRS = [
    ("BP.L", "CVX"), ("SHEL.L", "XOM"), ("BARC.L", "JPM"), ("NWG.L", "BAC"),
    ("BATS.L", "PM"), ("GSK.L", "MRK"), ("AZN.L", "JNJ"), ("ULVR.L", "PG"),
    ("TSCO.L", "WMT"), ("CCH.L", "KO"), ("BA.L", "LMT"), ("VOD.L", "VZ"),
]
HOLDINGS = ["VZ", "CCI", "CVS", "PEP", "PLTR", "SHOP", "ONON", "TEM", "META", "KTOS",
            "BMNR", "U", "TSLA", "RBLX", "CRSP", "AMD", "HOOD", "RKLB", "ACHR"]
BIG_NAMES = ["AAPL", "MSFT", "GOOGL", "AMZN", "NVDA", "BRK-B", "V", "MCD"]

US_TICKERS = list(dict.fromkeys([u for _, u in PAIRS] + HOLDINGS + BIG_NAMES))
UK_TICKERS = [k for k, _ in PAIRS]
FX = ["GBPUSD=X", "EURGBP=X", "CHFUSD=X", "EURUSD=X", "CADUSD=X"]

# Yahoo files these under Communication Services, whose UK default is Yield
# anchor (50% dividend model). They return cash through buybacks or not at all,
# so they take Mature compounder, as AUTO.L and PSON.L did on 16 Nov 2026.
ARCHETYPE_OVERRIDE = {
    "META": "Mature compounder",
    "GOOGL": "Mature compounder",
    "RBLX": "Mature compounder",
}

# Yahoo files Visa under Financial Services, but it lends nothing: a payment
# network valued like any other asset-light company.
NONFINANCIAL = {"V": "Mature compounder"}

# No method in the model fits these. Always Not rated.
NO_METHOD = {"BMNR": "crypto holding company, value rests on coin holdings"}
