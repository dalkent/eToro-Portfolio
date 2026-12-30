"""Run: python -m pytest tests/test_currency.py

Units: Yahoo's EPS and book value are in the quote currency, statements are in
the reporting currency. Share count: a dual-listed UK line uses the group total.
"""
import sys
from pathlib import Path

import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
import valuation as v

FX, EUR = 1.25, 0.80


class FakeTicker:
    def __init__(self, info, ocf=None):
        base = dict(currency="GBp", financialCurrency="USD", currentPrice=1000, regularMarketPrice=1000,
                    beta=1.0, sector="Industrials", industry="", trailingEps=1.0, forwardEps=1.0,
                    bookValue=8.0, returnOnEquity=0.125, sharesOutstanding=100)
        self.info = {**base, **info}
        self.dividends = pd.Series(dtype=float)
        self.balance_sheet = self.income_stmt = pd.DataFrame()
        self.cashflow = (pd.DataFrame() if ocf is None else
                         pd.DataFrame({y: [ocf, 0.0] for y in ("2025", "2024", "2023")},
                                      index=["Operating Cash Flow", "Capital Expenditure"]))


@pytest.fixture
def value(monkeypatch):
    monkeypatch.setattr(v, "log", lambda *a: None)
    monkeypatch.setattr(v._signals, "_OFFERS", {})

    def run(ticker="X.L", ocf=None, **info):
        monkeypatch.setattr(v.yf, "Ticker", lambda t: FakeTicker(info, ocf))
        return v.value_ticker({"yf_ticker": ticker, "etoro_ticker": ticker, "sector": "", "company": ""}, FX, EUR)
    return run


@pytest.mark.parametrize("quote,reports,rate", [
    ("GBp", "GBP", 1), ("GBp", "USD", 1), ("GBp", "EUR", 1),      # already pounds
    ("USD", "USD", 1 / FX), ("EUR", "EUR", EUR),                   # IHG, CPG, MTLN
])
def test_epv_follows_quote_currency(value, quote, reports, rate):
    r = value(currency=quote, financialCurrency=reports)
    assert r["Int Val PE"] == pytest.approx(15 * rate, abs=1e-3)


def test_statement_dcf_is_converted_but_eps_fallback_is_not(value):
    k = v.estimate_wacc(1.0, True, "Industrials")
    assert value(ocf=200.0)["Int_Val_DCF"] == pytest.approx(v.dcf_value(2.0, k) / FX, abs=1e-3)
    assert value()["Int_Val_DCF"] == pytest.approx(v.dcf_value(0.75, k), abs=1e-3)


def test_implied_growth_uses_the_same_units_as_the_dcf(value):
    r = value()
    k = v.estimate_wacc(1.0, True, "Industrials")
    assert v.dcf_value(0.75, k, g1=r["Implied_Growth"]) == pytest.approx(10.0, rel=2e-3)


def test_bank_and_catch_all_inputs_match_a_sterling_reporter(value):
    for t in ("HSBA.L", "X.L"):
        kw = dict(ticker=t, sector="Financial Services", industry="Other")
        usd, gbp = value(**kw), value(financialCurrency="GBP", **kw)
        assert usd["Target Price"] == gbp["Target Price"]
        assert usd["Int_Val_DCF"] and usd["Int Val PE"]


def test_forward_view_is_not_converted(value):
    r = value(trailingEps=0.2, forwardEps=1.0)     # guard drops EPV, forward view keeps it
    assert r["Int Val PE"] is None
    assert r["Forward_Target"] == value(trailingEps=0.2, forwardEps=1.0, financialCurrency="GBP")["Forward_Target"]


def test_dual_listed_uk_line_uses_group_shares(value):
    one = value(ocf=200.0)["Int_Val_DCF"]
    assert value(ocf=200.0, impliedSharesOutstanding=125)["Int_Val_DCF"] == pytest.approx(one / 1.25, abs=1e-3)


def test_us_line_counts_every_share_class(value):
    kw = dict(ticker="X", currency="USD", ocf=200.0)
    one, all_ = value(**kw)["Int_Val_DCF"], value(impliedSharesOutstanding=125, **kw)["Int_Val_DCF"]
    assert all_ == pytest.approx(one / 1.25, abs=1e-3)
