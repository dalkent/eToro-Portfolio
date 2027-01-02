"""Run: python -m pytest tests/test_review_fixes.py

Fixes from the 30 Dec 2026 independent review (after the currency error).
"""
import types

import openpyxl
import pandas as pd
import pytest

from test_currency import EUR, FX, FakeTicker, value  # noqa: F401  (value is a fixture)
import signals
import valuation as v


@pytest.mark.parametrize("vr,sig", [(1.2466, "Strong Buy"), (1.2449, "Buy"), (1.0951, "Buy"),
                                    (0.8949, "Sell"), (0.7451, "Sell"), (0.7449, "Strong Sell")])
def test_signal_uses_the_displayed_ratio(vr, sig):
    assert signals.raw_signal(vr) == signals.raw_signal(float(f"{vr:.2f}")) == sig


@pytest.mark.parametrize("fwd,trail,keep", [(-0.2, 1.0, False), (0.0, 1.0, False), (-0.2, None, False),
                                            (None, 1.0, True), (1.0, 1.0, True), (1.0, -1.0, False)])
def test_forecast_loss_fails_the_safeguard(fwd, trail, keep):
    assert signals.eps_guard(fwd, trail)[0] is keep


def test_forecast_loss_leaves_no_earnings_value(value):
    assert value(forwardEps=-0.2)["Int Val PE"] is None
    assert value(ticker="HSBA.L", forwardEps=-0.2)["Int Val PE"] is None


def test_em_bank_shows_the_rate_it_uses(value):
    hsba, lloy = value(ticker="HSBA.L"), value(ticker="LLOY.L")
    ke = v.RF_UK + v.ERP                                   # beta 1
    assert (hsba["Ke"], lloy["Ke"]) == (f"{ke + 0.01:.2%}", f"{ke:.2%}")
    assert hsba["Int Val PE"] == pytest.approx(1 / (ke + 0.01), abs=1e-3)


def _with_rate(monkeypatch, info, rate, ocf=200.0):
    def ticker(t):
        if t.endswith("=X"):
            assert t == "CHFUSD=X"
            return types.SimpleNamespace(fast_info=types.SimpleNamespace(last_price=rate))
        return FakeTicker(info, ocf)
    monkeypatch.setattr(v.yf, "Ticker", ticker)
    monkeypatch.setattr(v, "log", lambda *a: None)
    return v.value_ticker({"yf_ticker": "X", "etoro_ticker": "X", "sector": "", "company": ""}, FX, EUR)


def test_foreign_cash_flow_on_a_us_line_is_converted(monkeypatch):
    usd = _with_rate(monkeypatch, dict(currency="USD"), None)
    chf = _with_rate(monkeypatch, dict(currency="USD", financialCurrency="CHF"), 1.2)
    assert chf["Int_Val_DCF"] == pytest.approx(usd["Int_Val_DCF"] * 1.2, abs=1e-3)
    assert chf["Int Val PE"] == usd["Int Val PE"]          # EPS is already in dollars


def test_no_rate_means_no_dcf(monkeypatch):
    r = _with_rate(monkeypatch, dict(currency="USD", financialCurrency="CHF"), None)
    assert r["Int_Val_DCF"] is None and r["Implied_Growth"] is None
    assert r["FCF_Flag"] == "skip(epv:100%)"


def test_equal_weight_target_on_one_model_is_flagged(value):
    one = value(ticker="X", currency="USD", trailingEps=-1.0, ocf=200.0)
    two = value(ticker="X", currency="USD", ocf=200.0)
    assert one["FCF_Flag"] == "primary(dcf:100%)" and signals.is_single_source(one["FCF_Flag"])
    assert two["FCF_Flag"] == "primary" and not signals.is_single_source(two["FCF_Flag"])


def test_interest_received_counts_without_a_financing_interest_row():
    t = FakeTicker({})
    t.cashflow = pd.DataFrame({y: [200.0, -50.0, 10.0] for y in ("2025", "2024", "2023")},
                              index=["Operating Cash Flow", "Capital Expenditure", "Interest Received Cfi"])
    assert v.get_fcf_per_share(t, "Industrials", 100, 1.0)[0] == pytest.approx(1.6)


def test_sheet_clears_old_values_and_finds_rows_by_yahoo_ticker(value, monkeypatch):
    logged = []
    good, bad = value(ticker="HSBA.L"), value(ticker="SN.L", beta=None, trailingEps=None, forwardEps=None)
    assert bad["Target Price"] is None
    bad["etoro_ticker"] = "F"
    lost = {**good, "Ticker": "ZZZ", "etoro_ticker": "ZZZ"}
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Assumptions"
    ws["A7"], ws["A8"] = "HSBA.L", "SN.L"
    ws["D8"], ws["L8"] = 1.147, 2.0446
    monkeypatch.setattr(v, "log", logged.append)
    v.update_assumptions(wb, [good, bad, lost])
    assert ws["E7"].value == pytest.approx(v.RF_UK + v.ERP + 0.01)
    assert ws["D8"].value is None and ws["L8"].value is None and ws["N8"].value
    assert any("ZZZ" in m and "WARNING" in m for m in logged)


def test_rate_review_values_both_rates_on_one_fetch(value, monkeypatch):
    import rate_review as rr
    value(ticker="LLOY.L")                                 # installs the fake data
    row = {"yf_ticker": "LLOY.L", "etoro_ticker": "LLOY.L", "sector": "", "company": "", "in_portfolio": ""}
    monkeypatch.setattr(v, "RF_UK", v.RF_UK); monkeypatch.setattr(v, "RF_US", v.RF_US)
    r = rr.compare(row, (0.054, 0.049), (0.052, 0.052), (FX, EUR))
    assert r["Target after"] > r["Target before"]
