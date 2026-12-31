"""Run: python -m pytest tests/test_dividends.py"""
import sys
from datetime import date
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
import dividends as dv

TODAY = date(2026, 12, 30)


def pay(*rows):
    return [(date.fromisoformat(d), a) for d, a in rows]


@pytest.fixture
def no_checks(monkeypatch):
    monkeypatch.setattr(dv, "_CHECKS", {})


def test_agreeing_sources_use_exact_payments(no_checks):   # JD: headline rounds 1.27p to 1p
    p = pay(("2025-10-30", .0033), ("2026-07-02", .0087), ("2026-10-29", .0040))
    assert dv.resolve("JD.L", .01, p, TODAY) == (pytest.approx(.0127), "payments", None)


@pytest.mark.parametrize("rows,headline,want", [
    ((("2026-02-02", 2.447917), ("2026-04-09", 1.278), ("2026-08-06", .886)), 2.16, 2.164),   # RKT
    ((("2026-01-16", 3.60), ("2026-07-02", 1.81), ("2026-12-03", .98)), 2.79, 2.79),          # NXT
    ((("2025-11-13", .57), ("2026-03-19", .37), ("2026-05-14", .11207), ("2026-08-13", .05581)), .17, .16788),  # LRE
])
def test_special_left_out(no_checks, rows, headline, want):
    got, source, note = dv.resolve("X.L", headline, pay(*rows), TODAY)
    assert got == pytest.approx(want) and "special" in source and note is None


def test_disagreement_takes_lower_and_flags(no_checks):     # LAND without its hand check
    p = pay(("2025-11-27", .19), ("2026-06-18", .222), ("2026-11-26", .194))
    got, _, note = dv.resolve("LAND.L", .61, p, TODAY)
    assert got == pytest.approx(.416) and note


def test_hand_check_wins_even_without_history():
    assert dv.resolve("HSBA.L", .31, None, TODAY)[0] == .5586
    assert dv.resolve("GAW.L", 4.05, pay(("2026-12-17", 1.05)), TODAY)[0] == 5.65


def test_hand_check_expires_on_new_payment_or_age():
    new = pay(("2026-11-05", .076926), ("2027-03-11", .35))
    assert dv.resolve("HSBA.L", .31, new, date(2027, 3, 12))[2]
    assert dv.resolve("HSBA.L", .31, None, date(2027, 8, 1))[2]


def test_history_failure_falls_back_to_headline(no_checks):
    assert dv.resolve("X.L", .2, None, TODAY)[0] == .2


def test_no_dividend(no_checks):
    assert dv.resolve("BRBY.L", 0, [], TODAY) == (0, "none", None)
    assert dv.resolve("BRBY.L", 0, pay(("2024-06-27", .427)), TODAY)[0] == 0


def test_shipped_checks_are_well_formed():
    dv._CHECKS = None
    assert len(dv._checks()) == 10
    for c in dv._checks().values():
        date.fromisoformat(c["last_ex_date"]); date.fromisoformat(c["checked"])
        assert 0 < c["dividend"] < 20 and c["source"].startswith("https://")
