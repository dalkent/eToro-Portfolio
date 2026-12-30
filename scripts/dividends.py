"""dividends.py - the one place the dividend input to the DDM is chosen (30 Dec 2026).

Why: Yahoo's headline `dividendRate` is rounded to whole pence and is sometimes
plain wrong (LAND.L 61p against 41.6p paid, HSBA.L 31p against 55.9p, PFD.L 1p
against 4.48p). Its payment history is better but includes special dividends
and can miss payments (GAW.L shows 3 of 6). Neither is safe alone, so:

  1. A payment set checked by hand against the company (dividend_checks.json)
     wins until a newer ex-dividend date appears or the check is MAX_CHECK_DAYS old.
  2. Headline and the last 12 months of payments agree -> payments (exact pence).
  3. They agree once ONE payment is left out -> that payment is a special; leave
     it out. Specials never enter a perpetual DDM.
  4. They still disagree -> the lower of the two (the 14 Oct 2026 rule) plus a
     note, so the stock gets checked by hand.

All amounts are per share in one currency (GBP for .L, USD otherwise).
"""
import json
from datetime import date
from pathlib import Path

CHECKS_FILE = Path(__file__).resolve().parent / "dividend_checks.json"
AGREE_PCT = 0.10        # headline and payments agree within 10% ...
AGREE_ABS = 0.006       # ... or 0.6p (headline is rounded to a whole penny)
MAX_CHECK_DAYS = 200    # a hand check outlives one half-year, not two
_CHECKS = None


def _checks():
    global _CHECKS
    if _CHECKS is None:
        try:
            raw = json.loads(CHECKS_FILE.read_text(encoding="utf-8"))
            _CHECKS = {c["ticker"].upper(): c for c in raw["checks"]}
        except FileNotFoundError:
            _CHECKS = {}
    return _CHECKS


def last_year(payments, today):
    """Payments in the last dividend year, from [(ex_date, amount), ...].

    Counts back from the latest payment, not from today: ex-dates move by a week
    or two each year, so a plain 365-day window can hold two finals or none.
    Same rule as trailing_dividends() in the site repo's build_site.py."""
    paid = sorted((d, a) for d, a in payments if a and a > 0 and d <= today)
    if not paid or (today - paid[-1][0]).days > 365:
        return []
    latest = paid[-1][0]
    return [(d, a) for d, a in paid if (latest - d).days < 345 and (today - d).days <= 380]


def _agree(a, b):
    return abs(a - b) <= max(AGREE_PCT * max(a, b), AGREE_ABS)


def resolve(ticker, headline, payments, today=None):
    """(dividend, source, note). note is None unless a person should look.

    payments=None means the history could not be read; [] means Yahoo lists none."""
    today = today or date.today()
    headline = headline or 0
    window = last_year(payments or [], today)

    note = None
    check = _checks().get(str(ticker).upper())
    if check:
        last_ex = date.fromisoformat(check["last_ex_date"])
        newer = [d for d, _ in window if d > last_ex]
        if not newer and (today - date.fromisoformat(check["checked"])).days <= MAX_CHECK_DAYS:
            return check["dividend"], "checked by hand", None
        note = "dividend check out of date"

    if payments is None:
        return headline, "headline (no payment history)", note
    total = sum(a for _, a in window)
    if not total or not headline:
        source = "payments" if total else "headline" if headline else "none"
        if headline:
            note = note or "dividend not in payment history"
        return total or headline, source, note
    if _agree(total, headline):
        return total, "payments", note
    if len(window) > 1:
        special = min((a for _, a in window), key=lambda a: abs(total - a - headline))
        if _agree(total - special, headline):
            return total - special, f"payments less special {special:.4f}", note
    low = min(total, headline)
    return low, f"lower of headline {headline:.4f} and payments {total:.4f}", note or "dividend sources disagree"
