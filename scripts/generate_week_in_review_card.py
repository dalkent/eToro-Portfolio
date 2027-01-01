"""generate_week_in_review_card.py: the "Week in review" card in Brand Identity v2.

Same content as before: date, subtitle, five key figures, signal scale, holdings table.
Change the block marked "Content for this week". Read the figures from
combined_portfolio.json and etoro_master.json, never from memory.

Output: Drafts / Article Images / YYYY-MM-DD / week-in-review-card.png
"""
from __future__ import annotations

import os
import sys
from datetime import date
from pathlib import Path

# ── Paths ─────────────────────────────────────────────────────────────────────
# Resolve VAULT via paths.py so this works on Windows and macOS. VAULT_ROOT env
# var still wins if set explicitly.
sys.path.insert(0, str(Path(__file__).resolve().parent))
from paths import VAULT_DIR  # noqa: E402
import brand_2027 as b  # noqa: E402
from generate_post_images import Canvas  # noqa: E402

VAULT = Path(os.environ.get("VAULT_ROOT", str(VAULT_DIR)))
OUT_DIR = VAULT / "Projects" / "eToro & Investing" / "Drafts" / "Article Images" / "2026-05-08"
OUT_DIR.mkdir(parents=True, exist_ok=True)
OUT_PATH = OUT_DIR / "week-in-review-card.png"

BUY, SELL = b.SIGNALS["Strong Buy"][0], b.SIGNALS["Strong Sell"][0]

# ── Content for this week (8 May 2026) ───────────────────────────────────────
DATE_LABEL = "Friday 8 May 2026"
SUBTITLE = "FTSE 100 -1.5% on the week. Defensives doing the work. One Sell signal worth flagging."
TABLE_TITLE = "Six holdings: what the model says now"

# KPI cards - value, label, colour
KPI_CARDS = [
    ("10,213",  "FTSE 100 close",   b.INK),
    ("-1.5%",   "Week move",        SELL),
    ("3",       "Strong Buys held", BUY),
    ("2",       "Sells held",       SELL),
    ("0",       "Trades this week", b.INK),
]

# Snapshot table rows (Ticker, Company, Signal, ROI %)
TABLE_ROWS = [
    ("$BATS.L",  "British American Tobacco",  "Strong Buy",  "+50%"),
    ("$BP.L",    "BP",                         "Strong Buy",  "+38%"),
    ("$IMB.L",   "Imperial Brands",            "Buy",         "+32%"),
    ("$NWG.L",   "NatWest Group",              "Fair Value",  "+3%"),
    ("$VOD.L",   "Vodafone",                   "Sell",        "+53%"),
    ("$TATE.L",  "Tate & Lyle",                "Sell",        "-47%"),
]


def main():
    c, m = Canvas(1600, 1000), 64
    full = c.w - 2 * m
    c.mark(c.w - m - 84, 52, 84)
    c.text(m, 112, "Week in review", 72, heading=True)
    c.text(m, 158, DATE_LABEL, 27, b.MUTED)
    c.text(m, 212, SUBTITLE, 28, max_w=full)

    gap = 18
    cw = (full - gap * (len(KPI_CARDS) - 1)) / len(KPI_CARDS)
    for i, (value, label, colour) in enumerate(KPI_CARDS):
        x = m + i * (cw + gap)
        c.rect(x, 246, cw, 130, b.WHITE, radius=6)
        c.text(x + 22, 314, value, 56, colour, heading=True)
        c.text(x + 22, 354, label, 24, b.MUTED, max_w=cw - 36)

    sw = (full - 4 * (len(b.SIGNALS) - 1)) / len(b.SIGNALS)
    for i, (name, (bg, fg)) in enumerate(b.SIGNALS.items()):
        x = m + i * (sw + 4)
        c.rect(x, 400, sw, 46, bg)
        c.text(x + sw / 2, 431, name, 24, fg, bold=True, ha="center")

    c.text(m, 502, TABLE_TITLE, 34, heading=True)
    cols = [m + 20, m + 270, m + 930, c.w - m - 20]
    top, row_h = 524, 54
    c.rect(m, top, full, 46, b.STONE)
    for x, h, ha in zip(cols, ("Ticker", "Company", "Signal", "ROI"), ("left", "left", "left", "right")):
        c.text(x, top + 32, h, 24, bold=True, ha=ha)
    for i, (ticker, company, signal, roi) in enumerate(TABLE_ROWS):
        y = top + 46 + i * row_h
        c.rect(m, y, full, row_h - 1, b.WHITE)
        c.text(cols[0], y + 36, ticker, 27, bold=True)
        c.text(cols[1], y + 36, company, 27)
        c.chip(cols[2], y + 6, signal, 22)
        c.text(cols[3], y + 36, roi, 28, SELL if roi.startswith("-") else BUY, bold=True, ha="right")

    c.rect(m, 922, full, 3, b.COPPER)
    c.text(m, 962, "Neil Daley, PhD. " + b.RISK_SHORT, 24)
    c.text(c.w - m, 962, "daleyvaluations.substack.com", 24, ha="right")
    c.save(OUT_PATH)


if __name__ == "__main__":
    main()
