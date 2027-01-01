"""brand_2027.py: Brand Identity v2 colours, fonts and logo shared by the chart scripts.

Keep this file in scripts/ next to the generators, with the scripts/fonts/ and scripts/brand/ folders.
Change a brand colour here and every weekly image follows.
"""
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
from matplotlib import font_manager, rcParams

IVORY, GRAPHITE, COPPER, WHITE = "#f5f1e7", "#1a1d23", "#b85d19", "#ffffff"
INK, MUTED, STONE, RULE = GRAPHITE, "#5a6270", "#e7e6d6", "#d6d0bf"

# (background, text) for signal bars and filled labels
SIGNALS = {
    "Strong Buy":  ("#0f766e", "#ffffff"),
    "Buy":         ("#86c5bd", "#1a1d23"),
    "Fair Value":  ("#f3d27a", "#1a1d23"),
    "Sell":        ("#f0a8a3", "#1a1d23"),
    "Strong Sell": ("#b91c1c", "#ffffff"),
}
# Pale row tints for tables
TINTS = {"Strong Buy": "#cfe8e4", "Buy": "#e6f4f2", "Fair Value": "#fef3c7", "Sell": "#fee2e2", "Strong Sell": "#f9c9c5"}
LOGO = Path(__file__).resolve().parent / "brand" / "logo.png"
RISK_SHORT = "Capital is at risk. Not investment advice."

for _f in sorted((Path(__file__).resolve().parent / "fonts").glob("*.ttf")):
    font_manager.fontManager.addfont(str(_f))
_have = {f.name for f in font_manager.fontManager.ttflist}
HEADING = [f for f in ("DV Serif", "Georgia", "DejaVu Serif") if f in _have]
TEXT = [f for f in ("Inter", "Segoe UI", "Arial", "DejaVu Sans") if f in _have]
rcParams["font.family"] = TEXT


def draw_mark(ax, x, y, size):
    """Place the logo file in data units, bottom left at (x, y). The logo is never redrawn."""
    import matplotlib.pyplot as plt
    xl, yl = ax.get_xlim(), ax.get_ylim()
    ax.imshow(plt.imread(str(LOGO)), extent=(x, x + size, y, y + size), aspect="auto", interpolation="antialiased", zorder=3)
    ax.set_xlim(xl)
    ax.set_ylim(yl)
