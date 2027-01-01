"""generate_post_images.py: make a post or article image in the 2027 brand.

You type the figures in, nothing is looked up, so copy them from the website.

  python scripts/generate_post_images.py ranking --size x --date 2026-12-30 ^
      --title "The five cheapest FTSE stocks on my models" ^
      --rows "Harbour Energy*=1.95, Endeavour Mining*=1.91, Inchcape=1.75, BP=1.50, JD Sports=1.45"
  python scripts/generate_post_images.py stock --size square --company BP --signal "Strong Buy" ^
      --ratio 1.50 --price 575.7p --target 865.3p --date 2026-12-30
  python scripts/generate_post_images.py models --size article --company BP --price 575.7 ^
      --bars "Cash flow=747.7, Earnings=1100.4, Blended target=865.3" --date 2026-12-30
  python scripts/generate_post_images.py cover --title "Inchcape at 681p: Australia is the whole debate" --signal "Strong Buy"

Sizes: x (1600 x 900), square (1080 x 1080, for eToro), article (1456 x 816, for Substack).
A star after a company name adds the note "valued on one model only".
Add --out FILE.png to choose the file name. "brand" makes the banner and Substack files.
"""
from __future__ import annotations

import argparse
import sys
import textwrap
from datetime import date
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import brand_2027 as b  # noqa: E402
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.patches import FancyBboxPatch, Rectangle  # noqa: E402

SIZES = {"x": (1600, 900), "square": (1080, 1080), "article": (1456, 816)}
PHOTO = HERE / "brand" / "neil-daley.jpg"


class Canvas:
    """A drawing area measured in pixels, with (0, 0) at the top left."""

    def __init__(self, w, h, bg=b.IVORY):
        self.w, self.h, self.bg = w, h, bg
        self.fig = plt.figure(figsize=(w / 100, h / 100), dpi=100, facecolor=bg)
        self.ax = self.fig.add_axes([0, 0, 1, 1])
        self.ax.set_xlim(0, w)
        self.ax.set_ylim(0, h)
        self.ax.axis("off")
        self.r = self.fig.canvas.get_renderer()

    def width(self, s, px, heading=False, bold=False):
        t = self.text(0, 0, s, px, heading=heading, bold=bold)
        w = t.get_window_extent(self.r).width
        t.remove()
        return w

    def text(self, x, y, s, px, colour=b.INK, heading=False, bold=False, max_w=None, ha="left", va="baseline"):
        t = self.ax.text(x, self.h - y, s, fontsize=px * 0.72, color=colour, ha=ha, va=va,
                         family=b.HEADING if heading else b.TEXT, weight="bold" if heading or bold else "normal")
        while max_w and px > 12 and t.get_window_extent(self.r).width > max_w:
            px -= 1
            t.set_fontsize(px * 0.72)
        return t

    def wrapped(self, x, y, s, px, max_w, max_lines, colour=b.INK, lead=1.1, min_px=30):
        """Heading over several lines. Shrinks until it fits. Returns the y of the last line."""
        while True:
            lines, cur = [], ""
            for word in s.split():
                trial = f"{cur} {word}".strip()
                if cur and self.width(trial, px, heading=True) > max_w:
                    lines.append(cur)
                    cur = word
                else:
                    cur = trial
            lines.append(cur)
            if len(lines) <= max_lines or px <= min_px:
                break
            px -= 2
        for i, line in enumerate(lines):
            self.text(x, y + px * 0.75 + i * px * lead, line, px, colour, heading=True)
        return y + px * 0.75 + (len(lines) - 1) * px * lead

    def rect(self, x, y, w, h, colour, radius=0, alpha=1):
        if radius:
            p = FancyBboxPatch((x + radius, self.h - y - h + radius), w - 2 * radius, h - 2 * radius,
                               boxstyle=f"round,pad={radius},rounding_size={radius}", fc=colour, ec="none", alpha=alpha)
        else:
            p = Rectangle((x, self.h - y - h), w, h, fc=colour, ec="none", alpha=alpha)
        self.ax.add_patch(p)

    def mark(self, x, y, size):
        b.draw_mark(self.ax, x, self.h - y - size, size)

    def photo(self, x, y, w, h):
        img = plt.imread(str(PHOTO))
        ih, iw = img.shape[:2]
        cw = min(iw, ih * w / h)
        ch = cw * h / w
        x0, y0 = (iw - cw) / 2, (ih - ch) * 0.2
        a = self.fig.add_axes([x / self.w, 1 - (y + h) / self.h, w / self.w, h / self.h])
        a.imshow(img[int(y0):int(y0 + ch), int(x0):int(x0 + cw)], aspect="auto", interpolation="lanczos")
        a.axis("off")

    def chip(self, x, y, signal, px):
        bg, fg = b.SIGNALS[signal]
        w = self.width(signal, px, bold=True) + px * 1.2
        self.rect(x, y, w, px * 1.9, bg, radius=5)
        self.text(x + px * 0.6, y + px * 1.3, signal, px, fg, bold=True)
        return w

    def sign(self, m, when, note=""):
        """Photo, name and date at bottom left, risk wording at bottom right."""
        s, y = 92, self.h - m - 92
        self.rect(m, y - 28, self.w - 2 * m, 3, b.COPPER)
        self.photo(m, y, s, s)
        self.text(m + s + 22, y + 38, "Neil Daley, PhD", 30, bold=True)
        self.text(m + s + 22, y + 74, "Daley Valuations", 25)
        right = self.w - m
        self.text(right, y + 38, when, 25, ha="right")
        self.text(right, y + 74, b.RISK_SHORT, 25 if self.w > 1200 else 22, ha="right")
        if note:
            self.text(m, y - 44, note, 23)

    def save(self, path):
        self.fig.savefig(path, dpi=100, facecolor=self.bg)
        plt.close(self.fig)
        print(f"Saved {path}")


def nice_date(iso):
    d = date.fromisoformat(iso) if iso else date.today()
    return f"{d.day} {d:%B %Y}"


def pairs(s):
    return [(k.strip(), float(v)) for k, v in (p.rsplit("=", 1) for p in s.split(",") if p.strip())]


def ranking(a):
    w, h = SIZES[a.size]
    c, m = Canvas(w, h), 64
    c.mark(w - m - 84, m, 84)
    y = c.wrapped(m, m, a.title, 62, w - 2 * m - 130, 2)
    c.text(m, y + 48, a.subtitle, 28, max_w=w - 2 * m - 110)
    rows = pairs(a.rows)
    star = any(n.endswith("*") for n, _ in rows)
    top, bottom = y + 88, h - m - 92 - 28 - (60 if star else 24)
    step = (bottom - top) / len(rows)
    name_w = max(c.width(n, 36, bold=True) for n, _ in rows) + 36
    full = w - 2 * m - name_w - 130
    scale = max(v for _, v in rows)
    for i, (n, v) in enumerate(rows):
        yy = top + i * step
        c.text(m, yy + step / 2 + 12, n, 36, bold=True)
        c.rect(m + name_w, yy + step * 0.12, full * v / scale, step * 0.76, b.COPPER)
        c.text(w - m, yy + step / 2 + 17, f"{v:.2f}", 50, heading=True, ha="right")
    c.sign(m, nice_date(a.date), "* valued on one model only" if star else "")
    return c


def stock(a):
    w, h = SIZES[a.size]
    c, m = Canvas(w, h), 64
    c.mark(w - m - 84, m, 84)
    y = c.wrapped(m, m, a.company, 96, w - 2 * m - 130, 2)
    c.chip(m, y + 40, a.signal, 38)
    items = [(a.price, "Price"), (a.target, "My blended target"), (f"{a.ratio:.2f}", "Value ratio")]
    base = h - m - 92 - 28
    if w > h:
        cw = (w - 2 * m) / 3
        yy = (y + 112 + base) / 2 + 30
        for i, (v, lab) in enumerate(items):
            c.text(m + i * cw, yy, v, 104, b.COPPER if i == 2 else b.INK, heading=True, max_w=cw - 30)
            c.text(m + i * cw, yy + 52, lab, 32)
    else:
        top = y + 150
        step = (base - 20 - top) / 3
        for i, (v, lab) in enumerate(items):
            yy = top + i * step
            c.rect(m, yy, w - 2 * m, 2, b.RULE)
            c.text(m, yy + step / 2 + 12, lab, 36)
            c.text(w - m, yy + step / 2 + 30, v, 90, b.COPPER if i == 2 else b.INK, heading=True, ha="right")
    c.sign(m, nice_date(a.date))
    return c


def models(a):
    """What each model says, for the body of an article."""
    w, h = SIZES[a.size]
    c, m = Canvas(w, h), 64
    y = c.wrapped(m, m, a.title or f"What each model says {a.company} is worth", 54, w - 2 * m - 120, 2, b.INK)
    c.mark(w - m - 72, m, 72)
    c.text(m, y + 44, f"Pence a share, {nice_date(a.date)}", 27, b.MUTED)
    rows = pairs(a.bars)
    top, bottom = y + 130, h - m - 40
    step = (bottom - top) / len(rows)
    name_w = max(c.width(n, 32, bold=True) for n, _ in rows) + 32
    full = w - 2 * m - name_w - 190
    scale = max([v for _, v in rows] + [a.price])
    for i, (n, v) in enumerate(rows):
        yy = top + i * step
        last = i == len(rows) - 1
        c.text(m, yy + step / 2 + 11, n, 32, b.INK, bold=last)
        c.rect(m + name_w, yy + step * 0.14, full * v / scale, step * 0.72, b.COPPER if last else "#d9b08f")
        c.text(m + name_w + full * v / scale + 18, yy + step / 2 + 15, f"{v:,.1f}p", 42, b.INK, heading=True)
    px = m + name_w + full * a.price / scale
    c.ax.plot([px, px], [h - top + 6, h - bottom], color=b.INK, lw=2.5, ls=(0, (4, 3)))
    c.text(px, top - 16, f"Price {a.price:,.1f}p", 27, b.INK, bold=True, ha="center")
    c.text(m, h - m + 12, b.RISK_SHORT, 23, b.MUTED)
    c.text(w - m, h - m + 12, "Neil Daley, Daley Valuations", 23, b.MUTED, ha="right")
    return c


def cover(a):
    w, h = SIZES[a.size]
    c, m = Canvas(w, h), 72
    c.text(m, m + 28, a.series, 34, b.COPPER, bold=True)
    c.wrapped(m, m + 80, a.title, 100, w - 2 * m, 4, lead=1.08)
    if a.signal:
        c.chip(m, h - m - 72, a.signal, 38)
    c.mark(w - m - 96, h - m - 96, 96)
    return c


def brand_files(out):
    out.mkdir(parents=True, exist_ok=True)
    tag, sub = "135+ FTSE stocks valued every Friday.", "Three valuation models. One signal."

    c = Canvas(1500, 500)                       # X trims the sides and the photo covers bottom left
    c.mark(1244, 66, 112)
    c.text(1356, 262, "Three valuation", 76, heading=True, ha="right")
    c.text(1356, 344, "models. One signal.", 76, heading=True, ha="right")
    c.text(1356, 410, "135+ FTSE stocks valued every week", 37, ha="right")
    c.rect(0, 490, 1500, 10, b.COPPER)
    c.save(out / "x-banner-1500x500.png")

    c = Canvas(1344, 256)
    s = c.width("Daley Valuations", 118, heading=True) + 176
    x = (1344 - s) / 2
    c.mark(x, 58, 140)
    c.text(x + 176, 168, "Daley Valuations", 118, heading=True)
    c.save(out / "substack-wordmark-1344x256.png")

    c = Canvas(1100, 220)
    c.mark(48, 50, 112)
    c.text(190, 110, "Daley Valuations", 64, heading=True)
    c.text(190, 156, tag, 30)
    c.rect(0, 214, 1100, 6, b.COPPER)
    c.save(out / "substack-email-header-1100x220.png")

    c = Canvas(1456, 816)
    y = c.wrapped(72, 250, tag, 98, 810, 2)
    c.text(72, y + 74, sub + " All free.", 36, max_w=800)
    c.mark(72, 72, 88)
    c.text(184, 134, "Daley Valuations", 50, heading=True)
    c.text(72, 736, "By Neil Daley, PhD", 32, bold=True)
    c.photo(936, 0, 520, 804)
    c.rect(0, 804, 1456, 12, b.COPPER)
    c.save(out / "substack-cover-1456x816.png")


def main():
    p = argparse.ArgumentParser(formatter_class=argparse.RawDescriptionHelpFormatter, description=__doc__)
    sub = p.add_subparsers(dest="kind", required=True)
    for kind in ("ranking", "stock", "models", "cover"):
        q = sub.add_parser(kind)
        q.add_argument("--size", choices=SIZES, default="article" if kind in ("models", "cover") else "x")
        q.add_argument("--date", help="YYYY-MM-DD, today if left out")
        q.add_argument("--out", default=f"{kind}.png")
        q.add_argument("--title", required=kind in ("ranking", "cover"))
        if kind == "ranking":
            q.add_argument("--rows", required=True)
            q.add_argument("--subtitle", default="What each share is worth on my models, divided by its price")
        if kind in ("stock", "models"):
            q.add_argument("--company", required=True)
        if kind in ("stock", "cover"):
            q.add_argument("--signal", choices=b.SIGNALS, required=kind == "stock")
        if kind == "stock":
            q.add_argument("--ratio", type=float, required=True)
            q.add_argument("--price", required=True)
            q.add_argument("--target", required=True)
        if kind == "models":
            q.add_argument("--price", type=float, required=True)
            q.add_argument("--bars", required=True)
        if kind == "cover":
            q.add_argument("--series", default="Deep dive")
    sub.add_parser("brand").add_argument("--out", default="brand-files")
    a = p.parse_args()
    if a.kind == "brand":
        brand_files(Path(a.out))
    else:
        globals()[a.kind](a).save(a.out)


if __name__ == "__main__":
    main()
