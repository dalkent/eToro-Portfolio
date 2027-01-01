"""generate_tracker_hero.py: render the cover image for the weekly FTSE Valuation Tracker.

Brand Identity v2 layout (colours, fonts and logo come from brand_2027.py):
  - "FTSE Valuation Tracker" and the date, with the logo top right
  - One bar showing how many stocks carry each signal
  - Up to six of the portfolio's Strong Buys, ranked by value ratio
  - Risk wording and the Substack address

Uses the same site loader as generate_tracker.py / generate_tracker_images.py
so signal counts and DVRs match daleyvaluations.com exactly.

Output:
  Drafts\\Article Images\\YYYY-MM-DD tracker_tables\\00_hero.png

Usage:
  python scripts/generate_tracker_hero.py
  python scripts/generate_tracker_hero.py --date 2026-05-05
"""
from __future__ import annotations

import re
import argparse
import os
import sys
from collections import Counter
from datetime import date, datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import brand_2027 as brand  # sets the fonts and the Agg backend
import matplotlib.pyplot as plt
import matplotlib.patches as patches

# ── Paths ─────────────────────────────────────────────────────────────────────
BASE_DIR  = Path(__file__).parent.parent
SITE_REPO = Path(r"C:\Users\Neil\ClaudeCode\daleyvaluations-site")
VAULT     = Path(os.environ.get("VAULT_ROOT", r"C:\Users\Neil\My Drive\Daley's Brain"))
DRAFTS    = VAULT / "Projects" / "eToro & Investing" / "Drafts"

# ── Data load (mirror of generate_tracker_images.py) ──────────────────────────
def load_records():
    sys.path.insert(0, str(SITE_REPO / "scripts"))
    import build_site  # type: ignore
    import importlib; importlib.reload(build_site)
    data = build_site.load_data(build_site.DEFAULT_DATA_FILE)
    held = build_site.load_held_tickers(build_site.DEFAULT_PORTFOLIO_FILE)
    all_recs = build_site.join_records(data)
    public = build_site.filter_public(all_recs)
    prices = build_site.fetch_live_prices(public, force_refresh=False)
    public = build_site.apply_live_prices(public, prices)
    for r in public:
        try:   # ticker = under-offer flag (2026-11-16); older site build_site lacks it
            sig, _ = build_site.signal_for(r.get("value_ratio"), r.get("model_method") or r.get("model"), r.get("ticker"))
        except TypeError:
            sig, _ = build_site.signal_for(r.get("value_ratio"), r.get("model_method") or r.get("model"))
        r["computed_signal"] = sig
    return public, held


# ── Hero rendering ────────────────────────────────────────────────────────────
def render_hero(records, held, output_path, hero_date: date):
    held_upper = {h.upper() for h in (held or set())}
    in_port = lambda r: (r.get("yahoo_ticker") or r["ticker"]).upper() in held_upper

    # 1. Signal counts
    counts = Counter()
    for r in records:
        counts[r.get("computed_signal") or "N/A"] += 1
    sig_order = ["Strong Buy", "Buy", "Fair Value", "Sell", "Strong Sell"]
    sig_vals  = [counts.get(s, 0) for s in sig_order]
    universe  = sum(sig_vals)

    # 2. Top 6 portfolio Strong Buys by VR (fall back to universe-wide if none held)
    # Cap VR at 10 to exclude data anomalies (e.g. FXPO.L at 165x)
    MAX_SANE_VR = 10.0
    top6_port = sorted(
        [r for r in records
         if in_port(r)
         and r.get("computed_signal") == "Strong Buy"
         and (r.get("value_ratio") or 0) <= MAX_SANE_VR],
        key=lambda r: -(r.get("value_ratio") or 0),
    )[:6]
    if top6_port:
        top6 = top6_port
        top6_label = "My cheapest Strong Buys, by value ratio"
    else:
        top6 = sorted(
            [r for r in records
             if r.get("computed_signal") == "Strong Buy"
             and (r.get("value_ratio") or 0) <= MAX_SANE_VR],
            key=lambda r: -(r.get("value_ratio") or 0),
        )[:6]
        top6_label = "Cheapest FTSE Strong Buys, by value ratio"

    # 3. Layout: 14 x 9 inches, saved at 120 dpi = 1680 x 1080 px.
    # Units are inches. Text stays at 20pt or more so it can be read on a phone.
    W, H, M = 14, 9, 0.7
    fig = plt.figure(figsize=(W, H), dpi=120, facecolor=brand.IVORY)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, W)
    ax.set_ylim(0, H)
    ax.axis("off")
    renderer = fig.canvas.get_renderer()

    def text(x, y, s, size, colour=brand.INK, heading=False, bold=False, max_w=None, **kw):
        t = ax.text(x, y, s, fontsize=size, color=colour,
                    family=brand.HEADING if heading else brand.TEXT,
                    weight="bold" if (heading or bold) else "normal", **kw)
        while max_w and size > 14 and t.get_window_extent(renderer).width / fig.dpi > max_w:
            size -= 1
            t.set_fontsize(size)
        return t

    day = f"{hero_date.day} {hero_date:%B %Y}"
    text(M, 7.62, "FTSE Valuation Tracker", 58, heading=True, va="baseline")
    text(M, 7.02, day, 26, va="baseline")
    brand.draw_mark(ax, W - M - 1.3, 7.05, 1.3)

    # Signal bar: widths follow the counts, with a floor so a small count still fits
    if universe > 0:
        gap, full = 0.05, W - 2 * M
        shown = [(s, n) for s, n in zip(sig_order, sig_vals) if n]
        floor = 1.0
        widths = [max(floor, n / universe * full) for _, n in shown]
        spare = sum(w - floor for w in widths)
        over = sum(widths) + gap * (len(shown) - 1) - full
        widths = [w - over * (w - floor) / spare if spare else w for w in widths]
        x = M
        for (sig, n), w in zip(shown, widths):
            bg, fg = brand.SIGNALS[sig]
            ax.add_patch(patches.Rectangle((x, 5.2), w, 1.25, facecolor=bg, edgecolor="none"))
            text(x + 0.16, 5.79, str(n), 46, fg, heading=True, va="center")
            for k, word in enumerate(sig.split(" ") if w < 1.9 else [sig]):
                text(x + 0.02, 4.8 - k * 0.32, word, 20, va="baseline")
            x += w + gap

    # Cheapest holdings
    text(M, 3.72, top6_label, 26, heading=True, va="baseline")
    col_w = (W - 2 * M - 2 * 0.5) / 3
    for i, r in enumerate(top6):
        x = M + (i % 3) * (col_w + 0.5)
        y = 2.3 - (i // 3) * 1.2
        ax.add_line(plt.Line2D([x, x + col_w], [y + 1.1, y + 1.1], color=brand.RULE, lw=1.6))
        vr = r.get("value_ratio")
        text(x + col_w, y + 0.52, f"{vr:.2f}" if vr is not None else "n/a", 40, brand.COPPER,
             heading=True, ha="right", va="center")
        text(x, y + 0.7, re.sub(r"\s+(plc|p\.l\.c\.)$", "", r.get("company") or r["ticker"], flags=re.I), 23, bold=True, va="center", max_w=col_w - 1.35)
        text(x, y + 0.32, r.get("sector") or "", 18, va="center", max_w=col_w - 1.35)

    # Footer
    ax.add_line(plt.Line2D([M, W - M], [0.78, 0.78], color=brand.COPPER, lw=2.5))
    text(M, 0.42, brand.RISK_SHORT, 20, va="center")
    text(W - M, 0.42, "daleyvaluations.substack.com", 20, ha="right", va="center")

    fig.savefig(output_path, dpi=120, facecolor=brand.IVORY)
    plt.close(fig)
    print(f"  Saved hero: {output_path}")


# ── Main ─────────────────────────────────────────────────────────────────────
def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    parser = argparse.ArgumentParser()
    parser.add_argument("--date", type=str, default=None,
                        help="Date stamp for output folder and the date on the image (YYYY-MM-DD)")
    parser.add_argument("--out-dir", type=str, default=None,
                        help="Override output directory")
    args = parser.parse_args()

    hero_date = (datetime.strptime(args.date, "%Y-%m-%d").date()
                 if args.date else date.today())
    stamp = hero_date.isoformat()
    out_dir = Path(args.out_dir) if args.out_dir else (
        DRAFTS / "Article Images" / f"{stamp} tracker_tables"
    )
    out_dir.mkdir(parents=True, exist_ok=True)
    print(f"Output dir: {out_dir}")

    print("Loading records via site loader (matches website universe) …")
    records, held = load_records()
    print(f"  {len(records)} publishable FTSE equities, {len(held or set())} held.")

    render_hero(records, held, out_dir / "00_hero.png", hero_date)


if __name__ == "__main__":
    main()
