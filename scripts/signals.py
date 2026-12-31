"""signals.py - the ONE place the signal rule lives (created 2026-10-27).

Every script that turns a value ratio into a signal imports from here:
valuation.py, generate_dashboard.py, generate_tracker.py, build_site.py (both
the site repo and the local shim), generate_tracker_images.py and
generate_tracker_hero.py. Change the rule here and it changes everywhere.

Not covered: the Excel IF() formulas written by sync_portfolio.py and
fix_portfolio_formulas.py (Excel cannot import Python).

Rule
  DVR >= 1.25 Strong Buy | >= 1.10 Buy | >= 0.90 Fair Value | >= 0.75 Sell | else Strong Sell
  Single-source names (target rests on one component, "...100%)" in the
  method, or on the Analyst Consensus fallback) are flagged, not capped
  (Neil's call, 2026-10-27). Outputs show a "1 model" / "Consensus" tag
  beside the signal. The cap from 2026-10-14 can be switched back on with
  CAP_SINGLE_SOURCE = True.
"""

CAP_SINGLE_SOURCE = False

import json
import re
from pathlib import Path

STRONG_BUY, BUY, FAIR, SELL = 1.25, 1.10, 0.90, 0.75
ORDER = ["Strong Sell", "Sell", "Fair Value", "Buy", "Strong Buy"]


def raw_signal(vr):
    """Signal from the value ratio alone, no cap. None -> 'N/A'.
    Rounded to the 2 decimals every output shows, so a ratio displayed as 1.25
    is always a Strong Buy (OSB.L at 1.2466 was 1.25 and Buy, 2026-12-30)."""
    if vr is None:
        return "N/A"
    try:
        vr = float(vr)
    except (TypeError, ValueError):
        return "N/A"
    if vr != vr:          # NaN
        return "N/A"
    vr = round(vr, 2)
    if vr >= STRONG_BUY: return "Strong Buy"
    if vr >= BUY:        return "Buy"
    if vr >= FAIR:       return "Fair Value"
    if vr >= SELL:       return "Sell"
    return "Strong Sell"


def is_single_source(method):
    """True when the target rests on one component or on analyst consensus."""
    m = str(method or "")
    return "100%)" in m or m.startswith("Analyst Consensus")


# ── Under-offer flag (2026-11-16) ───────────────────────────────────────────
# Stocks under a firm or shareholder-approved takeover offer trade on the offer
# price less a deal spread, not on standalone value, so the model signal is
# replaced by UNDER_OFFER. Source: data/under_offer.json, kept by hand (a
# corporate-action fact, not a valuation override). A "possible" (Rule 2.4)
# entry adds an Investigate reason only. Triggered by TATE.L (Ingredion 595p).
UNDER_OFFER = "Under offer"
OFFER_FILE = Path(__file__).resolve().parent.parent / "data" / "under_offer.json"
_OFFERS = None


def _offers():
    global _OFFERS
    if _OFFERS is None:
        try:
            raw = json.loads(OFFER_FILE.read_text(encoding="utf-8"))
            _OFFERS = {str(e["ticker"]).upper(): e for e in raw.get("offers", [])}
        except FileNotFoundError:
            _OFFERS = {}
    return _OFFERS


def offer_for(ticker):
    """The under_offer.json entry for a ticker (with or without '.L'), or None."""
    if not ticker:
        return None
    t = str(ticker).strip().upper()
    o = _offers()
    return o.get(t) or o.get(t + ".L") or (o.get(t[:-2]) if t.endswith(".L") else None)


def is_under_offer(ticker):
    """True for a firm or approved offer: the signal is replaced."""
    e = offer_for(ticker)
    return bool(e) and e.get("status") in ("firm", "approved")


def signal(vr, method=None, ticker=None):
    """The published signal. Under offer first (if ticker given), then the
    single-source cap only if CAP_SINGLE_SOURCE."""
    if ticker and is_under_offer(ticker):
        return UNDER_OFFER
    s = raw_signal(vr)
    if CAP_SINGLE_SOURCE and is_single_source(method):
        if s == "Strong Buy":  return "Buy"
        if s == "Strong Sell": return "Sell"
    return s


# ── Earnings safeguard (shared, 2026-11-09) ─────────────────────────────────
# One rule for the non-financial EPV and the financial EPS components.
# EPS is dropped when trailing or forward EPS is zero/negative (forward since
# 2026-12-30: a forecast loss used to fall back to trailing EPS), or when forward / trailing
# EPS falls outside EPS_GUARD_LOW..EPS_GUARD_HIGH. The keep/drop rule is
# unchanged from 2026-10-14. New: a ratio within EPS_GUARD_BAND (10%) of either
# edge (0.45-0.55x, 1.8-2.2x) is flagged "EPS near guard" in Investigate,
# because a few pence of consensus change can flip it (EDV.L sat at 1.9986x on
# 2026-11-09 and moved Buy -> Strong Buy with no news). Flag only, no cap.
EPS_GUARD_LOW  = 0.5
EPS_GUARD_HIGH = 2.0
EPS_GUARD_BAND = 0.10


def _num(v):
    try:
        v = float(v)
    except (TypeError, ValueError):
        return None
    return None if v != v else v   # NaN -> None


def eps_guard(fwd_eps, trail_eps):
    """(keep, ratio, near). keep=False means drop EPS-based components.
    ratio is forward / trailing EPS when both are positive, else None.
    near is True when ratio lies within EPS_GUARD_BAND of either edge."""
    t, f = _num(trail_eps), _num(fwd_eps)
    if (t is not None and t <= 0) or (f is not None and f <= 0):
        return False, None, False
    if f is not None and t is not None:
        r = f / t
        keep = EPS_GUARD_LOW <= r <= EPS_GUARD_HIGH
        near = any(e * (1 - EPS_GUARD_BAND) <= r <= e * (1 + EPS_GUARD_BAND)
                   for e in (EPS_GUARD_LOW, EPS_GUARD_HIGH))
        return keep, r, near
    return True, None, False


# ── Second signal + Investigate flag (2026-10-27) ──────────────────────────
# The model signal is the strict view. The forward signal is the same blend
# with EPV rebuilt on forward consensus EPS wherever the earnings safeguard
# (loss-making year, or forward / trailing EPS outside 0.5-2.0x; see eps_guard) drops EPV, i.e. the
# market's recovery case. When the two are INVESTIGATE_BANDS or more apart,
# the outcome hinges on whether earnings recover: flag for investigation.
INVESTIGATE_BANDS = 2


def bands_apart(a, b):
    """Number of signal bands between two labels (0 if either is not a signal)."""
    if a not in ORDER or b not in ORDER:
        return 0
    return abs(ORDER.index(a) - ORDER.index(b))


STRONG = ("Strong Buy", "Strong Sell")


def _blend_weights(method):
    """{component: weight} from an archetype blend label, e.g. '(ddm:20%/dcf:80%)'."""
    m = re.search(r"\(([a-z]+:\d+%(?:/[a-z]+:\d+%)*)\)", str(method or ""))
    if not m:
        return {}
    return {p.split(":")[0]: float(p.split(":")[1].rstrip("%")) for p in m.group(1).split("/")}


def hinges_on(model_signal, vr, method, components):
    """Components whose removal alone moves a Strong signal out of Strong.
    Re-blends the remaining components with their weights renormalised."""
    w = _blend_weights(method)
    vals = {}
    for n in w:
        v = (components or {}).get(n)
        try:
            v = float(v)
        except (TypeError, ValueError):
            continue
        if v > 0:
            vals[n] = v
    if model_signal not in STRONG or vr is None or len(vals) < 2:
        return []
    blend = sum(w[n] * vals[n] for n in vals) / sum(w[n] for n in vals)
    out = []
    for k in vals:
        rest = [n for n in vals if n != k]
        b2 = sum(w[n] * vals[n] for n in rest) / sum(w[n] for n in rest)
        if raw_signal(float(vr) * b2 / blend) != model_signal:
            out.append(k.upper())
    return out


def investigate_reasons(model_signal, forward_signal, method=None, components=None, vr=None,
                        eps_ratio=None, ticker=None, fcf_ratio=None, forward_method=None):
    """Why a stock needs a closer look (empty list = no flag). Updated 2026-10-27:
      Any signal:          model vs forward signal INVESTIGATE_BANDS+ apart.
      Strong Buy / Sell:   also flagged for ANY warning sign -
                           target rests on one method or on consensus,
                           forward signal disagrees at all,
                           signal hinges on one method (dropping it alone
                           moves the stock out of Strong).
      Any signal (2026-11-09): forward/trailing EPS within 10% of a guard
                           edge -> "EPS near guard (2.00x)".
      2026-11-23 (VTY.L review):
        Fix 2 - the warning-sign checks above now run when EITHER view is
                Strong, matching on_investigate_list(). Before, a strict Buy
                with a forward Strong Buy got no flag, even on a consensus
                target (VTY.L 23 Nov: Buy 262p consensus / forward SB 572p).
                "hinges on" still needs a Strong model signal (it re-blends
                the model components).
        Fix 1 - "forward rests on 1 model" when the forward signal is Strong and
                the forward target rests on one component (its blend label
                ends "...100%)"). VTY.L: forward 572p = 15x forward EPS only.
    forward_method: blend label of the forward target, or None when the
    forward view simply equals the model view. Callers without the label
    (dashboard, tracker) use forward_method_from().
    The reason text deliberately does not start "forward view", which
    build_site.py maps to "Forward view differs".
    components: {"dcf": v, "ddm": v, "epv": v} in the same currency.
    eps_ratio: forward / trailing EPS, or None."""
    reasons = []
    offer = offer_for(ticker)
    if offer:
        reasons.append(f"under offer at {offer.get('offer_price')}p ({offer.get('bidder')}, {offer.get('status')})")
    gap = bands_apart(model_signal, forward_signal)
    strong_any = model_signal in STRONG or forward_signal in STRONG   # fix 2, 2026-11-23
    if gap >= INVESTIGATE_BANDS or (strong_any and gap >= 1):
        reasons.append(f"forward view {forward_signal}")
    if strong_any:
        m = str(method or "")
        if m.startswith("Analyst Consensus"):
            reasons.append("consensus target")
        elif is_single_source(m):
            reasons.append("1 model")
        if model_signal in STRONG:
            for k in hinges_on(model_signal, vr, m, components):
                reasons.append(f"hinges on {k}")
    # Fix 1, 2026-11-23: forward target on a single component
    if (forward_signal in STRONG and forward_method
            and is_single_source(forward_method) and forward_method != str(method or "")):
        reasons.append("forward rests on 1 model")
    if eps_ratio is not None and eps_guard(eps_ratio, 1.0)[2]:
        reasons.append(f"EPS near guard ({eps_ratio:.2f}x)")
    # FCF outlier year (2026-11-16): one of the three DCF years is below 0.5x or
    # above 2.0x the mean of the other two (valuation.get_fcf_per_share).
    if fcf_ratio is not None:
        reasons.append(f"FCF outlier year ({fcf_ratio:.2f}x)")
    return reasons


def forward_method_from(components, model_target, forward_target):
    """Forward blend label for callers that only hold the stored components
    (generate_dashboard, generate_tracker), 2026-11-23. A separate forward
    target exists only when the earnings component was dropped, so the forward
    blend is the surviving model components plus forward EPS. With no surviving
    component it rests on forward EPS alone. Best effort: a component with zero
    archetype weight still counts as surviving, so the flag can be missed,
    never wrongly raised."""
    m, f = _num(model_target), _num(forward_target)
    if not m or not f or abs(f - m) <= 1e-9 * max(1.0, abs(m)):
        return None
    alive = [k for k, v in (components or {}).items() if (_num(v) or 0) > 0]
    return "Forward(eps:100%)" if not alive else "Forward(multi)"


def investigate(model_signal, forward_signal, method=None, components=None, vr=None,
                eps_ratio=None, ticker=None, fcf_ratio=None, forward_method=None):
    return bool(investigate_reasons(model_signal, forward_signal, method, components, vr,
                                    eps_ratio, ticker, fcf_ratio, forward_method))


# ── Actionable Investigate list (Neil's rule, 2026-10-27) ──────────────────
# Only two cases get investigated:
#   watchlist / not held  -> Strong Buy on EITHER the model or the forward view
#   held in the portfolio -> Strong Sell on EITHER the model or the forward view
# investigate_reasons() then explains the warning signs, if any.
def on_investigate_list(held, model_signal, forward_signal, ticker=None):
    # Under offer (2026-11-16): a merger-arbitrage decision, not a valuation one.
    if ticker and is_under_offer(ticker):
        return False
    views = {model_signal, forward_signal}
    return ("Strong Sell" in views) if held else ("Strong Buy" in views)
