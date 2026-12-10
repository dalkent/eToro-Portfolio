"""check_signals.py - pre-deploy guard for daleyvaluations.com (2026-10-27).

Run by website.bat after the site build and before git commit/push. Exits 1
(blocking the deploy) if:
  1. Any site signal disagrees with signals.py applied to that row's own DVR
     and the model method in etoro_master.json.
  2. The "1 model" / "Consensus" marker is missing or wrongly applied.
  3. A site target differs from the JSON blended target (blend_overrides.json
     entries are allowed).
  4. A per-ticker page or the Cheapest/Most Expensive panels show a different
     signal from the main table.
  5. A script has grown its own private copy of the signal thresholds
     (how the site drifted from the model before 2026-10-27).

Usage: python check_signals.py [--site PATH] [--data PATH]
"""
import argparse, html, json, os, re, sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import signals

ap = argparse.ArgumentParser()
ap.add_argument("--site", type=Path, default=Path(os.environ.get("SITE_DIR", HERE.parent.parent / "daleyvaluations-site")))
ap.add_argument("--data", type=Path, default=HERE.parent / "data" / "etoro_master.json")
a = ap.parse_args()

errors, warnings = [], []
data = json.loads(a.data.read_text(encoding="utf-8"))
val = {(v.get("Ticker") or "").strip(): v for v in data["assumptions"]["valuations"]}
try:
    overrides = json.loads((a.site / "blend_overrides.json").read_text(encoding="utf-8"))
except Exception:
    overrides = {}

index = (a.site / "index.html").read_text(encoding="utf-8")
attr = lambda row, k: html.unescape(re.search(rf'data-{k}="([^"]*)"', row).group(1)) if re.search(rf'data-{k}="', row) else None
rows = re.findall(r"<tr data-ticker=[^>]*>", index)
if not rows:
    errors.append("No tracker rows found in index.html - build output not recognised")

table = {}
for row in rows:
    t, sig, vr, tgt, mk = (attr(row, k) for k in ("ticker", "signal", "vr", "target", "marker"))
    table[t] = sig
    v = val.get(t)
    if v is None:
        errors.append(f"{t}: on site but not in etoro_master.json"); continue
    method = v.get("Model / Method") or ""
    vr_f = float(vr) if vr not in (None, "", "0") else None
    exp = signals.signal(vr_f, method, t)   # ticker: under-offer flag (2026-11-16)
    if sig != exp:
        errors.append(f"{t}: site says {sig}, rule gives {exp} (DVR {vr_f}, method {method})")
    if bool(mk) != signals.is_single_source(method):
        errors.append(f"{t}: marker '{mk}' inconsistent with method {method}")
    jt = v.get("Blended Target (GBP / USD)")
    if t not in overrides and jt and tgt not in (None, "", "0") and abs(float(tgt) - float(jt)) > 1e-6 * max(1, abs(float(jt))):
        errors.append(f"{t}: site target {tgt} != JSON {jt}")

# Extremes panels and per-ticker pages must match the main table
for m in re.finditer(r'class="extreme-ticker">([^<]+)<.*?class="signal [a-z]+">([^<]+)<', index, re.S):
    t, s = m.group(1), m.group(2)
    if table.get(t) != s:
        errors.append(f"{t}: extremes panel says {s}, table says {table.get(t)}")
for t, s in table.items():
    p = a.site / "ticker" / f"{t.lower().replace('.', '-').replace('/', '-')}.html"
    if not p.exists():
        warnings.append(f"{t}: no ticker page"); continue
    m = re.search(r'class="signal [a-z]+ signal-large">([^<]+)<', p.read_text(encoding="utf-8"))
    if not m or m.group(1) != s:
        errors.append(f"{t}: ticker page says {m.group(1) if m else '?'}, table says {s}")

# No private copies of the thresholds. Allowed: signals.py itself, Excel formula
# writers (Excel can't import Python), the raw-ratio diagnostic, and backups.
ALLOWED = {"signals.py", "check_signals.py", "sync_portfolio.py", "fix_portfolio_formulas.py",
           "check_archetype_outputs.py"}
pat = re.compile(r"(>=|<)\s*(1\.25|1\.10?|0\.90?|0\.75)\b")
for d in (HERE, a.site / "scripts"):
    for f in d.glob("*.py"):
        if f.name in ALLOWED:
            continue
        for i, line in enumerate(f.read_text(encoding="utf-8", errors="ignore").splitlines(), 1):
            code = line.split("#")[0]
            if pat.search(code) and re.search(r"vr|value_ratio|ratio", code, re.I):
                errors.append(f"{f.name}:{i}: looks like a private signal threshold - use signals.py: {line.strip()[:90]}")

print(f"check_signals: {len(table)} site rows checked")
for w in warnings: print(f"  WARNING {w}")
for e in errors: print(f"  FAIL {e}")
if errors:
    print(f"check_signals: FAILED ({len(errors)} problem(s)) - do not deploy")
    sys.exit(1)
print("check_signals: OK - site signals match signals.py and the JSON")
