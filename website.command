#!/bin/bash
# ============================================================================
# website.command - Mac equivalent of website.bat
#
# Rebuild + deploy daleyvaluations.com.
#
# Default behaviour (same as website.bat):
#   0. git pull --ff-only in the eToro repo (warns and carries on if it fails)
#   1. scripts/build_site_guarded.py: inside the eToro Sync run guard (lock,
#      copy down incl. public_signal_log.csv), build_site.py --refresh-prices
#      in the site repo, check_signals.py (blocks the deploy on a FAIL), then
#      upload the updated signal log to Drive
#   2. git add . / commit / push in the site repo; Cloudflare deploys in ~60 s
#
# Flags:
#   --revalue    Re-run valuations first via run_daily.py: eToro Sync lock,
#                copy down from Drive, backup, valuation.py,
#                sync_xlsx_to_vault.py, upload to Drive.
#   --tracker    Also lock the FTSE Tracker .md to vault Drafts and render the
#                hero + 6 table PNGs (Tuesday Substack flow).
#   --no-deploy  Build the site locally only - don't commit or push.
#                (The signal log is still synced through Drive.)
#   --force-lock / --allow-dirty   Passed to the run guard (see run_guard.py).
#
# The site repo is SITE_REPO from scripts/paths.py
# (~/ClaudeCode/daleyvaluations-site unless SITE_REPO is set).
#
# Examples:
#   ./website.command --no-deploy
#   ./website.command --revalue --tracker --no-deploy
# ============================================================================

cd "$(dirname "$0")"
ETORO_DIR="$(pwd)"

if [ ! -x .venv/bin/python ]; then
  echo "ERROR: .venv not found. Create it with:"
  echo "  python3 -m venv .venv && .venv/bin/pip install -r requirements.txt"
  exit 1
fi
PY="$ETORO_DIR/.venv/bin/python"
export PYTHONIOENCODING=utf-8

REVALUE=0; TRACKER=0; NO_DEPLOY=0; GUARD_FLAGS=""
for a in "$@"; do
  case "$a" in
    --revalue)   REVALUE=1 ;;
    --tracker)   TRACKER=1 ;;
    --no-deploy) NO_DEPLOY=1 ;;
    --force-lock|--allow-dirty) GUARD_FLAGS="$GUARD_FLAGS $a" ;;
    *) echo "WARNING: unknown flag $a (ignored)" ;;
  esac
done

echo
echo "============================================================"
echo "  website.command - rebuild + deploy daleyvaluations.com"
echo "  revalue=$REVALUE  tracker=$TRACKER  no-deploy=$NO_DEPLOY"
echo "============================================================"

echo
echo "[pre] git pull --ff-only (eToro) ..."
GIT_TERMINAL_PROMPT=0 git pull --ff-only || echo "  WARNING: git pull failed - running local code"

SITE_DIR="$("$PY" -c 'import sys; sys.path.insert(0,"scripts"); from paths import SITE_REPO; print(SITE_REPO)')"

# ---- Step A: optional revalue ----
if [ "$REVALUE" = "1" ]; then
  echo
  echo "[A] Revalue via run_daily.py ..."
  if ! "$PY" run_daily.py $GUARD_FLAGS; then
    echo "ERROR: revalue failed (run_daily.py) - see above. Site not rebuilt."
    exit 1
  fi
fi

# ---- Step B: rebuild site + check signals, inside the run guard ----
# build_site_guarded.py takes the eToro Sync lock, copies down from Drive
# (incl. public_signal_log.csv), runs build_site.py --refresh-prices and
# check_signals.py, then uploads the updated signal log. Exit codes:
# 1 build, 2 signal check, 3 Drive upload, 4 guard refused.
echo
echo "[B] Site build inside the run guard (lock, copy down, build, check, upload)..."
if [ ! -d "$SITE_DIR" ]; then
  echo "ERROR: Site directory not found: $SITE_DIR"
  exit 1
fi
echo
echo "[pre] git pull --ff-only (daleyvaluations-site) ..."
if ! GIT_TERMINAL_PROMPT=0 git -C "$SITE_DIR" pull --ff-only; then
  echo "ERROR: could not update the site folder from GitHub (git pull --ff-only failed)."
  echo "       The site was NOT rebuilt. Check for uncommitted edits in $SITE_DIR."
  exit 1
fi
"$PY" scripts/build_site_guarded.py $GUARD_FLAGS
rc=$?
case $rc in
  0) ;;
  1) echo "ERROR: build_site.py failed."; exit 1 ;;
  2) echo "ERROR: signal check failed. Site was built locally but NOT deployed."
     echo "       See the FAIL lines above."; exit 1 ;;
  3) echo "ERROR: Drive upload refused or failed. Site was built locally but NOT deployed."; exit 1 ;;
  *) echo "ERROR: run guard refused to start (see above). Site not rebuilt."; exit 1 ;;
esac
cd "$SITE_DIR" || exit 1

# ---- Step C: optional deploy ----
if [ "$NO_DEPLOY" = "1" ]; then
  echo
  echo "[C] Skipping deploy (--no-deploy). Site built locally only."
else
  echo
  echo "[C] Committing + pushing (Cloudflare auto-deploys)..."
  git add .
  if git diff --cached --quiet; then
    echo "  No site changes to commit."
  else
    git commit -m "Refresh: $(date +%F)" || { echo "ERROR: git commit failed."; exit 1; }
    git push || { echo "ERROR: git push failed."; exit 1; }
  fi
fi
cd "$ETORO_DIR" || exit 1

# ---- Step D: optional tracker (Tuesday Substack flow) ----
if [ "$TRACKER" = "1" ]; then
  echo
  echo "[D1] Locking FTSE Tracker .md to vault Drafts..."
  "$PY" scripts/generate_tracker.py || echo "WARNING: generate_tracker.py failed."
  echo
  echo "[D2] Rendering 6 tracker-table PNGs..."
  "$PY" scripts/generate_tracker_images.py || echo "WARNING: generate_tracker_images.py failed."
  echo
  echo "[D3] Rendering hero cover image..."
  "$PY" scripts/generate_tracker_hero.py || echo "WARNING: generate_tracker_hero.py failed."
fi

echo
echo "============================================================"
echo "  website.command - DONE"
if [ "$NO_DEPLOY" = "1" ]; then echo "  Built locally; not pushed."; else echo "  Live: https://daleyvaluations.com"; fi
if [ "$TRACKER" = "1" ]; then echo "  Tracker: .../Daley's Brain/Projects/eToro & Investing/Drafts/"; fi
echo "============================================================"
echo
exit 0
