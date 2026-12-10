#!/bin/bash
# ============================================================================
# eToro.command - Mac equivalent of eToro.bat
#
# Refresh eToro portfolio data + recompute valuations.
# Updates data/eToro_Master.xlsx, data/etoro_master.json and
# dashboards/eToro_dashboard.html, then copies the dashboard to Drive Upload
# and the xlsx + JSON to Drive eToro Sync (via run_all.py).
#
# Before running, it does a git pull so the Mac runs the same code as the PC.
# run_all.py then takes the eToro Sync run lock (so the PC and Mac never run
# at once), copies the shared data files down from Drive, and uploads them at
# the end only if Drive did not change mid-run (scripts/run_guard.py).
#
# Steps (delegated to run_all.py, same as eToro.bat):
#   0. backup_xlsx.py          - back up xlsx + json
#   1. sync_portfolio.py       - pull positions from eToro API
#   2. valuation.py            - recompute DCF/DDM/EPV across all tickers
#   3. sync_xlsx_to_vault.py   - export xlsx -> data/etoro_master.json + vault
#   4. generate_dashboard.py   - regenerate eToro_dashboard.html
#   then copy to Drive Upload + mirror to Drive eToro Sync
#
# Use (double-click in Finder, or from Terminal):
#   ./eToro.command               - full run (~3-4 min)
#   ./eToro.command --no-sync     - skip eToro API, just revalue + regen dashboard
#   ./eToro.command --dash        - skip sync + valuations, just regen dashboard
#   ./eToro.command --open        - open the dashboard when done
#   ./eToro.command --no-pull     - skip the git pull
#   ./eToro.command --force-lock  - replace a stale eToro Sync lock
#   ./eToro.command --allow-dirty - run with uncommitted pipeline code
# ============================================================================

set -e
cd "$(dirname "$0")"

if [ ! -x .venv/bin/python ]; then
  echo "ERROR: .venv not found. Create it with:"
  echo "  python3 -m venv .venv && .venv/bin/pip install -r requirements.txt"
  exit 1
fi
PY=.venv/bin/python

PULL=1
ARGS=()
for a in "$@"; do
  if [ "$a" = "--no-pull" ]; then PULL=0; else ARGS+=("$a"); fi
done

echo
echo "============================================================"
echo "  eToro.command - data refresh + valuations"
echo "  $(date '+%Y-%m-%d %H:%M:%S')"
echo "============================================================"

mkdir -p data dashboards logs

if [ "$PULL" = "1" ]; then
  echo
  echo "[pre] git pull (latest code) ..."
  GIT_TERMINAL_PROMPT=0 git pull --ff-only || echo "  WARNING: git pull failed - running local code"
fi

export PYTHONIOENCODING=utf-8
"$PY" run_all.py "${ARGS[@]}" 2>&1 | tee -a logs/etoro_command.log
exit ${PIPESTATUS[0]}
