#!/usr/bin/env python3
"""
run_all.py
──────────
Single command to refresh everything and regenerate the dashboard.

Steps:
  1. sync_portfolio.py  — pulls live positions from eToro API, syncs eToro_Master.xlsx
  2. valuation.py       — fetches prices, runs DCF/DDM/EPV, updates Assumptions sheet
  3. generate_dashboard.py — reads Excel + live prices, writes eToro_dashboard.html

Usage:
  python run_all.py            # full run (sync + valuations + dashboard)
  python run_all.py --dash     # skip sync & valuations, just regenerate dashboard
  python run_all.py --no-sync  # skip eToro API sync, run valuations + dashboard only

Both machines (2026-12-10): the whole run is wrapped in scripts/run_guard.py.
It refuses to run with uncommitted pipeline code (--allow-dirty overrides),
takes a lock in Drive eToro Sync so the PC and Mac never run at once
(--force-lock replaces a stale one), copies the shared data files down from
Drive first, and uploads them at the end only if Drive did not change mid-run.

Output:
  eToro_dashboard.html — open in any browser. No server required.
"""

import argparse
import os
import subprocess
import sys
import webbrowser
from pathlib import Path
from datetime import datetime

BASE_DIR = Path(__file__).parent
ENV_FILE = BASE_DIR / "etoro.env"
SCRIPTS  = BASE_DIR / "scripts"
PYTHON   = sys.executable

sys.path.insert(0, str(SCRIPTS))
from paths import UPLOAD_DIR
from run_guard import Guard, GuardError, add_cli_flags


def load_env(path: Path):
    if not path.exists():
        print(f"  WARNING: {path} not found — eToro API calls may fail")
        return
    with open(path, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            if "=" in line:
                key, _, value = line.partition("=")
                os.environ.setdefault(key.strip(), value.strip())


def run(label: str, script: Path) -> bool:
    print(f"\n[{datetime.now().strftime('%H:%M:%S')}] {label}")
    result = subprocess.run([PYTHON, str(script)], env=os.environ)
    if result.returncode != 0:
        print(f"  WARNING: exited with code {result.returncode}")
        return False
    return True


def main():
    parser = argparse.ArgumentParser(description="Refresh eToro dashboard")
    parser.add_argument("--dash",    action="store_true", help="Regenerate dashboard only (no API calls)")
    parser.add_argument("--no-sync", action="store_true", help="Skip eToro portfolio sync, run valuations + dashboard")
    parser.add_argument("--open",    action="store_true", help="Open eToro_dashboard.html in browser when done")
    add_cli_flags(parser)
    args = parser.parse_args()

    print("=" * 56)
    print("  run_all.py — eToro Dashboard Refresh")
    print(f"  {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 56)

    load_env(ENV_FILE)

    try:
        with Guard(label="run_all", force_lock=args.force_lock,
                   allow_dirty=args.allow_dirty) as guard:
            rc = pipeline(args, guard)
    except GuardError as e:
        print(f"\n  STOPPED: {e}\n")
        return 3

    print(f"\n[{datetime.now().strftime('%H:%M:%S')}] Done{'' if rc == 0 else f' (upload exit {rc})'}.\n")
    return rc


def pipeline(args, guard) -> int:
    if not args.dash:
        # Backup BEFORE any write to the xlsx, so a corrupted save can be rolled back.
        run("Step 0 — Backing up xlsx + json (rolling 14-day) ...", SCRIPTS / "backup_xlsx.py")

        if not args.no_sync:
            run("Step 1/3 — Syncing portfolio from eToro API ...", SCRIPTS / "sync_portfolio.py")
        else:
            print("\n  Skipping Step 1 (--no-sync)")

        run("Step 2/3 — Running valuations (DCF/DDM/EPV) ...", SCRIPTS / "valuation.py")

    # Export BEFORE the dashboard (fixed 2026-10-14): generate_dashboard.py reads
    # etoro_master.json, so building it first showed the previous run's targets.
    run("Step 3/4 — Exporting xlsx to vault + JSON cache ...", SCRIPTS / "sync_xlsx_to_vault.py")

    run("Step 4/4 — Generating dashboard ...", SCRIPTS / "generate_dashboard.py")

    dashboard = BASE_DIR / "dashboards" / "eToro_dashboard.html"
    if dashboard.exists():  # copy regardless of exit code — partial dashboard is better than none
        print(f"\n  Dashboard ready -> {dashboard}")
        # Copy to shared Upload folder regardless of whether price fetch succeeded
        import shutil
        upload_dest = UPLOAD_DIR / "eToro_dashboard.html"
        try:
            upload_dest.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(str(dashboard), str(upload_dest))
            print(f"  Copied to → {upload_dest}")
        except Exception as e:
            print(f"  WARNING: could not copy to Upload folder — {e}")
        if args.open:
            webbrowser.open(dashboard.as_uri())
            print("  Opened in browser.")
    else:
        print("\n  WARNING: eToro_dashboard.html not found — check for errors above")

    # ── Upload data to Google Drive eToro Sync (run_guard: refuses if the other
    # machine wrote Drive mid-run), then the PC-only extras via mirror_to_drive.
    return guard.upload()


if __name__ == "__main__":
    sys.exit(main())
