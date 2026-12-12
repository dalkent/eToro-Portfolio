#!/usr/bin/env python3
"""
build_site_guarded.py
─────────────────────
Steps B and B2 of website.command / website.bat, run inside the eToro Sync
run guard (scripts/run_guard.py) so the PC and the Mac share one
public_signal_log.csv instead of each keeping its own (2026-12-12).

    1. Guard: dirty check, lock SYNC_DIR/_run.lock, copy down from Drive
       (etoro_master.json, combined_portfolio.json, public_signal_log.csv, ...)
    2. SITE_REPO/scripts/build_site.py --refresh-prices  (appends today's rows
       to data/public_signal_log.csv)
    3. scripts/check_signals.py --site SITE_REPO
    4. Upload changed files to Drive eToro Sync (refuses if Drive changed
       mid-run). PC-only extras are not mirrored here.
    Lock released on exit, even after an error.

Commit and push stay in the launcher, after this script returns 0.

Exit codes (the launcher prints the matching message):
    0  built, checked and synced - OK to deploy
    1  build_site.py failed
    2  check_signals.py failed
    3  upload to Drive refused or failed
    4  guard refused to start (lock held, uncommitted code)

Usage:
    python scripts/build_site_guarded.py [--force-lock] [--allow-dirty]
"""
from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from paths import SCRIPTS_DIR, SITE_REPO  # noqa: E402
from run_guard import Guard, GuardError, add_cli_flags  # noqa: E402


def main() -> int:
    # Child output goes straight to the terminal: flush ours line by line so
    # the guard's messages stay in order with build_site.py's.
    sys.stdout.reconfigure(line_buffering=True)
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    add_cli_flags(ap)
    args = ap.parse_args()

    if not SITE_REPO.is_dir():
        print(f"ERROR: Site directory not found: {SITE_REPO}")
        return 1

    try:
        with Guard(label="website", force_lock=args.force_lock,
                   allow_dirty=args.allow_dirty) as g:
            print("\n[B] Rebuilding daleyvaluations.com from JSON + fresh prices...")
            rc = subprocess.run(
                [sys.executable, str(SITE_REPO / "scripts" / "build_site.py"), "--refresh-prices"],
                cwd=str(SITE_REPO),
            ).returncode
            if rc != 0:
                print("ERROR: build_site.py failed. Nothing uploaded to Drive.")
                return 1

            print("\n[B2] Checking site signals against signals.py + JSON...")
            rc = subprocess.run(
                [sys.executable, str(SCRIPTS_DIR / "check_signals.py"), "--site", str(SITE_REPO)],
                cwd=str(SITE_REPO),
            ).returncode
            if rc != 0:
                print("ERROR: signal check failed. Nothing uploaded to Drive.")
                return 2

            if g.upload(extras=False) != 0:
                print("ERROR: upload to Drive eToro Sync refused or failed - see above.")
                return 3
    except GuardError as e:
        print(f"ERROR: run guard: {e}")
        return 4
    return 0


if __name__ == "__main__":
    sys.exit(main())
