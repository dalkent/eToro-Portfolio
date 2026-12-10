#!/usr/bin/env python3
"""
run_daily.py
────────────
Daily / hourly runner. Refreshes valuations, regenerates the JSON cache, and
mirrors fresh files to Google Drive eToro Sync so every consumer (website,
tracker, dashboards, Mac) sees up-to-date data.

Steps:
  1. valuation.py            - fetches prices, runs DCF/DDM/EPV for every
                               ticker in the Tickers sheet, writes results to
                               eToro_Master.xlsx Assumptions, saves
                               reports/ftse_report.csv + reports/intl_report.csv.
  2. sync_xlsx_to_vault.py   - exports xlsx -> data/etoro_master.json (atomic
                               write, validated). The JSON is the canonical
                               source of truth for every downstream reader.
  3. sync_portfolio.py       - only with --with-portfolio (the PC's hourly
                               job) and when the eToro API keys are set.
  4. upload                  - run_guard uploads xlsx + json to Google Drive
                               eToro Sync, then mirror_to_drive copies the
                               PC-only extras (bookmarks, dashboard shells).

Both machines (2026-12-10): everything runs inside scripts/run_guard.py -
dirty-code check (--allow-dirty), a run lock in eToro Sync (--force-lock),
copy down from Drive first, and no upload if Drive changed mid-run.
Exit code: 0 ok, 1 a step failed, 2 upload refused, 3 guard stopped the run.
"""

import argparse
import os
import subprocess
import sys
from pathlib import Path
from datetime import datetime

BASE_DIR = Path(__file__).parent
ENV_FILE = BASE_DIR / "etoro.env"
PYTHON   = sys.executable

sys.path.insert(0, str(BASE_DIR / "scripts"))
from run_guard import Guard, GuardError, add_cli_flags  # noqa: E402

def load_env(path: Path):
    """Load key=value pairs from a .env file into os.environ."""
    if not path.exists():
        print(f"WARNING: {path} not found")
        return
    with open(path, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            if "=" in line:
                key, _, value = line.partition("=")
                os.environ.setdefault(key.strip(), value.strip())

def run(script: str):
    print(f"\n[{datetime.now().strftime('%H:%M:%S')}] Running: {script}")
    # On Windows, suppress the child's cmd window when this script is invoked
    # from a hidden VBS / Task Scheduler context. CREATE_NO_WINDOW = 0x08000000.
    kwargs = {"env": os.environ}
    if os.name == "nt":
        kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW
    result = subprocess.run([PYTHON, str(BASE_DIR / "scripts" / script)], **kwargs)
    if result.returncode != 0:
        print(f"WARNING: {script} exited with code {result.returncode}")
    return result.returncode

def main() -> int:
    parser = argparse.ArgumentParser(description="Daily / hourly valuation refresh")
    parser.add_argument("--with-portfolio", action="store_true",
                        help="Also run sync_portfolio.py (eToro API) inside the lock, if keys are set")
    add_cli_flags(parser)
    args = parser.parse_args()

    print(f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] Daily run starting...")
    load_env(ENV_FILE)

    try:
        with Guard(label="run_daily", force_lock=args.force_lock,
                   allow_dirty=args.allow_dirty) as guard:
            # 0) snapshot current xlsx + json BEFORE anything writes (safety net)
            run("backup_xlsx.py")

            # 1) valuations (writes the xlsx)
            failed = run("valuation.py") != 0

            # 2) regenerate JSON from xlsx (atomic write, validated)
            failed |= run("sync_xlsx_to_vault.py") != 0

            # 3) portfolio sync from the eToro API (hourly job only). Was a
            #    separate step in run_hourly_refresh.bat, outside the lock;
            #    moved here so its xlsx changes are uploaded with the rest.
            if args.with_portfolio:
                if os.environ.get("ETORO_PUBLIC_API_KEY") and os.environ.get("ETORO_USER_KEY"):
                    failed |= run("sync_portfolio.py") != 0
                else:
                    print("  Skipping sync_portfolio.py - eToro API keys not set")

            # 4) upload to Google Drive eToro Sync (xlsx, json, extras)
            up = guard.upload()
    except GuardError as e:
        print(f"\n[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] STOPPED: {e}")
        return 3

    rc = up or (1 if failed else 0)
    print(f"\n[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] Daily run complete (exit {rc}).")
    return rc


if __name__ == "__main__":
    sys.exit(main())
