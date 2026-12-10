#!/usr/bin/env python3
"""
backup_xlsx.py
──────────────
Take a timestamped backup of eToro_Master.xlsx into data/backups/ and prune
with tiered retention: every snapshot from the last HOURLY_HOURS (48h), then
one per day up to RETENTION_DAYS (14d), nothing older. Designed to be called by run_daily.py /
eToro.bat / website.bat --revalue BEFORE valuation.py runs, so if a write
corrupts the file we always have a recent snapshot.

The backup is a straight byte-for-byte copy (shutil.copy2) so it preserves
the original mtime. It's saved under data/backups/ inside the eToro repo
(gitignored by the existing data/ rule).

Usage:
    python scripts/backup_xlsx.py
    python scripts/backup_xlsx.py --retention 30   (override retention days)
    python scripts/backup_xlsx.py --quiet
"""
from __future__ import annotations

import argparse
import re
import shutil
import sys
from datetime import datetime, timedelta
from pathlib import Path

BASE_DIR    = Path(__file__).parent.parent
DATA_DIR    = BASE_DIR / "data"
BACKUP_DIR  = DATA_DIR / "backups"
LIVE_XLSX   = DATA_DIR / "eToro_Master.xlsx"
LIVE_JSON   = DATA_DIR / "etoro_master.json"

RETENTION_DAYS = 14
HOURLY_HOURS   = 48   # keep every hourly snapshot this recent; older -> one per day
BACKUP_PREFIX  = "eToro_Master."
STAMP_RE       = re.compile(r"^(?:eToro_Master|etoro_master)\.(\d{4}-\d{2}-\d{2}-\d{4})\.(?:xlsx|json)$")


def take_backup(quiet: bool = False) -> Path | None:
    """Snapshot the current xlsx into data/backups/. Returns the new backup path
    or None if there was nothing to back up."""
    if not LIVE_XLSX.exists():
        if not quiet:
            print(f"  SKIP backup: {LIVE_XLSX} not found")
        return None
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y-%m-%d-%H%M")
    dest = BACKUP_DIR / f"{BACKUP_PREFIX}{stamp}.xlsx"
    shutil.copy2(str(LIVE_XLSX), str(dest))
    if not quiet:
        size_kb = dest.stat().st_size / 1024
        print(f"  Backed up xlsx -> {dest.name} ({size_kb:.0f} KB)")
    # Also snapshot the JSON if it exists - cheap insurance.
    if LIVE_JSON.exists():
        json_dest = BACKUP_DIR / f"etoro_master.{stamp}.json"
        shutil.copy2(str(LIVE_JSON), str(json_dest))
        if not quiet:
            size_kb = json_dest.stat().st_size / 1024
            print(f"  Backed up json -> {json_dest.name} ({size_kb:.0f} KB)")
    return dest


def _stamp_of(p: Path) -> datetime | None:
    """Parse the YYYY-MM-DD-HHMM stamp out of a backup filename."""
    m = STAMP_RE.match(p.name)
    if not m:
        return None
    try:
        return datetime.strptime(m.group(1), "%Y-%m-%d-%H%M")
    except ValueError:
        return None


def prune_old(retention_days: int, hourly_hours: int = HOURLY_HOURS,
              quiet: bool = False, dry_run: bool = False) -> int:
    """Tiered retention, applied per snapshot stamp so xlsx/json pairs stay together:
      - keep every snapshot from the last `hourly_hours` hours
      - beyond that, keep only the newest snapshot of each calendar day
      - delete anything older than `retention_days`
    Returns count deleted (or that would be deleted, with dry_run)."""
    if not BACKUP_DIR.exists():
        return 0
    now = datetime.now()
    hourly_cutoff = now - timedelta(hours=hourly_hours)
    cutoff = now - timedelta(days=retention_days)

    files: dict[datetime, list[Path]] = {}
    for p in BACKUP_DIR.iterdir():
        if not p.is_file():
            continue
        if not (p.name.startswith(BACKUP_PREFIX) or p.name.startswith("etoro_master.")):
            continue
        stamp = _stamp_of(p)
        if stamp is None:
            continue  # unrecognised name - leave it alone
        files.setdefault(stamp, []).append(p)

    keep: set[datetime] = set()
    newest_per_day: dict = {}
    for stamp in files:
        if stamp < cutoff:
            continue
        if stamp >= hourly_cutoff:
            keep.add(stamp)
        else:
            day = stamp.date()
            if day not in newest_per_day or stamp > newest_per_day[day]:
                newest_per_day[day] = stamp
    keep.update(newest_per_day.values())

    deleted = 0
    for stamp, paths in files.items():
        if stamp in keep:
            continue
        for p in paths:
            if dry_run:
                deleted += 1
                continue
            try:
                p.unlink()
                deleted += 1
                if not quiet:
                    print(f"  Pruned old backup: {p.name}")
            except OSError as e:
                print(f"  WARN: could not prune {p.name}: {e}", file=sys.stderr)
    return deleted


def main() -> int:
    parser = argparse.ArgumentParser(description="Backup eToro_Master.xlsx + etoro_master.json with rolling retention.")
    parser.add_argument("--retention", type=int, default=RETENTION_DAYS,
                        help=f"Days to keep backups (default: {RETENTION_DAYS})")
    parser.add_argument("--hourly-hours", type=int, default=HOURLY_HOURS,
                        help=f"Keep every snapshot this many hours back (default: {HOURLY_HOURS})")
    parser.add_argument("--dry-run", action="store_true",
                        help="Report what would be pruned without deleting or backing up.")
    parser.add_argument("--quiet", action="store_true", help="Only print on action.")
    args = parser.parse_args()

    if args.dry_run:
        n = prune_old(args.retention, args.hourly_hours, quiet=True, dry_run=True)
        print(f"backup_xlsx --dry-run: would prune {n} file(s)")
        return 0
    backup = take_backup(quiet=args.quiet)
    deleted = prune_old(args.retention, args.hourly_hours, quiet=args.quiet)
    if not args.quiet:
        print(f"backup_xlsx: backup={'yes' if backup else 'no'} pruned={deleted}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
