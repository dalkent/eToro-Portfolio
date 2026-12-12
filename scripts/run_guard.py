#!/usr/bin/env python3
"""
run_guard.py
────────────
Keeps the PC and the Mac from trampling each other's data. Code travels by
GitHub; data travels by the Google Drive "eToro Sync" folder. Either machine
can run the pipeline, but only one at a time.

Used by run_all.py and run_daily.py (stdlib only):

    from run_guard import Guard, GuardError
    with Guard(label="run_all") as g:      # dirty check, lock, copy down
        ... run valuation etc ...
        rc = g.upload()                     # refuses if Drive changed mid-run
    # lock released on exit, even after an error

What it does
  1. Dirty check: refuses to run if the pipeline's code has uncommitted
     changes (git status --porcelain), unless allow_dirty. No git -> warn only.
  2. Lock: writes SYNC_DIR/_run.lock (machine, pid, start time UTC). A lock
     younger than LOCK_STALE_MIN stops the run, naming the machine that holds
     it. An older one also stops the run: delete it by hand or pass
     --force-lock. Never overridden automatically.
  3. Copy down: SYNC_FILES that exist in SYNC_DIR are brought into data/.
     Drive wins, except when only the local copy changed since the last
     guarded sync (e.g. an unattended script wrote it); then local is kept
     and uploaded at the end. Whenever a local copy that differs from Drive
     is overwritten, it is first saved to data/conflicts/. Nothing is lost.
  4. Upload: re-checks the Drive copies. If any changed since copy down
     (the other machine wrote them), nothing is uploaded, our JSON is saved
     as data/etoro_master.<host>.json and upload() returns non-zero.
     Otherwise changed files go up via a temp name + os.replace, then the
     PC-only extras (bookmarks, dashboard shells) via mirror_to_drive.

Sync state (hashes of the last synced copies) is kept in data/.sync_state.json,
keyed by SYNC_DIR so a sandbox run never confuses the real one.

CLI (for checking by hand):
    python scripts/run_guard.py status        # show lock + file comparison
    python scripts/run_guard.py unlock        # delete the lock (asks first)
"""
from __future__ import annotations

import hashlib
import json
import os
import platform
import shutil
import subprocess
import sys
import uuid
from datetime import datetime, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from paths import REPO_DIR, SYNC_DIR, DATA_DIR  # noqa: E402

# Files that live in data/ and are shared through Drive eToro Sync.
# public_signal_log.csv is written by the site build (daleyvaluations-site
# scripts/build_site.py), which website.command / website.bat run inside the
# guard via scripts/build_site_guarded.py (2026-12-12).
SYNC_FILES = [
    "eToro_Master.xlsx",
    "etoro_master.json",
    "combined_portfolio.json",
    "under_offer.json",
    "public_signal_log.csv",
]

# Append-style logs: when both copies changed, merge them instead of letting
# Drive win (see merge_signal_log). Rows are kept per date from whichever copy
# built that date last.
MERGE_FILES = {"public_signal_log.csv"}

LOCK_NAME      = "_run.lock"
LOCK_STALE_MIN = 30
STATE_FILE     = DATA_DIR / ".sync_state.json"
CONFLICT_DIR   = DATA_DIR / "conflicts"

# Code whose uncommitted edits would make the two machines value differently.
GUARDED_CODE = [
    "scripts/valuation.py",
    "scripts/signals.py",
    "scripts/generate_*.py",
    "scripts/build_site.py",
    "scripts/run_guard.py",
    "scripts/build_site_guarded.py",
    "run_all.py",
    "run_daily.py",
]


class GuardError(RuntimeError):
    """Raised when the run must not go ahead. The message says why."""


def machine_name() -> str:
    return os.environ.get("ETORO_MACHINE") or platform.node().split(".")[0] or "unknown"


def _now() -> datetime:
    return datetime.now(timezone.utc)


def _sha256(p: Path) -> str | None:
    if not p.exists():
        return None
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _stat(p: Path):
    """(mtime_ns, size, sha256) or None if missing."""
    if not p.exists():
        return None
    st = p.stat()
    return (st.st_mtime_ns, st.st_size, _sha256(p))


# ── dirty check ───────────────────────────────────────────────────────────────
def dirty_files() -> list[str] | None:
    """Uncommitted changes to guarded code, or None if git is unavailable."""
    try:
        r = subprocess.run(
            ["git", "status", "--porcelain", "--", *GUARDED_CODE],
            cwd=str(REPO_DIR), capture_output=True, text=True, timeout=30,
        )
    except (OSError, subprocess.SubprocessError):
        return None
    if r.returncode != 0:
        return None
    return [ln[3:] for ln in r.stdout.splitlines() if ln.strip()]


def check_clean(allow_dirty: bool = False) -> None:
    files = dirty_files()
    if files is None:
        print("  WARNING: git not available - cannot check for uncommitted code changes")
        return
    if not files:
        return
    msg = "Uncommitted changes to pipeline code:\n    " + "\n    ".join(files)
    if allow_dirty:
        print(f"  WARNING: {msg}\n  Continuing because --allow-dirty was passed.")
        return
    raise GuardError(
        msg + "\n  Commit (and push) them first so both machines run the same code,"
              "\n  or pass --allow-dirty to run anyway."
    )


# ── lock ──────────────────────────────────────────────────────────────────────
def lock_path() -> Path:
    return SYNC_DIR / LOCK_NAME


def read_lock() -> dict | None:
    p = lock_path()
    if not p.exists():
        return None
    try:
        info = json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        info = {}
    try:
        started = datetime.fromisoformat(info["started_utc"])
    except Exception:
        started = datetime.fromtimestamp(p.stat().st_mtime, timezone.utc)
    info["_age_min"] = (_now() - started).total_seconds() / 60
    return info


def acquire_lock(label: str = "", force: bool = False) -> dict:
    SYNC_DIR.mkdir(parents=True, exist_ok=True)
    held = read_lock()
    if held is not None:
        who = f"{held.get('machine', '?')} (pid {held.get('pid', '?')}, {held.get('label', '')})"
        age = held["_age_min"]
        if not force:
            if age < LOCK_STALE_MIN:
                raise GuardError(
                    f"Another run is in progress on {who}, started {age:.0f} min ago.\n"
                    f"  Lock: {lock_path()}\n  Wait for it to finish, then try again."
                )
            raise GuardError(
                f"Found a lock from {who}, {age:.0f} min old (stale after {LOCK_STALE_MIN} min).\n"
                f"  If no run is going on there, delete {lock_path()}\n"
                f"  or rerun with --force-lock."
            )
        print(f"  WARNING: --force-lock: replacing lock held by {who}, {age:.0f} min old")
    info = {
        "machine": machine_name(),
        "pid": os.getpid(),
        "label": label,
        "started_utc": _now().isoformat(timespec="seconds"),
        "token": uuid.uuid4().hex,
    }
    tmp = SYNC_DIR / f".{LOCK_NAME}.{info['token']}.tmp"
    tmp.write_text(json.dumps(info, indent=1), encoding="utf-8")
    os.replace(tmp, lock_path())
    print(f"  Lock taken: {lock_path()}  ({info['machine']})")
    return info


def release_lock(info: dict | None) -> None:
    if not info:
        return
    held = read_lock()
    if held is None:
        return
    if held.get("token") != info.get("token"):
        print(f"  WARNING: lock now belongs to {held.get('machine')} - left in place")
        return
    try:
        lock_path().unlink()
        print("  Lock released.")
    except OSError as e:
        print(f"  WARNING: could not remove lock {lock_path()}: {e}")


# ── sync state ────────────────────────────────────────────────────────────────
def _load_state() -> dict:
    try:
        allst = json.loads(STATE_FILE.read_text(encoding="utf-8"))
    except Exception:
        allst = {}
    return allst.get(str(SYNC_DIR), {})


def _save_state(state: dict) -> None:
    try:
        allst = json.loads(STATE_FILE.read_text(encoding="utf-8"))
    except Exception:
        allst = {}
    allst[str(SYNC_DIR)] = state
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    tmp = STATE_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(allst, indent=1), encoding="utf-8")
    os.replace(tmp, STATE_FILE)


def _save_conflict(p: Path, why: str) -> Path:
    CONFLICT_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y-%m-%d-%H%M%S")
    dest = CONFLICT_DIR / f"{p.stem}.{machine_name()}.{stamp}{p.suffix}"
    shutil.copy2(p, dest)
    print(f"    saved local copy ({why}) -> {dest.relative_to(REPO_DIR)}")
    return dest


def merge_signal_log(local: Path, drive: Path) -> int:
    """Merge the Drive copy of a per-date CSV log into the local copy, in place.

    The site build rewrites all rows for today on every build, so each date's
    rows belong together. For each date, the rows come from whichever copy has
    the later built_at for that date (ties go to Drive). Dates in only one copy
    are kept. Returns the number of rows written."""
    import csv

    def read(p: Path):
        with open(p, encoding="utf-8", newline="") as f:
            r = csv.DictReader(f)
            return list(r.fieldnames or []), list(r)

    lf, lrows = read(local)
    df, drows = read(drive)
    fields = df or lf
    for c in lf:
        if c not in fields:
            fields.append(c)

    def by_date(rows):
        out: dict[str, list] = {}
        for row in rows:
            out.setdefault(row.get("date", ""), []).append(row)
        return out

    ld, dd = by_date(lrows), by_date(drows)
    merged = []
    for date in sorted(set(ld) | set(dd)):
        lr, dr = ld.get(date), dd.get(date)
        if lr and dr:
            lb = max(r.get("built_at", "") for r in lr)
            db = max(r.get("built_at", "") for r in dr)
            merged.extend(lr if lb > db else dr)
        else:
            merged.extend(lr or dr)
    tmp = local.with_suffix(".merge.tmp")
    with open(tmp, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fields, extrasaction="ignore")
        w.writeheader()
        w.writerows(merged)
    os.replace(tmp, local)
    return len(merged)


# ── copy down / upload ────────────────────────────────────────────────────────
def copy_down() -> dict:
    """Bring Drive copies into data/. Returns the Drive stats seen (for upload)."""
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    state = _load_state()
    seen = {}
    print(f"  Copy down from {SYNC_DIR}")
    for fname in SYNC_FILES:
        src, dst = SYNC_DIR / fname, DATA_DIR / fname
        s = _stat(src)
        seen[fname] = s
        if s is None:
            print(f"    {fname}: not on Drive - keeping local")
            continue
        drive_h = s[2]
        local_h = _sha256(dst)
        last = state.get(fname)
        if local_h == drive_h:
            print(f"    {fname}: same as Drive")
        elif local_h is None or local_h == last:
            shutil.copy2(src, dst)
            print(f"    {fname}: copied from Drive")
        elif last is not None and drive_h == last:
            print(f"    {fname}: local changed since last sync, Drive did not - keeping local")
            continue  # state stays at `last`; upload will push the local copy
        else:
            why = "no sync record" if last is None else "both changed"
            _save_conflict(dst, why)
            if fname in MERGE_FILES:
                try:
                    n = merge_signal_log(dst, src)
                    print(f"    {fname}: merged with Drive ({why}), {n} rows - uploads at the end")
                    state[fname] = drive_h  # local now differs, so upload pushes the merge
                    continue
                except Exception as e:
                    print(f"    {fname}: merge failed ({e}) - taking Drive copy")
            shutil.copy2(src, dst)
            print(f"    {fname}: copied from Drive ({why})")
        state[fname] = drive_h
    _save_state(state)
    return seen


def drive_changed(seen: dict) -> list[str]:
    return [f for f in SYNC_FILES if _stat(SYNC_DIR / f) != seen.get(f)]


def check_and_upload(seen: dict, extras: bool = True) -> int:
    """Upload changed SYNC_FILES unless Drive moved underneath us. 0 = ok."""
    changed = drive_changed(seen)
    if changed:
        host = machine_name()
        keep = DATA_DIR / f"etoro_master.{host}.json"
        src = DATA_DIR / "etoro_master.json"
        if src.exists():
            shutil.copy2(src, keep)
        print(
            "  ERROR: Drive eToro Sync changed during this run: " + ", ".join(changed) +
            "\n  (another machine wrote it). Nothing uploaded."
            f"\n  This run's JSON is kept as {keep.relative_to(REPO_DIR)}."
            "\n  Rerun to start again from the Drive copy."
        )
        return 2
    state = _load_state()
    fail = 0
    print(f"  Upload to {SYNC_DIR}")
    for fname in SYNC_FILES:
        src, dst = DATA_DIR / fname, SYNC_DIR / fname
        h = _sha256(src)
        if h is None:
            continue
        if h == (seen.get(fname) or (None, None, None))[2]:
            print(f"    {fname}: unchanged")
            state[fname] = h
            continue
        tmp = SYNC_DIR / f".{fname}.{machine_name()}.tmp"
        try:
            shutil.copy2(src, tmp)
            os.replace(tmp, dst)
            state[fname] = h
            print(f"    {fname}: uploaded")
        except Exception as e:
            fail += 1
            print(f"    FAIL {fname}: {e}")
            try:
                tmp.unlink()
            except OSError:
                pass
    _save_state(state)
    if extras:
        try:
            import mirror_to_drive  # PC-only extras (bookmarks, HTML shells)
            if mirror_to_drive.mirror_extras(quiet=False) < 0:
                fail += 1
        except Exception as e:
            print(f"  WARNING: extras mirror failed - {e}")
    return 1 if fail else 0


# ── context manager ───────────────────────────────────────────────────────────
class Guard:
    def __init__(self, label: str = "", force_lock: bool = False,
                 allow_dirty: bool = False):
        self.label = label
        self.force_lock = force_lock
        self.allow_dirty = allow_dirty
        self.lock = None
        self.seen: dict = {}

    def __enter__(self) -> "Guard":
        print(f"\n[{datetime.now().strftime('%H:%M:%S')}] Run guard ({machine_name()})")
        check_clean(self.allow_dirty)
        self.lock = acquire_lock(self.label, self.force_lock)
        try:
            self.seen = copy_down()
        except BaseException:
            release_lock(self.lock)
            self.lock = None
            raise
        return self

    def upload(self, extras: bool = True) -> int:
        print(f"\n[{datetime.now().strftime('%H:%M:%S')}] Uploading to Google Drive eToro Sync ...")
        return check_and_upload(self.seen, extras=extras)

    def __exit__(self, *exc) -> bool:
        release_lock(self.lock)
        self.lock = None
        return False


def add_cli_flags(parser) -> None:
    parser.add_argument("--force-lock", action="store_true",
                        help="Replace an existing eToro Sync run lock (only if no run is going on)")
    parser.add_argument("--allow-dirty", action="store_true",
                        help="Run even if pipeline code has uncommitted changes")


def _status() -> int:
    print(f"machine  {machine_name()}\nSYNC_DIR {SYNC_DIR}\nDATA_DIR {DATA_DIR}")
    held = read_lock()
    print("lock     " + ("none" if held is None else
          f"{held.get('machine')} pid {held.get('pid')} {held.get('label')} "
          f"started {held.get('started_utc')} ({held['_age_min']:.0f} min ago)"))
    state = _load_state()
    for f in SYNC_FILES:
        d, l = _sha256(SYNC_DIR / f), _sha256(DATA_DIR / f)
        rel = "missing on Drive" if d is None else "same" if d == l else "differs"
        print(f"  {f:<26} {rel}{'' if state.get(f) else '  (no sync record)'}")
    dirty = dirty_files()
    print("dirty    " + ("git unavailable" if dirty is None else ", ".join(dirty) or "clean"))
    return 0


def _unlock() -> int:
    held = read_lock()
    if held is None:
        print("No lock.")
        return 0
    print(f"Lock held by {held.get('machine')} ({held['_age_min']:.0f} min old).")
    if input("Delete it? Only if no run is going on there. [y/N] ").strip().lower() == "y":
        lock_path().unlink()
        print("Deleted.")
    return 0


if __name__ == "__main__":
    cmd = sys.argv[1] if len(sys.argv) > 1 else "status"
    sys.exit({"status": _status, "unlock": _unlock}.get(cmd, _status)())
