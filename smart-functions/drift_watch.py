#!/usr/bin/env python3
"""drift_watch — re-hash index entries and propagate staleness (S9 §2).

    python smart-functions/drift_watch.py [paths...] [--strict]

Default watch set: every index entry. Re-hash + mtime -> unchanged / changed /
moved / missing per entry. Any changed/missing/drifted node marks everything
reachable via its feeds[] as stale_upstream. Prints a report table; --strict
exits 2 on any drift (the report is the artifact otherwise); empty index ->
empty report exit 0. Index staleness writes go through common's atomic
validated writer.
"""
import argparse
import datetime as dt
import os
import sys
from pathlib import Path

from common import (assert_writes_confined, load_index, save_index,
                    sha256_file)

DRIFT_STATUSES = ("changed", "moved", "missing")


def entry_path(entry):
    return Path(entry.get("path") or "")


def watch_status(entry):
    """(status, detail) for one index entry: unchanged/changed/moved/missing."""
    path = entry_path(entry)
    stored = entry.get("sha256") or ""
    if not path.is_file():
        twin = locate_moved(path, stored)
        if twin:
            return "moved", "found at %s" % twin
        return "missing", "path absent"
    digest = sha256_file(path)
    mtime = dt.datetime.fromtimestamp(path.stat().st_mtime).isoformat(timespec="seconds")
    if stored and digest != stored:
        return "changed", "sha256 differs mtime %s" % mtime
    if not stored:
        return "changed", "no stored sha256 mtime %s" % mtime
    return "unchanged", "mtime %s" % mtime


def locate_moved(path, stored_sha):
    """Same-content twin in the same directory -> moved (rename), else None."""
    if not stored_sha:
        return None
    parent = path.parent
    try:
        candidates = sorted(p for p in parent.iterdir() if p.is_file())
    except OSError:
        return None
    for candidate in candidates:
        if candidate.resolve() == Path(path).resolve():
            continue
        try:
            if sha256_file(candidate) == stored_sha:
                return str(candidate)
        except OSError:
            continue
    return None


def propagate(sheets_by_id, drifted_ids):
    """BFS over feeds[] from every drifted node -> stale_upstream ids."""
    stale = set()
    queue = list(drifted_ids)
    seen = set(queue)
    while queue:
        current = queue.pop(0)
        entry = sheets_by_id.get(current)
        if entry is None:
            continue
        for downstream in entry.get("feeds") or []:
            if downstream in seen:
                continue
            seen.add(downstream)
            stale.add(downstream)
            queue.append(downstream)
    return stale


def run(args):
    index_path = Path("absorbed-sheets.json")
    try:
        data = load_index(index_path)
    except Exception as exc:
        print("drift_watch: index error %s (%s)" % (index_path, exc), file=sys.stderr)
        return 1
    sheets = [s for s in data.get("sheets", []) if isinstance(s, dict)]
    by_id = {s.get("id"): s for s in sheets if isinstance(s.get("id"), str)}
    selected = sheets
    if args.paths:
        wanted = [Path(p).resolve() for p in args.paths]
        selected = []
        for entry in sheets:
            if entry.get("path") and entry_path(entry).resolve() in wanted:
                selected.append(entry)
        all_paths = [entry_path(e).resolve() for e in sheets if entry.get("path")]
        unmatched = [str(p) for p in wanted if p not in all_paths]
        for path in unmatched:
            print("drift_watch: not in index: %s" % path)
    if not sheets:
        print("drift_watch: empty index")
        save_index(index_path, data)
        return 0
    print("%-24s %-10s %-40s %s" % ("ID", "STATUS", "PATH", "DETAIL"))
    statuses = {}
    drifted = []
    for entry in selected:
        entry_id = entry.get("id") or "?"
        path = entry_path(entry)
        status, detail = watch_status(entry)
        statuses[entry_id] = status
        if status in DRIFT_STATUSES:
            drifted.append(entry_id)
        print("%-24s %-10s %-40s %s" % (entry_id[:24], status, str(path)[:40], detail[:120]))
    stale = propagate(by_id, drifted)
    writes = []
    for entry in sheets:
        entry_id = entry.get("id")
        if entry_id not in statuses and entry_id not in stale:
            continue
        if entry_id in statuses:
            status = statuses[entry_id]
            if status == "unchanged":
                entry["staleness_status"] = "fresh"
            elif status in ("changed", "moved"):
                entry["staleness_status"] = "drifted"
            elif status == "missing":
                entry["staleness_status"] = "missing"
        if entry_id in stale:
            if entry.get("staleness_status") not in ("missing",):
                entry["staleness_status"] = "stale_upstream"
                writes.append(entry_id)
    if stale:
        print("staleness: marked %d reachable stale_upstream via feeds[]" % len(writes))
    originals = [entry_path(e) for e in selected if entry_path(e).is_file()]
    assert_writes_confined([str(index_path.resolve())], originals)
    save_index(index_path, data)
    drift = [e for e in selected if statuses.get(e.get("id")) not in (None, "unchanged")]
    if args.strict and (drift or stale):
        print("drift_watch: --strict exit 2 on drift", file=sys.stderr)
        return 2
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(prog="drift_watch")
    parser.add_argument("paths", nargs="*", help="watch only these paths (default: every index entry)")
    parser.add_argument("--strict", action="store_true", help="exit 2 on any drift")
    args = parser.parse_args(argv)
    args.fn = run
    return args.fn(args)


if __name__ == "__main__":
    raise SystemExit(main())
