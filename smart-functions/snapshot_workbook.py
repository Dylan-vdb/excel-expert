#!/usr/bin/env python3
"""snapshot_workbook — point-in-time snapshot into archive/, archive immutable.

Contract 7: `python smart-functions/snapshot_workbook.py <workbook>
[--archive archive/]`. Copies the workbook to
`archive/YYYY-MM-DD/<name>__<sha8>.xlsx` (name sanitized stem, sha8 = first 8
hex of the workbook sha256) and appends one line to `archive/manifest.jsonl`
with the snapshot path, the sha256, the snapshot date and the source path.
Refuses to overwrite an existing snapshot: the archive is immutable, so a
target that already exists exits non-zero before anything is written. The
write guard keeps every write outside the source workbook.

Copy-then-work (AGENTS.md:64): a source whose index `lock_state` is locked or
cloud_sync is copied to scratch before the byte read, the sha256 read and the
archive copy; the original is never the direct open target, and an unreadable
index fails closed.
"""
import argparse
import json
import os
import re
import shutil
import sys
import tempfile
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    IndexValidationError, SafetyRefusal, assert_writes_confined,
    classify_format, load_index, sha256_file,
)

NAME_SAFE = re.compile(r"[^A-Za-z0-9._-]+")


def snapshot_name(workbook, digest):
    stem = Path(workbook).stem
    name = NAME_SAFE.sub("_", stem).strip("._-") or "workbook"
    return "%s__%s.xlsx" % (name, digest[:8])


def lock_states(source, index):
    wanted = str(Path(source).resolve())
    return [sheet.get("lock_state")
            for sheet in index.get("sheets") or []
            if sheet.get("path") == wanted]


def copy_then_work(source, index):
    source = Path(source)
    states = lock_states(source, index)
    if not any(state in ("locked", "cloud_sync") for state in states):
        return source, None
    scratch_dir = Path(tempfile.mkdtemp(prefix="copy-then-work-"))
    scratch = scratch_dir / source.name
    try:
        shutil.copyfile(str(source), str(scratch))
    except OSError as exc:
        shutil.rmtree(scratch_dir, ignore_errors=True)
        raise SafetyRefusal("copy-then-work failed for %s (%s)" % (source, exc))
    return scratch, scratch_dir


def load_index_or_refuse(path):
    try:
        return load_index(path)
    except IndexValidationError as exc:
        raise SafetyRefusal("index unreadable: %s (%s)" % (path, exc))


def snapshot(workbook, archive, index_path="absorbed-sheets.json"):
    workbook = Path(workbook)
    archive = Path(archive)
    index = load_index_or_refuse(index_path)
    work, scratch = copy_then_work(workbook, index)
    try:
        try:
            classify_format(work)  # unsupported or mismatched format refuses
        except SafetyRefusal as exc:
            raise SafetyRefusal(str(exc).replace(str(work), str(workbook)))
        digest = sha256_file(work)
        today = date.today().isoformat()
        directory = archive / today
        target = directory / snapshot_name(workbook, digest)
        manifest = archive / "manifest.jsonl"
        assert_writes_confined([target, manifest], [workbook])
        if target.exists():
            raise SafetyRefusal(
                "snapshot exists (archive immutable): %s" % target)
        directory.mkdir(parents=True, exist_ok=True)
        tmp = target.with_name(target.name + ".snapshot-tmp")
        if tmp.exists():
            tmp.unlink()
        shutil.copyfile(str(work), str(tmp))
        os.replace(str(tmp), str(target))
        entry = {
            "path": str(target),
            "sha256": digest,
            "snapshot_date": today,
            "source_path": str(workbook),
        }
        archive.mkdir(parents=True, exist_ok=True)
        with manifest.open("a", encoding="utf-8") as handle:
            handle.write(json.dumps(entry, sort_keys=True) + "\n")
            handle.flush()
            os.fsync(handle.fileno())
        return target, entry
    finally:
        if scratch is not None:
            shutil.rmtree(scratch, ignore_errors=True)


def run(args):
    try:
        target, entry = snapshot(args.workbook, args.archive, args.index)
    except SafetyRefusal as exc:
        print("snapshot refused: %s" % exc, file=sys.stderr)
        return 1
    print("snapshot %s sha256=%s date=%s source=%s"
          % (entry["path"], entry["sha256"][:8], entry["snapshot_date"], entry["source_path"]))
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(prog="snapshot_workbook")
    parser.add_argument("workbook", help="workbook to snapshot")
    parser.add_argument("--archive", default="archive/", help="archive directory (default: archive/)")
    parser.add_argument("--index", default="absorbed-sheets.json",
                        help="index path for lock_state (default: absorbed-sheets.json)")
    parser.set_defaults(fn=run)
    args = parser.parse_args(argv)
    raise SystemExit(args.fn(args))


if __name__ == "__main__":
    main()
