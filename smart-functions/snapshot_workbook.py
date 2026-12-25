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
"""
import argparse
import hashlib
import json
import os
import re
import shutil
import sys
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import SafetyRefusal, assert_writes_confined, classify_format, sha256_file  # noqa: E402

NAME_SAFE = re.compile(r"[^A-Za-z0-9._-]+")


def snapshot_name(workbook, digest):
    stem = Path(workbook).stem
    name = NAME_SAFE.sub("_", stem).strip("._-") or "workbook"
    return "%s__%s.xlsx" % (name, digest[:8])


def snapshot(workbook, archive):
    workbook = Path(workbook)
    archive = Path(archive)
    classify_format(workbook)  # unsupported or mismatched format refuses
    digest = sha256_file(workbook)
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
    shutil.copyfile(str(workbook), str(tmp))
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


def main(argv=None):
    parser = argparse.ArgumentParser(prog="snapshot_workbook")
    parser.add_argument("workbook", help="workbook to snapshot")
    parser.add_argument("--archive", default="archive/", help="archive directory (default: archive/)")
    args = parser.parse_args(argv)
    try:
        target, entry = snapshot(args.workbook, args.archive)
    except SafetyRefusal as exc:
        print("snapshot refused: %s" % exc, file=sys.stderr)
        return 1
    print("snapshot %s sha256=%s date=%s source=%s"
          % (entry["path"], entry["sha256"][:8], entry["snapshot_date"], entry["source_path"]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
