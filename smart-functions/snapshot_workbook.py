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

xl-012 S3 mutation gate: both the snapshot copy and the manifest append use
temp + os.replace (no partial output), the source hash is asserted unchanged
AFTER work (loud failure on mismatch), and `--dry-run` produces the full
would-be-written plan as a structured JSON artifact (optionally `--plan`).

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
    IndexValidationError, SafetyRefusal, assert_source_hash_unchanged,
    assert_writes_confined, atomic_copy_file, atomic_write_bytes,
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


def snapshot_plan(workbook, archive, index_path="absorbed-sheets.json",
                  dry_run=False, plan_path=None):
    """Run all gates and produce the full would-be-written plan."""
    workbook = Path(workbook)
    archive = Path(archive)
    index = load_index_or_refuse(index_path)
    hash_before = sha256_file(workbook)
    work, scratch = copy_then_work(workbook, index)
    try:
        try:
            classify_format(work)  # unsupported or mismatched format refuses
        except SafetyRefusal as exc:
            raise SafetyRefusal(str(exc).replace(str(work), str(workbook)))
        digest = sha256_file(work)
        today = date.today().isoformat()  # metadata timestamp only
        directory = archive / today
        target = directory / snapshot_name(workbook, digest)
        manifest = archive / "manifest.jsonl"
        assert_writes_confined([target, manifest], [workbook])
        if target.exists():
            raise SafetyRefusal(
                "snapshot exists (archive immutable): %s" % target)
        entry = {
            "path": str(target),
            "sha256": digest,
            "snapshot_date": today,
            "source_path": str(workbook),
        }
        line = (json.dumps(entry, sort_keys=True) + "\n").encode("utf-8")
        existing = manifest.read_bytes() if manifest.exists() else b""
        copy_op = atomic_copy_file(
            work, target, source=workbook,
            operation="snapshot_workbook:atomic_copy(temp+os.replace)",
            hash_before=hash_before, dry_run=dry_run)
        manifest_op = atomic_write_bytes(
            manifest, existing + line, source=workbook,
            operation="snapshot_workbook:atomic_manifest_append(temp+os.replace)",
            hash_before=hash_before, dry_run=dry_run)
    finally:
        if scratch is not None:
            shutil.rmtree(scratch, ignore_errors=True)
    assert_source_hash_unchanged(workbook, hash_before)
    plan = {
        "dry_run": dry_run,
        "script": "snapshot_workbook",
        "source": str(workbook),
        "source_sha256": hash_before,
        "archive": str(archive),
        "snapshot_date": today,
        "would_append": entry,
        "manifest_bytes_before": len(existing),
        "manifest_bytes_after": len(existing) + len(line),
        "operations": [copy_op, manifest_op],
        "source_hash_unchanged": True,
    }
    if dry_run and plan_path is not None:
        data = (json.dumps(plan, indent=2, sort_keys=True) + "\n").encode("utf-8")
        artifact = atomic_write_bytes(
            plan_path, data, source=workbook,
            operation="snapshot_workbook:dry_run_plan(temp+os.replace)",
            hash_before=hash_before, log=lambda _msg: None)
        plan["plan_artifact"] = artifact
    return target, entry, plan


def snapshot(workbook, archive, index_path="absorbed-sheets.json",
             dry_run=False, plan_path=None):
    target, entry, plan = snapshot_plan(workbook, archive, index_path,
                                        dry_run=dry_run, plan_path=plan_path)
    return plan if dry_run else (target, entry)


def run(args):
    try:
        result = snapshot(args.workbook, args.archive, args.index,
                          dry_run=args.dry_run, plan_path=args.plan)
    except SafetyRefusal as exc:
        print("snapshot refused: %s" % exc, file=sys.stderr)
        return 1
    if args.dry_run:
        print(json.dumps(result, indent=2, sort_keys=True))
    else:
        target, entry = result
        print("snapshot %s sha256=%s date=%s source=%s"
              % (entry["path"], entry["sha256"][:8], entry["snapshot_date"],
                 entry["source_path"]))
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(prog="snapshot_workbook")
    parser.add_argument("workbook", help="workbook to snapshot")
    parser.add_argument("--archive", default="archive/", help="archive directory (default: archive/)")
    parser.add_argument("--index", default="absorbed-sheets.json",
                        help="index path for lock_state (default: absorbed-sheets.json)")
    parser.add_argument("--dry-run", action="store_true",
                        help="emit full would-be-written plan as structured JSON")
    parser.add_argument("--plan", default=None,
                        help="save the dry-run plan artifact to this path")
    parser.set_defaults(fn=run)
    args = parser.parse_args(argv)
    raise SystemExit(args.fn(args))


if __name__ == "__main__":
    main()
