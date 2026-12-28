#!/usr/bin/env python3
"""redact_export — shareable copy: drop popia_restricted, hash identifiers.

Contract 10: `python smart-functions/redact_export.py <workbook> --out
<shareable.xlsx> [--pii-map pii.json]`. Classification comes from the index's
`pii_classification` (read-only; sheet entries classified popia_restricted
have every column dropped) plus an optional per-column map: columns marked
popia_restricted drop, columns marked identifier hash. Identifier hashing
salts with the environment variable EXCEL_REDACT_SALT — the variable NAME
lives in config/README.md, its value only from the environment; unset (or
empty) refuses loudly, never silently. The shareable copy is written via
XlsxWriter; the log names what was dropped or hashed (columns and sheets,
never cell values). Formula cells pass through as formulas: the write path is
deterministic and never evaluates them.

xl-012 S3 mutation gate: output is written atomically (temp + os.replace),
identical inputs produce byte-identical outputs, the source hash is asserted
unchanged AFTER work (loud failure on mismatch), and `--dry-run` emits the
full would-be-written plan as a structured JSON artifact (optionally `--plan`).

Copy-then-work (AGENTS.md:64): a source whose index `lock_state` is locked or
cloud_sync is copied to scratch before the read-only open; the original is
never the direct open target, and an unreadable index fails closed.
"""
import argparse
import hashlib
import json
import os
import shutil
import sys
import tempfile
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    IndexValidationError, PII_TOKENS, SafetyRefusal, assert_source_hash_unchanged,
    assert_writes_confined, atomic_write_bytes, atomic_xlsxwriter,
    classify_format, load_index, open_workbook, sha256_file,
)

MAP_VERSION = 1
DROP = "popia_restricted"
HASH = "identifier"
ACTIONS = {DROP, HASH}


def salt_from_env():
    value = os.environ.get("EXCEL_REDACT_SALT")
    if not value:
        raise SafetyRefusal(
            "EXCEL_REDACT_SALT unset or empty: identifier hashing refuses "
            "loudly, never silently (config/README.md holds the NAME only)")
    return value


def load_pii_map(path):
    if path is None:
        return {}
    path = Path(path)
    try:
        raw = path.read_text(encoding="utf-8")
    except OSError as exc:
        raise SafetyRefusal("pii map unreadable: %s (%s)" % (path, exc))
    try:
        data = json.loads(raw)
    except ValueError as exc:
        raise SafetyRefusal("pii map is not valid JSON: %s (%s)" % (path, exc))
    if not isinstance(data, dict) or data.get("version") != MAP_VERSION:
        raise SafetyRefusal("pii map must be version %d" % MAP_VERSION)
    rules = data.get("columns")
    if rules is None:
        return {}
    if not isinstance(rules, dict):
        raise SafetyRefusal("pii map columns must be an object")
    for key, action in rules.items():
        if action not in ACTIONS:
            raise SafetyRefusal("pii map action for %r must be drop|hash" % key)
    return rules


def sheet_classification(index, workbook):
    workbook = Path(workbook).resolve()
    wanted = str(workbook)
    for sheet in index.get("sheets") or []:
        if sheet.get("path") == wanted:
            return sheet.get("pii_classification")
    return None


def column_actions(sheet_name, headers, rules, classified):
    actions = {}
    for col, header in enumerate(headers):
        if classified == "popia_restricted":
            actions[col] = DROP
            continue
        key = "%s!%s" % (sheet_name, header)
        action = rules.get(key)
        if action is not None:
            actions[col] = action
    return actions


def hash_value(value, salt):
    digest = hashlib.sha256((salt + str(value)).encode("utf-8")).hexdigest()
    return digest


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


def redact(workbook, out, pii_map_path, index_path,
           dry_run=False, plan_path=None, log_out=None):
    workbook = Path(workbook)
    out = Path(out)
    salt = {"value": None}
    rules = load_pii_map(pii_map_path)
    try:
        index = load_index(index_path)
    except IndexValidationError as exc:
        raise SafetyRefusal("index unreadable: %s (%s)" % (index_path, exc))
    hash_before = sha256_file(workbook)
    work, scratch = copy_then_work(workbook, index)
    log = []
    try:
        try:
            token = classify_format(work)
        except SafetyRefusal as exc:
            raise SafetyRefusal(str(exc).replace(str(work), str(workbook)))
        if token != "xlsx":
            raise SafetyRefusal(
                "shareable copies are .xlsx; %s classifies as %s" % (workbook, token))
        assert_writes_confined([out], [workbook])
        classified = sheet_classification(index, workbook)
        wb = open_workbook(work)
        try:
            def build(book):
                date_fmt = book.add_format({"num_format": "yyyy-mm-dd"})
                for sheet_name in wb.sheetnames:
                    ws = wb[sheet_name]
                    headers = []
                    ws_out = book.add_worksheet(sheet_name)
                    rows = list(ws.iter_rows())
                    if rows:
                        headers = ["" if c.value is None else str(c.value)
                                   for c in rows[0]]
                    actions = column_actions(sheet_name, headers, rules, classified)
                    dropped = sorted(col for col, act in actions.items() if act == DROP)
                    hashed = sorted(col for col, act in actions.items() if act == HASH)
                    if hashed and salt["value"] is None:
                        salt["value"] = salt_from_env()
                    for col in dropped:
                        log.append("dropped column %s!%s"
                                   % (sheet_name, headers[col] if col < len(headers) else ""))
                    for col in hashed:
                        log.append("hashed column %s!%s"
                                   % (sheet_name, headers[col] if col < len(headers) else ""))
                    keep = [col for col in range(len(rows[0]) if rows else 0)
                            if col not in dropped]
                    position = {orig: out_col for out_col, orig in enumerate(keep)}
                    for row, cells in enumerate(rows):
                        for col, cell in enumerate(cells):
                            if col not in position:
                                continue
                            out_col = position[col]
                            if col in hashed and row > 0:
                                if cell.value is None:
                                    continue
                                if cell.data_type == "f":
                                    ws_out.write_formula(row, out_col, cell.value)
                                else:
                                    ws_out.write(row, out_col, hash_value(cell.value, salt["value"]))
                                continue
                            copy_cell(ws_out, row, out_col, cell, date_fmt)

            write_plan = atomic_xlsxwriter(
                out, build, source=workbook,
                operation="redact_export:atomic_xlsxwriter(temp+os.replace)",
                hash_before=hash_before, dry_run=dry_run)
        finally:
            wb.close()
    finally:
        if scratch is not None:
            shutil.rmtree(scratch, ignore_errors=True)
    assert_source_hash_unchanged(workbook, hash_before)
    if log_out is not None:
        log_out.extend(log)
    plan = {
        "dry_run": dry_run,
        "script": "redact_export",
        "source": str(workbook),
        "source_sha256": hash_before,
        "pii_map": str(pii_map_path) if pii_map_path is not None else None,
        "out": str(out),
        "actions_log": log,
        "operations": [write_plan],
        "source_hash_unchanged": True,
    }
    if dry_run and plan_path is not None:
        data = (json.dumps(plan, indent=2, sort_keys=True) + "\n").encode("utf-8")
        artifact = atomic_write_bytes(
            plan_path, data, source=workbook,
            operation="redact_export:dry_run_plan(temp+os.replace)",
            hash_before=hash_before, log=lambda _msg: None)
        plan["plan_artifact"] = artifact
    return plan if dry_run else out


def copy_cell(ws_out, row, col, cell, date_fmt):
    value = cell.value
    if value is None:
        return
    if cell.data_type == "f":
        ws_out.write_formula(row, col, value)
        return
    if isinstance(value, datetime):
        ws_out.write_datetime(row, col, value, date_fmt)
        return
    ws_out.write(row, col, value)


def run(args):
    log_lines = []
    try:
        result = redact(args.workbook, args.out, args.pii_map, args.index,
                        dry_run=args.dry_run, plan_path=args.plan,
                        log_out=log_lines)
    except SafetyRefusal as exc:
        print("redact refused: %s" % exc, file=sys.stderr)
        return 1
    if args.dry_run:
        print(json.dumps(result, indent=2, sort_keys=True))
    else:
        for line in log_lines:
            print("redact: %s" % line)
        print("shareable copy written to %s" % args.out)
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(prog="redact_export")
    parser.add_argument("workbook", help="source workbook (.xlsx)")
    parser.add_argument("--out", required=True, help="shareable copy destination")
    parser.add_argument("--pii-map", default=None, help="per-column pii map (json v1)")
    parser.add_argument("--index", default="absorbed-sheets.json",
                        help="index path (default: absorbed-sheets.json)")
    parser.add_argument("--dry-run", action="store_true",
                        help="emit full would-be-written plan as structured JSON")
    parser.add_argument("--plan", default=None,
                        help="save the dry-run plan artifact to this path")
    parser.set_defaults(fn=run)
    args = parser.parse_args(argv)
    raise SystemExit(args.fn(args))


if __name__ == "__main__":
    main()
