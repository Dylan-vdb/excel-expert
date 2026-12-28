#!/usr/bin/env python3
"""derive_refresh — recompute a derived view into a fresh copy (never the source).

Contract 6: `python smart-functions/derive_refresh.py <source.xlsx>
<view-spec.json> <out.xlsx>`. The derived view named by the view spec is
recomputed INTO the fresh copy via XlsxWriter; the safety core's write guard
asserts `out != source` and the source refuses when it is `.xlsm`/`.xlsb`
(macros stay metadata-only inventory; a derived view never rewrites macro
workbooks). Fails closed: every gate refusal exits non-zero before the fresh
copy is opened, so a refused run leaves `out` untouched.

xl-012 S3 mutation gate: output is written atomically (temp + os.replace),
identical inputs produce byte-identical outputs, the source hash is asserted
unchanged AFTER the write (loud failure on mismatch), and `--dry-run` emits
the full would-be-written plan as a structured JSON artifact (optionally saved
with `--plan <path>`).

view-spec.json schema v1:
    {"version": 1, "sheets": ["Income Statement"], "columns": {...}}
- sheets: sheet names carried into the derived view, order preserved.
- columns (optional): {"<sheet>": [0, 1, 4]} — 0-based column indices kept
  for that sheet; absent means every column of the sheet.
Unknown sheets or out-of-range columns refuse; a spec without "version": 1
refuses. Formula cells are written as formulas so the fresh copy recomputes
them on open; cached values are never read by default (common landmine).

Copy-then-work (AGENTS.md:64): a source whose index `lock_state` is locked or
cloud_sync is copied to scratch before any open or read; the original is never
the direct open target, and an unreadable index fails closed.
"""
import argparse
import json
import shutil
import sys
import tempfile
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    IndexValidationError, SafetyRefusal, assert_source_hash_unchanged,
    assert_writes_confined, atomic_write_bytes, atomic_xlsxwriter,
    classify_format, load_index, open_workbook, sha256_file,
)

SPEC_VERSION = 1


def load_view_spec(path):
    path = Path(path)
    try:
        raw = path.read_text(encoding="utf-8")
    except OSError as exc:
        raise SafetyRefusal("view spec unreadable: %s (%s)" % (path, exc))
    try:
        spec = json.loads(raw)
    except ValueError as exc:
        raise SafetyRefusal("view spec is not valid JSON: %s (%s)" % (path, exc))
    if not isinstance(spec, dict) or spec.get("version") != SPEC_VERSION:
        raise SafetyRefusal("view spec must be version %d" % SPEC_VERSION)
    sheets = spec.get("sheets")
    if (not isinstance(sheets, list) or not sheets
            or not all(isinstance(n, str) and n.strip() for n in sheets)):
        raise SafetyRefusal("view spec sheets must be a non-empty list of names")
    columns = spec.get("columns") or {}
    if not isinstance(columns, dict):
        raise SafetyRefusal("view spec columns must be an object")
    for sheet, cols in columns.items():
        if (not isinstance(cols, list) or not cols
                or not all(isinstance(c, int) and not isinstance(c, bool) and c >= 0
                           for c in cols)):
            raise SafetyRefusal(
                "view spec columns for %r must be non-empty 0-based indices" % sheet)
        if len(set(cols)) != len(cols):
            raise SafetyRefusal("view spec columns for %r repeat an index" % sheet)
    return spec


def lock_states(source, index):
    """lock_state tokens of every index entry whose path matches the source."""
    wanted = str(Path(source).resolve())
    return [sheet.get("lock_state")
            for sheet in index.get("sheets") or []
            if sheet.get("path") == wanted]


def copy_then_work(source, index):
    """Scratch copy before open/write when lock_state is locked or cloud_sync.

    Returns (work path, scratch dir or None). A clean source works in place;
    a locked/cloud_sync source is copied to scratch first so the original is
    never the direct open target. Fails closed on copy failure.
    """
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


def kept_columns(workbook, sheet_name, spec):
    ws = workbook[sheet_name]
    total = ws.max_column if ws.max_column is not None else 0
    chosen = (spec.get("columns") or {}).get(sheet_name)
    if chosen is None:
        return list(range(total))
    if chosen and max(chosen) >= total:
        raise SafetyRefusal(
            "view spec column %d outside sheet %r (%d columns)"
            % (max(chosen), sheet_name, total))
    return sorted(chosen)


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


def derive_plan(source, spec_path, out, index_path="absorbed-sheets.json",
                dry_run=False, plan_path=None):
    """Run all gates and produce the write plan (dry_run=True writes no output)."""
    source = Path(source)
    out = Path(out)
    spec = load_view_spec(spec_path)
    index = load_index_or_refuse(index_path)
    hash_before = sha256_file(source)
    work, scratch = copy_then_work(source, index)
    try:
        try:
            token = classify_format(work)
        except SafetyRefusal as exc:
            raise SafetyRefusal(str(exc).replace(str(work), str(source)))
        if token != "xlsx":
            raise SafetyRefusal(
                "derived views recompute .xlsx only; %s classifies as %s "
                "(macros stay inventory)" % (source, token))
        assert_writes_confined([out], [source])
        workbook = open_workbook(work)
        try:
            names = workbook.sheetnames
            missing = [name for name in spec["sheets"] if name not in names]
            if missing:
                raise SafetyRefusal("source has no sheet(s): %s" % ", ".join(missing))
            # fails closed: every spec gate (unknown sheet, out-of-range column)
            # is validated before the fresh copy is opened, so a refused run
            # leaves out untouched
            sheets_plan = []
            for sheet_name in spec["sheets"]:
                ws = workbook[sheet_name]
                total = ws.max_column if ws.max_column is not None else 0
                chosen = (spec.get("columns") or {}).get(sheet_name)
                if chosen and max(chosen) >= total:
                    raise SafetyRefusal(
                        "view spec column %d outside sheet %r (%d columns)"
                        % (max(chosen), sheet_name, total))
                sheets_plan.append({
                    "sheet": sheet_name,
                    "columns": kept_columns(workbook, sheet_name, spec),
                    "rows": ws.max_row or 0,
                })

            def build(book):
                date_fmt = book.add_format({"num_format": "yyyy-mm-dd"})
                for item in sheets_plan:
                    sheet_name = item["sheet"]
                    ws = workbook[sheet_name]
                    ws_out = book.add_worksheet(sheet_name)
                    cols = item["columns"]
                    position = {original: out_col for out_col, original in enumerate(cols)}
                    cells_written = 0
                    formulas_written = 0
                    for row, cells in enumerate(ws.iter_rows()):
                        for col, cell in enumerate(cells):
                            if col not in position:
                                continue
                            copy_cell(ws_out, row, position[col], cell, date_fmt)
                            if cell.value is not None:
                                cells_written += 1
                                if cell.data_type == "f":
                                    formulas_written += 1
                    item["cells_written"] = cells_written
                    item["formulas_written"] = formulas_written

            write_plan = atomic_xlsxwriter(
                out, build, source=source,
                operation="derive_refresh:atomic_xlsxwriter(temp+os.replace)",
                hash_before=hash_before, dry_run=dry_run)
        finally:
            workbook.close()
    finally:
        if scratch is not None:
            shutil.rmtree(scratch, ignore_errors=True)
    assert_source_hash_unchanged(source, hash_before)
    plan = {
        "dry_run": dry_run,
        "script": "derive_refresh",
        "source": str(source),
        "source_sha256": hash_before,
        "view_spec": str(spec_path),
        "sheets": sheets_plan,
        "operations": [write_plan],
        "source_hash_unchanged": True,
    }
    if dry_run and plan_path is not None:
        data = (json.dumps(plan, indent=2, sort_keys=True) + "\n").encode("utf-8")
        artifact = atomic_write_bytes(
            plan_path, data, source=source,
            operation="derive_refresh:dry_run_plan(temp+os.replace)",
            hash_before=hash_before, log=lambda _msg: None)
        plan["plan_artifact"] = artifact
    return plan


def derive(source, spec_path, out, index_path="absorbed-sheets.json",
           dry_run=False, plan_path=None):
    plan = derive_plan(source, spec_path, out, index_path,
                       dry_run=dry_run, plan_path=plan_path)
    return plan if dry_run else Path(out)


def run(args):
    try:
        plan = derive(args.source, args.view_spec, args.out, args.index,
                      dry_run=args.dry_run, plan_path=args.plan)
    except SafetyRefusal as exc:
        print("derive_refresh refused: %s" % exc, file=sys.stderr)
        return 1
    if args.dry_run:
        print(json.dumps(plan, indent=2, sort_keys=True))
    else:
        print("derived view refreshed into %s" % args.out)
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(prog="derive_refresh")
    parser.add_argument("source", help="source workbook (.xlsx)")
    parser.add_argument("view_spec", help="view-spec.json (schema v1)")
    parser.add_argument("out", help="fresh copy the derived view recomputes into")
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
