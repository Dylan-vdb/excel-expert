#!/usr/bin/env python3
"""derive_refresh — recompute a derived view into a fresh copy (never the source).

Contract 6: `python smart-functions/derive_refresh.py <source.xlsx>
<view-spec.json> <out.xlsx>`. The derived view named by the view spec is
recomputed INTO the fresh copy via XlsxWriter; the safety core's write guard
asserts `out != source` and the source refuses when it is `.xlsm`/`.xlsb`
(macros stay metadata-only inventory; a derived view never rewrites macro
workbooks). Fails closed: every gate refusal exits non-zero before the fresh
copy is opened, so a refused run leaves `out` untouched.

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
    IndexValidationError, SafetyRefusal, assert_writes_confined,
    classify_format, load_index, open_workbook,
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


def derive(source, spec_path, out, index_path="absorbed-sheets.json"):
    source = Path(source)
    out = Path(out)
    spec = load_view_spec(spec_path)
    index = load_index_or_refuse(index_path)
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
            for sheet_name in spec["sheets"]:
                ws = workbook[sheet_name]
                total = ws.max_column if ws.max_column is not None else 0
                chosen = (spec.get("columns") or {}).get(sheet_name)
                if chosen and max(chosen) >= total:
                    raise SafetyRefusal(
                        "view spec column %d outside sheet %r (%d columns)"
                        % (max(chosen), sheet_name, total))
            import xlsxwriter
            out.parent.mkdir(parents=True, exist_ok=True)
            book = xlsxwriter.Workbook(str(out))
            date_fmt = book.add_format({"num_format": "yyyy-mm-dd"})
            try:
                for sheet_name in spec["sheets"]:
                    ws = workbook[sheet_name]
                    ws_out = book.add_worksheet(sheet_name)
                    cols = kept_columns(workbook, sheet_name, spec)
                    position = {original: out_col for out_col, original in enumerate(cols)}
                    for row, cells in enumerate(ws.iter_rows()):
                        for col, cell in enumerate(cells):
                            if col not in position:
                                continue
                            copy_cell(ws_out, row, position[col], cell, date_fmt)
            finally:
                book.close()
        finally:
            workbook.close()
    finally:
        if scratch is not None:
            shutil.rmtree(scratch, ignore_errors=True)
    return out


def run(args):
    try:
        derive(args.source, args.view_spec, args.out, args.index)
    except SafetyRefusal as exc:
        print("derive_refresh refused: %s" % exc, file=sys.stderr)
        return 1
    print("derived view refreshed into %s" % args.out)
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(prog="derive_refresh")
    parser.add_argument("source", help="source workbook (.xlsx)")
    parser.add_argument("view_spec", help="view-spec.json (schema v1)")
    parser.add_argument("out", help="fresh copy the derived view recomputes into")
    parser.add_argument("--index", default="absorbed-sheets.json",
                        help="index path for lock_state (default: absorbed-sheets.json)")
    parser.set_defaults(fn=run)
    args = parser.parse_args(argv)
    raise SystemExit(args.fn(args))


if __name__ == "__main__":
    main()
