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
"""
import argparse
import json
import sys
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    SafetyRefusal, assert_writes_confined, classify_format, open_workbook,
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


def derive(source, spec_path, out):
    source = Path(source)
    out = Path(out)
    spec = load_view_spec(spec_path)
    token = classify_format(source)
    if token != "xslx":
        raise SafetyRefusal(
            "derived views recompute .xslx only; %s classifies as %s "
            "(macros stay inventory)" % (source, token))
    assert_writes_confined([out], [source])
    workbook = open_workbook(source)
    try:
        names = workbook.sheetnames
        missing = [name for name in spec["sheets"] if name not in names]
        if missing:
            raise SafetyRefusal("source has no sheet(s): %s" % ", ".join(missing))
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
    return out


def main(argv=None):
    parser = argparse.ArgumentParser(prog="derive_refresh")
    parser.add_argument("source", help="source workbook (.xslx)")
    parser.add_argument("view_spec", help="view-spec.json (schema v1)")
    parser.add_argument("out", help="fresh copy the derived view recomputes into")
    args = parser.parse_args(argv)
    try:
        derive(args.source, args.view_spec, args.out)
    except SafetyRefusal as exc:
        print("derive_refresh refused: %s" % exc, file=sys.stderr)
        return 1
    print("derived view refreshed into %s" % args.out)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
