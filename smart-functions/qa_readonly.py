#!/usr/bin/env python3
"""qa_readonly — read-only Q&A over a workbook with provenance receipts (S9 §3).

    python smart-functions/qa_readonly.py <workbook> <question | cellref | range...>

Opens read_only, data_only=False: formulas surface as formulas and cached
values are never the silent default (xl.py:18 landmine not inherited). v1
scope: structural questions, cell/range reads, simple aggregations over a
region. Every answer carries exact provenance (Sheet!A1:D9). Unanswerable
structurally -> says so and points at extract_to_db. No write capability
exists in this script: nothing here opens a workbook for writing or saves.
"""
import argparse
import sys
from pathlib import Path

from common import (SafetyRefusal, cell_ref, open_readonly, provenance,
                    range_ref)
from index_scan import detect_header_row

AGG_OPS = ("sum", "count", "min", "max", "avg")

EXTRACT_POINTER = ("qa_readonly: extract_to_db (smart-functions/extract_to_db.py) "
                   "extracts sheets to sqlite for value-level questions.")


def letters_to_col(letters):
    total = 0
    for ch in letters.upper():
        total = total * 26 + (ord(ch) - 64)
    return total


def col_to_letters(col):
    letters = ""
    c = col
    while c:
        c, rem = divmod(c - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def parse_ref(text):
    """Excel ref -> (row1, col1, row2, col2) 1-based corners, or None."""
    import re
    match = re.fullmatch(r"([A-Za-z]+)(\d+)(?::([A-Za-z]+)(\d+))?", text.strip())
    if not match:
        return None
    col1 = letters_to_col(match.group(1))
    row1 = int(match.group(2))
    if match.group(3) is None:
        return (row1, col1, row1, col1)
    col2 = letters_to_col(match.group(3))
    row2 = int(match.group(4))
    return (min(row1, row2), min(col1, col2), max(row1, row2), max(col1, col2))


def split_sheet_ref(arg):
    if "!" not in arg:
        return None, None
    sheet, ref = arg.rsplit("!", 1)
    return sheet, ref


def find_sheet(wb, sheet):
    for name in wb.sheetnames:
        if name == sheet:
            return wb[name]
    return None


def read_cell(ws, r, c):
    try:
        return ws.cell(row=r, column=c)
    except Exception:
        return None


def cell_line(sheet, cell):
    here = provenance(sheet, cell_ref(cell.row, cell.column))
    if cell.data_type == "f":
        return "%s %s" % (here, cell.value)
    return "%s = %s" % (here, cell.value)


def num(value):
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def cmd_cellref(wb, sheet, ref):
    ws = find_sheet(wb, sheet)
    if ws is None:
        print("qa_readonly: no such sheet %r (have: %s)"
              % (sheet, ", ".join(wb.sheetnames)))
        return
    box = parse_ref(ref)
    if box is None:
        print("qa_readonly: unanswerable structurally: bad cellref %r; use Sheet!A1 or Sheet!A1:B2" % ref)
        print(EXTRACT_POINTER)
        return
    r1, c1, r2, c2 = box
    shown = 0
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = read_cell(ws, r, c)
            if cell is None or cell.value is None:
                continue
            here = provenance(sheet, cell.coordinate)
            if cell.data_type == "f":
                print("%s %s" % (here, cell.value))
            else:
                print("%s = %s" % (here, cell.value))
            shown += 1
    if shown == 0:
        print("%s empty" % provenance(sheet, range_ref(r1, c1, r2, c2)))


def cmd_agg(wb, op, sheet, ref):
    ws = find_sheet(wb, sheet)
    if ws is None:
        print("qa_readonly: no such sheet %r (have: %s)"
              % (sheet, ", ".join(wb.sheetnames)))
        return
    box = parse_ref(ref)
    if box is None:
        print("qa_readonly: unanswerable structurally: bad range %r" % ref)
        print(EXTRACT_POINTER)
        return
    r1, c1, r2, c2 = box
    values = []
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = read_cell(ws, r, c)
            if cell is None or cell.value is None:
                continue
            if cell.data_type == "f" or isinstance(cell.value, bool):
                continue
            if isinstance(cell.value, (int, float)):
                values.append(float(cell.value))
    region = provenance(sheet, range_ref(r1, c1, r2, c2))
    if not values:
        print("qa_readonly: %s over %s no numeric cells" % (op, region))
        return
    if op == "sum":
        result = sum(values)
    elif op == "count":
        result = len(values)
    elif op == "min":
        result = min(values)
    elif op == "max":
        result = max(values)
    else:
        result = sum(values) / len(values)
    print("%s %s = %s" % (op, region, num(result)))


def cmd_sheets(wb):
    for ws in wb.worksheets:
        try:
            used = ws.calculate_dimension()
        except Exception:
            used = range_ref(ws.min_row or 1, ws.min_column or 1,
                             ws.max_row or 1, ws.max_column or 1)
        print("sheet %s used %s receipt %s" % (ws.title, used, provenance(ws.title, used)))


def cmd_headers(wb, sheet):
    ws = find_sheet(wb, sheet)
    if ws is None:
        print("qa_readonly: no such sheet %r (have: %s)"
              % (sheet, ", ".join(wb.sheetnames)))
        return
    row = detect_header_row(ws)
    if row is None:
        print("qa_readonly: no header row detected on sheet %s receipt %s"
              % (sheet, provenance(sheet, "A1")))
        return
    max_col = ws.max_column or 1
    cells = []
    for c in range(1, max_col + 1):
        cell = read_cell(ws, row, c)
        if cell is None or cell.value is None:
            continue
        cells.append(cell)
    print("header row %d on sheet %s receipt %s" % (row, sheet, provenance(sheet, range_ref(row, 1, row, max_col))))
    for cell in cells:
        here = provenance(sheet, cell.coordinate)
        print("  %s = %s" % (here, cell.value))


def cmd_formulas(wb, sheet):
    ws = find_sheet(wb, sheet)
    if ws is None:
        print("qa_readonly: no such sheet %r (have: %s)"
              % (sheet, ", ".join(wb.sheetnames)))
        return
    found = []
    for row in ws.iter_rows():
        for cell in row:
            if cell is None or cell.value is None:
                continue
            if cell.data_type == "f":
                found.append(cell)
    print("formulas %d on sheet %s receipt %s" % (len(found), sheet, provenance(sheet, range_ref(1, 1, ws.max_row or 1, ws.max_column or 1))))
    for cell in found[:50]:
        here = provenance(sheet, cell.coordinate)
        print("  %s %s" % (here, cell.value))


def cmd_defined(wb):
    names = wb.defined_names
    if not len(names):
        print("qa_readonly: no defined names")
        return
    for key in names:
        entry = names[key]
        ref = getattr(entry, "attr_text", None) or ""
        print("defined name %s -> %s" % (key, ref))


def answer(wb, query):
    text = query.strip()
    if text == "sheets":
        cmd_sheets(wb)
        return
    if text == "defined":
        cmd_defined(wb)
        return
    lowered = text.lower()
    if lowered.startswith("headers "):
        cmd_headers(wb, text.split(None, 1)[1].strip())
        return
    if lowered.startswith("formulas "):
        cmd_formulas(wb, text.split(None, 1)[1].strip())
        return
    tokens = text.split(None, 1)
    if tokens and tokens[0].lower() in AGG_OPS and len(tokens) == 2:
        sheet, ref = split_sheet_ref(tokens[1].strip())
        if sheet is not None:
            cmd_agg(wb, tokens[0].lower(), sheet, ref)
            return
    if "!" in text:
        sheet, ref = split_sheet_ref(text)
        if sheet is not None:
            cmd_cellref(wb, sheet, ref)
            return
    if parse_ref(text) is not None and wb.sheetnames:
        cmd_cellref(wb, wb.sheetnames[0], text)
        return
    print("qa_readonly: unanswerable structurally: %r" % text)
    print(EXTRACT_POINTER)


def run(args):
    path = Path(args.workbook)
    try:
        wb = open_readonly(path)
    except SafetyRefusal as exc:
        print("qa_readonly: refused %s (%s)" % (path, exc), file=sys.stderr)
        return 1
    try:
        for query in args.queries:
            answer(wb, query)
    finally:
        wb.close()
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(prog="qa_readonly")
    parser.add_argument("workbook", help="workbook to question (read-only)")
    parser.add_argument("queries", nargs="+", help="question | cellref | range...")
    args = parser.parse_args(argv)
    args.fn = run
    return args.fn(args)


if __name__ == "__main__":
    raise SystemExit(main())
