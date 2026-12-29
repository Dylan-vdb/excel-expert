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
import io
import json
import sys
from contextlib import redirect_stdout
from pathlib import Path

from common import (NBSP, SafetyRefusal, cell_ref, coerce_evidence, evidence_object,
                    open_readonly, provenance, range_ref)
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


def _record(records, text, evidence):
    if records is not None:
        records.append({"answer": text, "evidence": evidence})


def cell_line(sheet, cell):
    here = provenance(sheet, cell_ref(cell.row, cell.column))
    if cell.data_type == "f":
        return "%s %s" % (here, cell.value)
    return "%s = %s" % (here, cell.value)


def num(value):
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def cmd_cellref(wb, sheet, ref, records=None):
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
                text = "%s %s" % (here, cell.value)
                ev = evidence_object(source_cell=here, check_passed=True)
            else:
                text = "%s = %s" % (here, cell.value)
                _stored, ev = coerce_evidence(cell.value, here)
            print(text)
            _record(records, text, ev)
            shown += 1
    if shown == 0:
        text = "%s empty" % provenance(sheet, range_ref(r1, c1, r2, c2))
        print(text)
        _record(records, text, evidence_object(
            source_cell=provenance(sheet, range_ref(r1, c1, r2, c2)),
            check_passed=True))


def cmd_agg(wb, op, sheet, ref, records=None):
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
    skipped_text = []
    quarantined = []
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = read_cell(ws, r, c)
            if cell is None or cell.value is None:
                continue
            if cell.data_type == "f" or isinstance(cell.value, bool):
                continue
            if isinstance(cell.value, str):
                # NBSP-formatted numeric -> quarantine, never silently drop
                raw = cell.value
                if raw.strip() and NBSP in raw:
                    quarantined.append((cell.coordinate, raw))
                else:
                    skipped_text.append(cell.coordinate)
                continue
            if isinstance(cell.value, (int, float)):
                values.append(float(cell.value))
    region = provenance(sheet, range_ref(r1, c1, r2, c2))
    for coord in skipped_text:
        print("qa_readonly: skipped text cell %s" % provenance(sheet, coord))
    for coord, raw in quarantined:
        print("qa_readonly: quarantined NBSP numeric %s = %r" % (provenance(sheet, coord), raw))
    if not values and not quarantined and not skipped_text:
        text = "qa_readonly: %s over %s no numeric cells" % (op, region)
        print(text)
        _record(records, text, evidence_object(
            source_cell=region, check_passed=False))
        return
    if not values:
        text = "qa_readonly: %s over %s no computable numeric cells" % (op, region)
        print(text)
        _record(records, text, evidence_object(
            source_cell=region, check_passed=False))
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
    text = "%s %s = %s" % (op, region, num(result))
    print(text)
    _record(records, text, evidence_object(
        source_cell=region, check_passed=True))


def cmd_sheets(wb, records=None):
    for ws in wb.worksheets:
        try:
            used = ws.calculate_dimension()
        except Exception:
            used = range_ref(ws.min_row or 1, ws.min_column or 1,
                             ws.max_row or 1, ws.max_column or 1)
        hidden = getattr(ws, "sheet_state", "visible") != "visible"
        protected = bool(getattr(ws, "protection", None) and ws.protection.sheet)
        text = "sheet %s used %s hidden=%s protected=%s receipt %s" % (
            ws.title, used, hidden, protected, provenance(ws.title, used))
        print(text)
        _record(records, text, evidence_object(
            source_cell=provenance(ws.title, used), check_passed=True))


def cmd_headers(wb, sheet, records=None):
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
    text = "header row %d on sheet %s receipt %s" % (row, sheet, provenance(sheet, range_ref(row, 1, row, max_col)))
    print(text)
    _record(records, text, evidence_object(
        source_cell=provenance(sheet, range_ref(row, 1, row, max_col)),
        check_passed=True))
    for cell in cells:
        here = provenance(sheet, cell.coordinate)
        line = "  %s = %s" % (here, cell.value)
        print(line)
        _record(records, line, evidence_object(
            source_cell=here, check_passed=True))


def cmd_formulas(wb, sheet, records=None):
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
    text = "formulas %d on sheet %s receipt %s" % (len(found), sheet, provenance(sheet, range_ref(1, 1, ws.max_row or 1, ws.max_column or 1)))
    print(text)
    _record(records, text, evidence_object(
        source_cell=provenance(sheet, range_ref(1, 1, ws.max_row or 1, ws.max_column or 1)),
        check_passed=True))
    for cell in found[:50]:
        here = provenance(sheet, cell.coordinate)
        line = "  %s %s" % (here, cell.value)
        print(line)
        _record(records, line, evidence_object(
            source_cell=here, check_passed=True))


def cmd_defined(wb, records=None):
    names = wb.defined_names
    try:
        keys = list(names)
    except Exception:
        keys = []
    if not keys:
        text = "qa_readonly: no defined names"
        print(text)
        _record(records, text, evidence_object(check_passed=True))
        return
    for key in keys:
        entry = names[key]
        ref = getattr(entry, "attr_text", None) or ""
        text = "defined name %s -> %s" % (key, ref)
        print(text)
        _record(records, text, evidence_object(check_passed=True))


def cmd_macros(wb, path=None, records=None):
    has_vba = False
    if path is not None:
        try:
            import zipfile
            z = zipfile.ZipFile(str(path))
            has_vba = "xl/vbaProject.bin" in z.namelist()
            z.close()
        except Exception:
            has_vba = False
    text = "macros present: %s" % bool(has_vba)
    print(text)
    _record(records, text, evidence_object(check_passed=True))


def cmd_external_links(wb, records=None):
    links = getattr(wb, "external_links", None) or []
    if not links:
        text = "qa_readonly: no external links"
        print(text)
        _record(records, text, evidence_object(check_passed=True))
        return
    for link in links:
        text = "external link: %s" % getattr(link, "target", link)
        print(text)
        _record(records, text, evidence_object(check_passed=True))


def answer(wb, query, records=None, path=None):
    text = query.strip()
    lowered = text.lower()
    if text == "sheets":
        cmd_sheets(wb, records)
        return
    if text == "defined":
        cmd_defined(wb, records)
        return
    if text == "macros":
        cmd_macros(wb, path=path, records=records)
        return
    if text in ("external", "external links", "externallinks"):
        cmd_external_links(wb, records)
        return
    if lowered.startswith("used ") or lowered.startswith("dimensions "):
        sheet = text.split(None, 1)[1].strip() if " " in text else (wb.sheetnames[0] if wb.sheetnames else None)
        if sheet is not None:
            ws = find_sheet(wb, sheet)
            if ws is not None:
                used = ws.calculate_dimension()
                text = "used range %s on sheet %s receipt %s" % (used, sheet, provenance(sheet, used))
                print(text)
                _record(records, text, evidence_object(source_cell=provenance(sheet, used), check_passed=True))
        return
    if lowered.startswith("headers "):
        cmd_headers(wb, text.split(None, 1)[1].strip(), records)
        return
    if lowered.startswith("formulas "):
        cmd_formulas(wb, text.split(None, 1)[1].strip(), records)
        return
    tokens = text.split(None, 1)
    if tokens and tokens[0].lower() in AGG_OPS and len(tokens) == 2:
        sheet, ref = split_sheet_ref(tokens[1].strip())
        if sheet is not None:
            cmd_agg(wb, tokens[0].lower(), sheet, ref, records)
            return
    if "!" in text:
        sheet, ref = split_sheet_ref(text)
        if sheet is not None:
            cmd_cellref(wb, sheet, ref, records)
            return
    if parse_ref(text) is not None and wb.sheetnames:
        cmd_cellref(wb, wb.sheetnames[0], text, records)
        return
    text = "qa_readonly: unanswerable structurally: %r" % text
    print(text)
    _record(records, text, evidence_object(check_passed=False))
    print(EXTRACT_POINTER)


def run(args):
    path = Path(args.workbook)
    try:
        wb = open_readonly(path)
    except SafetyRefusal as exc:
        print("qa_readonly: refused %s (%s)" % (path, exc), file=sys.stderr)
        return 1
    records = []
    try:
        for query in args.queries:
            if getattr(args, "json", False):
                with redirect_stdout(io.StringIO()):
                    answer(wb, query, records, path=path)
            else:
                answer(wb, query, None, path=path)
    finally:
        wb.close()
    if getattr(args, "json", False):
        print(json.dumps({"workbook": str(path), "answers": records}, indent=2))
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(prog="qa_readonly")
    parser.add_argument("workbook", help="workbook to question (read-only)")
    parser.add_argument("queries", nargs="+", help="question | cellref | range...")
    parser.add_argument("--json", action="store_true",
                        help="structured answers with evidence objects for pipelines")
    args = parser.parse_args(argv)
    args.fn = run
    return args.fn(args)


if __name__ == "__main__":
    raise SystemExit(main())
