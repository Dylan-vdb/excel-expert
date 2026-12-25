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
"""
import argparse
import hashlib
import json
import os
import sys
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    PII_TOKENS, SafetyRefusal, assert_writes_confined, classify_format,
    load_index, open_workbook,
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


def redact(workbook, out, pii_map_path, index_path):
    workbook = Path(workbook)
    out = Path(out)
    salt = salt_from_env()
    rules = load_pii_map(pii_map_path)
    index = load_index(index_path)
    classify_format(workbook)
    token = classify_format(workbook)
    if token != "xslx":
        raise SafetyRefusal(
            "shareable copies are .xslx; %s classifies as %s" % (workbook, token))
    assert_writes_confined([out], [workbook])
    classified = sheet_classification(index, workbook)
    wb = open_workbook(workbook)
    log = []
    try:
        import xlsxwriter
        out.parent.mkdir(parents=True, exist_ok=True)
        book = xlsxwriter.Workbook(str(out))
        date_fmt = book.add_format({"num_format": "yyyy-mm-dd"})
        try:
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                headers = []
                first = True
                ws_out = book.add_worksheet(sheet_name)
                rows = list(ws.iter_rows())
                if rows:
                    headers = ["" if c.value is None else str(c.value) for c in rows[0]]
                actions = column_actions(sheet_name, headers, rules, classified)
                dropped = sorted(col for col, act in actions.items() if act == DROP)
                hashed = sorted(col for col, act in actions.items() if act == HASH)
                for col in dropped:
                    log.append("dropped column %s!%s" % (sheet_name, headers[col] if col < len(headers) else ""))
                for col in hashed:
                    log.append("hashed column %s!%s" % (sheet_name, headers[col] if col < len(headers) else ""))
                keep = [col for col in range(len(rows[0]) if rows else 0) if col not in dropped]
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
                                ws_out.write(row, out_col, hash_value(cell.value, salt))
                            continue
                        copy_cell(ws_out, row, out_col, cell, date_fmt)
        finally:
            book.close()
    finally:
        wb.close()
    for line in log:
        print("redact: %s" % line)
    return out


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


def main(argv=None):
    parser = argparse.ArgumentParser(prog="redact_export")
    parser.add_argument("workbook", help="source workbook (.xslx)")
    parser.add_argument("--out", required=True, help="shareable copy destination")
    parser.add_argument("--pii-map", default=None, help="per-column pii map (json v1)")
    parser.add_argument("--index", default="absorbed-sheets.json",
                        help="index path (default: absorbed-sheets.json)")
    args = parser.parse_args(argv)
    try:
        redact(args.workbook, args.out, args.pii_map, args.index)
    except SafetyRefusal as exc:
        print("redact refused: %s" % exc, file=sys.stderr)
        return 1
    print("shareable copy written to %s" % args.out)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
