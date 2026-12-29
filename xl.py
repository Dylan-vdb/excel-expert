#!/usr/bin/env python3
"""xl — Excel expert CLI (v0: deterministic proxy over openpyxl).

Progressive-smarts doctrine: v0 commands are pure wrappers around Python's Excel
stack — they read real workbooks and never guess. Smarter (scoped-LLM) commands
arrive through feature-factory runs behind the same pytest gate.
"""
import argparse
import csv
import re
import sys
from pathlib import Path

from openpyxl import load_workbook


def load(path, sheet=None):
    """Open a workbook; return (wb, worksheet). Sheet defaults to the first."""
    wb = load_workbook(path, read_only=True, data_only=True)
    if sheet is None:
        return wb, wb[wb.sheetnames[0]]
    if sheet not in wb.sheetnames:
        wb.close()
        raise SystemExit(f"no such sheet: {sheet} (have: {', '.join(wb.sheetnames)})")
    return wb, wb[sheet]


def cmd_info(args):
    wb = load_workbook(args.file, read_only=True, data_only=True)
    for name in wb.sheetnames:
        ws = wb[name]
        rows = ws.max_row if ws.max_row is not None else 0
        cols = ws.max_column if ws.max_column is not None else 0
        print(f"{name}\t{rows}\t{cols}")
    wb.close()


def cmd_head(args):
    wb, ws = load(args.file, args.sheet)
    for row in ws.iter_rows(max_row=args.n, values_only=True):
        print("\t".join("" if c is None else str(c) for c in row))
    wb.close()


def cmd_to_csv(args):
    wb, ws = load(args.file, args.sheet)
    handle = Path(args.out).open("w", newline="", encoding="utf-8") if args.out else sys.stdout
    writer = csv.writer(handle)
    for row in ws.iter_rows(values_only=True):
        writer.writerow(["" if c is None else c for c in row])
    if args.out:
        handle.close()
        print(f"wrote {args.out}")
    wb.close()


def cmd_find(args):
    wb = load_workbook(args.file, read_only=True, data_only=True)
    if args.sheet is not None and args.sheet not in wb.sheetnames:
        wb.close()
        raise SystemExit(f"no such sheet: {args.sheet} (have: {', '.join(wb.sheetnames)})")
    try:
        names = [args.sheet] if args.sheet is not None else wb.sheetnames
        for name in names:
            ws = wb[name]
            if not hasattr(ws, "iter_rows"):
                continue
            for row in ws.iter_rows():
                for cell in row:
                    if cell is None or cell.value is None:
                        continue
                    text = str(cell.value)
                    if args.regex:
                        hit = re.search(args.pattern, text, re.IGNORECASE) is not None
                    else:
                        hit = args.pattern.lower() in text.lower()
                    if hit:
                        print(f"{name}!{cell.coordinate}\t{text}")
    finally:
        wb.close()


def cmd_doctor(args):
    """Delegate to smart-functions/doctor.py (read-only diagnostic bundle)."""
    sf = Path(__file__).resolve().parent / "smart-functions"
    sys.path.insert(0, str(sf))
    import doctor
    argv = list(args.workbook)
    if args.out:
        argv += ["--out", args.out]
    if args.db:
        argv += ["--db", args.db]
    return doctor.main(argv)


def main(argv=None):
    parser = argparse.ArgumentParser(prog="xl", description="Excel expert CLI (v0 proxy)")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("info", help="list sheets as TSV: name, rows, cols")
    p.add_argument("file")
    p.set_defaults(fn=cmd_info)

    p = sub.add_parser("head", help="first N rows of a sheet as TSV")
    p.add_argument("file")
    p.add_argument("--sheet", default=None, help="sheet name (default: first)")
    p.add_argument("-n", type=int, default=10, help="row count (default: 10)")
    p.set_defaults(fn=cmd_head)

    p = sub.add_parser("to-csv", help="convert a sheet to CSV")
    p.add_argument("file")
    p.add_argument("--sheet", default=None, help="sheet name (default: first)")
    p.add_argument("--out", default=None, help="output path (default: stdout)")
    p.set_defaults(fn=cmd_to_csv)

    p = sub.add_parser("find", help="search cells across sheets for a pattern")
    p.add_argument("file")
    p.add_argument("pattern")
    p.add_argument("--sheet", default=None, help="sheet name (default: all)")
    p.add_argument("--regex", action="store_true", default=False, help="treat pattern as a regex (case-insensitive)")
    p.set_defaults(fn=cmd_find)

    p = sub.add_parser("doctor", help="write a POPIA-safe diagnostic bundle to send for help (metadata only, never cell contents)")
    p.add_argument("workbook", nargs="*", help="optional workbook path(s) to describe")
    p.add_argument("--out", default=None, help="output directory (default: xl-doctor-output)")
    p.add_argument("--db", default=None, help="extraction SQLite db for reason-code counts")
    p.set_defaults(fn=cmd_doctor)

    args = parser.parse_args(argv)
    args.fn(args)


if __name__ == "__main__":
    main()
