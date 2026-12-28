#!/usr/bin/env python3
"""validate_core — core-only data-quality checks over an extracted db or workbook.

S9 §5: `<db | workbook> [--json]`. Core-only checks: duplicate key rows,
unparseable dates (= quarantine count), numeric coercion failures,
missing/empty headers. Findings carry provenance. Vertical rules (VAT
arithmetic etc.) are pack territory — never here.

db mode reads the sqlite tables extract_to_db wrote (quarantine table carries
sheet/cell/raw/reason). workbook mode extracts to a scratch db under state/
first, then runs the same checks, so both modes share one code path.
"""
import argparse
import json
import os
import sqlite3
import sys
import tempfile
from pathlib import Path

from common import (SafetyRefusal, cell_ref, classify_format,
                    evidence_from_reason, evidence_object)

DATE_QUARANTINE_REASONS = ("unparseable_date", "ambiguous_date")
NUMBER_QUARANTINE_REASONS = ("numeric_coercion", "unparseable_numeric")
ERROR_QUARANTINE_REASONS = ("error_literal",)


def sheet_tables(cur):
    cur.execute(
        "SELECT name FROM sqlite_master WHERE type='table' "
        "AND name NOT LIKE 'sqlite_%' AND name NOT IN "
        "('_extracts','quarantine','_sheet_names') ORDER BY name")
    return [row[0] for row in cur.fetchall()]


def original_sheet_name(cur, slug):
    cur.execute("SELECT sheet FROM _sheet_names WHERE sheet_slug=?", (slug,))
    row = cur.fetchone()
    return row[0] if row else slug


def columns_of(cur, slug):
    cur.execute('PRAGMA table_info("%s")' % slug)
    return [row[1] for row in cur.fetchall()]


def check_duplicate_key_rows(cur, slug, findings, key=None):
    cols = columns_of(cur, slug)
    if not cols:
        return
    if key is None and len(cols) > 8:
        return  # default off for wide sheets unless --key names the key
    if key is None:
        key = cols[0]
    if key not in cols:
        return
    cur.execute('SELECT "%s", rowid FROM "%s" WHERE "%s" IS NOT NULL '
                'ORDER BY rowid' % (key, slug, key))
    seen = {}
    for value, rowid in cur.fetchall():
        if value in seen:
            sheet = original_sheet_name(cur, slug)
            where = "%s!%s" % (sheet, cell_ref(rowid + 1, 1))
            findings.append({
                "check": "duplicate_key_rows",
                "sheet": sheet,
                "cell": where,
                "detail": "duplicate key %r in %s" % (value, slug),
                "evidence": evidence_object(source_cell=where, check_passed=False),
            })
        else:
            seen[value] = rowid


def _quarantine_findings(cur, findings, reasons, check_name):
    cur.execute("SELECT sheet, cell, raw, reason FROM quarantine WHERE reason IN (%s)"
                % ",".join("?" for _ in reasons), reasons)
    rows = cur.fetchall()
    for sheet, cell, raw, reason in rows:
        where = "%s!%s" % (sheet, cell)
        findings.append({
            "check": check_name,
            "sheet": sheet,
            "cell": where,
            "detail": "reason=%s raw=%r" % (reason, raw),
            "evidence": evidence_from_reason(where, reason),
        })
    return len(rows)


def check_quarantine_dates(cur, findings, reasons):
    return _quarantine_findings(cur, findings, reasons, "unparseable_dates")


def check_quarantine_numbers(cur, findings, reasons):
    return _quarantine_findings(cur, findings, reasons, "numeric_coercion_failures")


def check_quarantine_errors(cur, findings, reasons):
    return _quarantine_findings(cur, findings, reasons, "error_literals")


def check_missing_empty_headers(cur, slug, findings):
    cols = columns_of(cur, slug)
    sheet = original_sheet_name(cur, slug)
    for idx, col in enumerate(cols):
        if col.startswith("col_") and col[4:].isdigit():
            where = "%s!%s" % (sheet, cell_ref(1, idx + 1))
            findings.append({
                "check": "missing_empty_headers",
                "sheet": sheet,
                "cell": where,
                "detail": "empty header cell in %s" % slug,
                "evidence": evidence_object(source_cell=where, check_passed=False),
            })


def validate_db(db_path, key=None):
    conn = sqlite3.connect(str(db_path))
    try:
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='_sheet_names'")
        if cur.fetchone() is None:
            raise SafetyRefusal("db lacks _sheet_names metadata: %s" % db_path)
        findings = []
        for slug in sheet_tables(cur):
            check_duplicate_key_rows(cur, slug, findings, key=key)
            check_missing_empty_headers(cur, slug, findings)
        date_count = check_quarantine_dates(cur, findings, DATE_QUARANTINE_REASONS)
        number_count = check_quarantine_numbers(cur, findings, NUMBER_QUARANTINE_REASONS)
        error_count = check_quarantine_errors(cur, findings, ERROR_QUARANTINE_REASONS)
        counts = {
            "duplicate_key_rows": sum(1 for f in findings if f["check"] == "duplicate_key_rows"),
            "unparseable_dates": date_count,
            "numeric_coercion_failures": number_count,
            "error_literals": error_count,
            "missing_empty_headers": sum(1 for f in findings if f["check"] == "missing_empty_headers"),
        }
        return findings, counts
    finally:
        conn.close()


def run(args):
    target = Path(args.target)
    if target.suffix in (".sqlite", ".db"):
        db_path = target
        if not Path(db_path).is_file():
            raise SafetyRefusal("no such db: %s" % db_path)
    else:
        token = classify_format(target)
        if token in ("xlsm", "xlsb"):
            raise SafetyRefusal(
                "metadata-only inventory, not validated: %s" % target)
        db_path = _scratch_extract(target)
    try:
        findings, counts = validate_db(db_path, key=getattr(args, "key", None))
    finally:
        if db_path != target:
            try:
                Path(db_path).unlink()
            except OSError:
                pass
    if args.json:
        print(json.dumps({"findings": findings, "counts": counts}, indent=2))
    else:
        for f in findings:
            print("finding %s %s %s" % (f["check"], f["cell"], f["detail"]))
        print("checks: %s" % json.dumps(counts, sort_keys=True))
    return 0


def _scratch_extract(workbook):
    """Workbook mode: extract to a scratch db under state/, validate, clean up."""
    from extract_to_db import extract_workbook
    workbook = Path(workbook)
    scratch_dir = Path.cwd() / "state"
    scratch_dir.mkdir(parents=True, exist_ok=True)
    handle = tempfile.mkstemp(prefix=".validate-", suffix=".sqlite", dir=str(scratch_dir))
    import os
    os.close(handle[0])
    db_path = Path(handle[1])
    conn = sqlite3.connect(str(db_path))
    conn.execute("CREATE TABLE IF NOT EXISTS _extracts ("
                 " sha256 TEXT, extracted_at TEXT, script_version TEXT)")
    conn.execute("CREATE TABLE IF NOT EXISTS quarantine ("
                 " sheet TEXT, cell TEXT, raw TEXT, reason TEXT, evidence TEXT)")
    conn.commit()
    conn.close()
    try:
        extract_workbook(workbook, db_path, log=lambda msg: None)
    except SafetyRefusal as exc:
        db_path.unlink(missing_ok=True)
        raise SafetyRefusal("workbook not extractable: %s" % exc)
    return db_path


def main(argv=None):
    parser = argparse.ArgumentParser(prog="validate_core")
    parser.add_argument("target", help="sqlite db or workbook")
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--key", default=None,
                        help="column name to use as duplicate key")
    parser.set_defaults(fn=run)
    args = parser.parse_args(argv)
    try:
        return args.fn(args)
    except SafetyRefusal as exc:
        print("refused: %s" % exc, file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
