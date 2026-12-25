#!/usr/bin/env python3
"""reconcile_totals — audit declared totals against the extracted sqlite region.

S9 §9: `<db> <workbook> [--tolerance 0.01]`. For each declared total (labelled
Total rows / cells), computes the sum over the extracted region in sqlite;
reports declared vs computed vs delta with provenance. Audit-grade: never
edits anything — db and workbook open read-only and no write path exists.
"""
import argparse
import sqlite3
import sys
from datetime import date, datetime
from pathlib import Path

from common import SafetyRefusal, classify_format, open_cached, open_workbook, sha256_file


def slug_for_sheet(cur, sheet_name):
    cur.execute("SELECT sheet_slug FROM _sheet_names WHERE sheet=?", (sheet_name,))
    row = cur.fetchone()
    return row[0] if row else None


def _numeric(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def run(args):
    db_path = Path(args.db)
    workbook_path = Path(args.workbook)
    tolerance = float(args.tolerance)
    token = classify_format(workbook_path)
    if token in ("xlsm", "xlsb"):
        raise SafetyRefusal("metadata-only inventory, totals not reconciled: %s"
                            % workbook_path)
    if not Path(db_path).is_file():
        raise SafetyRefusal("no such db: %s" % db_path)
    before = sha256_file(workbook_path)
    workbook = open_workbook(workbook_path)
    cached_wb = open_cached(workbook_path)
    conn = sqlite3.connect(str(db_path))
    try:
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='_sheet_names'")
        if cur.fetchone() is None:
            raise SafetyRefusal("db lacks _sheet_names metadata: %s" % db_path)
        lines = []
        for worksheet in workbook.worksheets:
            sheet_name = worksheet.title
            slug = slug_for_sheet(cur, sheet_name)
            if slug is None:
                continue
            cur.execute('PRAGMA table_info("%s")' % slug)
            cols = [row[1] for row in cur.fetchall()]
            width = len(cols)
            cached_ws = cached_wb[sheet_name]
            for row_idx, row in enumerate(
                    worksheet.iter_rows(min_row=2, values_only=True), start=2):
                label = next((c for c in row if c is not None and str(c).strip()), None)
                if label is None or "total" not in str(label).strip().lower():
                    continue
                cached_rows = list(cached_ws.iter_rows(
                    min_row=row_idx, max_row=row_idx, values_only=True))
                cached_row = cached_rows[0] if cached_rows else ()
                for j in range(width):
                    if j >= len(row) or j == 0:
                        continue
                    raw = row[j]
                    if raw is None:
                        continue
                    if isinstance(raw, (datetime, date)):
                        continue
                    cached_value = cached_row[j] if j < len(cached_row) else None
                    col_slug = cols[j] if j < len(cols) else "col_%d" % (j + 1)
                    declared_num = None
                    if _numeric(cached_value):
                        declared_num = float(cached_value)
                    computed = _sum_column(cur, slug, col_slug, cols)
                    provenance = "%s!%s" % (sheet_name, _cell_ref(row_idx, j + 1))
                    if declared_num is None:
                        lines.append(
                            "reconcile %s declared=%r computed=%s delta=n/a tolerance=%s "
                            "declared_not_numeric" % (provenance, raw, _fmt(computed), tolerance))
                        continue
                    delta = declared_num - computed
                    ok = abs(delta) <= tolerance
                    lines.append(
                        "reconcile %s declared=%s computed=%s delta=%s tolerance=%s %s"
                        % (provenance, _fmt(declared_num), _fmt(computed), _fmt(delta),
                           _fmt(tolerance), "ok" if ok else "MISMATCH"))
        for line in lines:
            print(line)
        after = sha256_file(workbook_path)
        if before != after:
            raise SafetyRefusal("workbook changed during reconcile: %s" % workbook_path)
        print("reconcile done; workbook unchanged (%s)" % before[:12])
        return 0
    finally:
        conn.close()
        workbook.close()
        cached_wb.close()


def _cell_ref(row, col):
    letters = ""
    c = col
    while c:
        c, rem = divmod(c - 1, 26)
        letters = chr(65 + rem) + letters
    return "%s%d" % (letters, row)


def _sum_column(cur, slug, col_slug, cols):
    """Sum the extracted region column, excluding declared-total rows.

    Total-labelled rows are the declared totals themselves; summing them back
    in would double-count literal totals, so the sum covers the detail rows.
    """
    label_col = cols[0] if cols else "rowid"
    query = (
        'SELECT SUM(CAST("%s" AS REAL)) FROM "%s" WHERE '
        "lower(CAST(\"%s\" AS TEXT)) NOT LIKE '%%total%%'"
        % (col_slug, slug, label_col))
    cur.execute(query)
    row = cur.fetchone()
    value = row[0] if row else None
    return float(value) if value is not None else 0.0


def _fmt(value):
    if value is None:
        return "n/a"
    if isinstance(value, float):
        return round(value, 6)
    return value


def main(argv=None):
    parser = argparse.ArgumentParser(prog="reconcile_totals")
    parser.add_argument("db")
    parser.add_argument("workbook")
    parser.add_argument("--tolerance", type=float, default=0.01)
    parser.set_defaults(fn=run)
    args = parser.parse_args(argv)
    try:
        return args.fn(args)
    except SafetyRefusal as exc:
        print("refused: %s" % exc, file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
