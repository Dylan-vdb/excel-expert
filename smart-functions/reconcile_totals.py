#!/usr/bin/env python3
"""reconcile_totals — audit declared totals against the extracted sqlite region.

S9 §9: `<db> <workbook> [--tolerance 0.01]`. For each declared total (labelled
Total rows / cells), computes the sum over the extracted region in sqlite;
reports declared vs computed vs delta with provenance. Audit-grade: never
edits anything — db opens read-only (mode=ro) and the workbook opens through
the safety gates; no write path exists.

Formula cells: the extracted region stores formulas verbatim (extract side
never trusts cached values), so a bare CAST of the stored text would sum 0
for every formula cell. Computed sums cached workbook values for formula
cells aligned to the extracted region instead — never a bare CAST of the
verbatim formula text. Declared totals read their cached values the same way
(open_cached), so declared and computed agree on the cached view.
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


def _total_label(value):
    """True when a cell reads as a declared-total label (Total row/cell)."""
    if value is None:
        return False
    if isinstance(value, bool):
        return False
    if isinstance(value, (datetime, date)):
        return False
    text = str(value).strip().lower()
    return "total" in text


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
    conn = sqlite3.connect("file:%s?mode=ro" % db_path, uri=True)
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
            reconcile_sheet(lines, cur, conn, worksheet, cached_ws, slug, cols,
                            width, sheet_name, tolerance)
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


def reconcile_sheet(lines, cur, conn, worksheet, cached_ws, slug, cols, width,
                    sheet_name, tolerance):
    """One sheet's declared totals against its extracted region."""
    quoted = ", ".join('"%s"' % c for c in cols) or "rowid"
    cur.execute('SELECT rowid, %s FROM "%s" ORDER BY rowid' % (quoted, slug))
    table_rows = cur.fetchall()
    base = 2  # extraction writes header row 1, data rows from row 2
    wb_rows = list(worksheet.iter_rows(min_row=base, values_only=True))
    cached_rows = list(cached_ws.iter_rows(min_row=base, values_only=True))
    # declared-total rows: the Total label may sit in ANY cell of the row
    declared = {}  # workbook row -> (label cols, cells)
    for r_idx, row in enumerate(wb_rows):
        row_no = base + r_idx
        labels = [j for j, c in enumerate(row) if _total_label(c)]
        if labels:
            declared[row_no] = (labels, row)
    for row_no, (labels, row) in declared.items():
        r_idx = row_no - base
        label_col = labels[0]
        excluded = _excluded_rows(cur, slug, cols, table_rows, declared,
                                  label_col, base)
        cached_row = cached_rows[r_idx] if r_idx < len(cached_rows) else ()
        for j in range(width):
            if j in labels:
                continue
            if j >= len(row):
                continue
            raw = row[j]
            if raw is None:
                continue
            if isinstance(raw, (datetime, date)):
                continue
            if _total_label(raw):
                continue
            if not _value_cell(raw):
                continue
            cached_value = cached_row[j] if j < len(cached_row) else None
            col_slug = cols[j] if j < len(cols) else "col_%d" % (j + 1)
            declared_num = None
            if _numeric(cached_value):
                declared_num = float(cached_value)
            computed = _sum_column(cur, slug, cols, table_rows, wb_rows,
                                   cached_rows, j, col_slug, excluded, base)
            provenance = "%s!%s" % (sheet_name, _cell_ref(row_no, j + 1))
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


def _value_cell(raw):
    """Cells that can carry a declared total: numeric, numeric text, formula."""
    if raw is None:
        return False
    if isinstance(raw, bool):
        return False
    if isinstance(raw, (int, float)):
        return True
    if isinstance(raw, (datetime, date)):
        return False
    text = str(raw).strip()
    if text.startswith("="):
        return True
    body = text.replace("\u00a0", "").replace(" ", "")
    if body.startswith("R"):
        body = body[1:]
    if not body:
        return False
    try:
        float(body.replace(",", "."))
        return True
    except ValueError:
        return False


def _excluded_rows(cur, slug, cols, table_rows, declared, label_col, base):
    """Rowids to keep out of the sum: declared-total rows themselves plus any
    row whose label column (the Total label's actual column) reads Total.

    NULL-safe: a NULL label keeps the row (empty first column must not drop
    every row); only a Total-like label excludes.
    """
    label_name = cols[label_col] if label_col < len(cols) else "col_%d" % (label_col + 1)
    excluded = set()
    for prow, extra in declared.items():
        r_idx = prow - base
        rowid = r_idx + 1
        excluded.add(rowid)
    for row in table_rows:
        rowid = row[0]
        if rowid in excluded:
            continue
        idx = label_col + 1
        value = row[idx] if idx < len(row) else None
        if value is None:
            continue
        if "total" in str(value).strip().lower():
            excluded.add(rowid)
    return excluded


def _cell_ref(row, col):
    letters = ""
    c = col
    while c:
        c, rem = divmod(c - 1, 26)
        letters = chr(65 + rem) + letters
    return "%s%d" % (letters, row)


def _formula_cached(cached_rows, r_idx, j):
    if r_idx >= len(cached_rows):
        return None
    row = cached_rows[r_idx]
    if j >= len(row):
        return None
    value = row[j]
    return value if _numeric(value) else None


def _sum_column(cur, slug, cols, table_rows, wb_rows, cached_rows, j,
                col_slug, excluded, base):
    """Sum the extracted region column, excluding declared-total rows.

    Formula cells contribute their cached workbook value aligned to the
    extracted region (never a bare CAST of the verbatim formula text); plain
    cells contribute what extract_to_db stored.
    """
    total = None
    idx = j + 1
    for row in table_rows:
        rowid = row[0]
        if rowid in excluded:
            continue
        value = row[idx] if idx < len(row) else None
        if value is None:
            continue
        if isinstance(value, str) and value.startswith("="):
            r_idx = rowid - 1
            cached = _formula_cached(cached_rows, r_idx, j)
            if cached is None:
                continue
            value = cached
        try:
            number = float(value)
        except (TypeError, ValueError):
            number = 0.0
        total = (total or 0.0) + number
    return total if total is not None else 0.0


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
