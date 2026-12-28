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
import json
import sqlite3
import sys
from datetime import date, datetime
from pathlib import Path

from common import (SafetyRefusal, classify_format, coerce_cell, error_literal,
                    evidence_from_reason, evidence_object, open_cached,
                    open_workbook, sha256_file, za_number)


def slug_for_sheet(cur, sheet_name):
    cur.execute("SELECT sheet_slug FROM _sheet_names WHERE sheet=?", (sheet_name,))
    row = cur.fetchone()
    return row[0] if row else None


def header_row_for(cur, sheet_name):
    """Detected header worksheet row carried by extract_to_db (1-based).

    Legacy dbs without the column, or a NULL, fall back to header-row-1.
    """
    try:
        cur.execute("SELECT header_row FROM _sheet_names WHERE sheet=?", (sheet_name,))
    except sqlite3.OperationalError:
        return 1
    row = cur.fetchone()
    if row is None or row[0] is None:
        return 1
    try:
        return int(row[0])
    except (TypeError, ValueError):
        return 1


def _numeric(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool)


TOTAL_LABEL_PATTERNS = ("total", "subtotal", "net profit", "gross profit",
                        "balance", "closing")


def _total_label(value, patterns=TOTAL_LABEL_PATTERNS):
    """True when a cell reads as a declared-total label (Total row/cell)."""
    if value is None:
        return False
    if isinstance(value, bool):
        return False
    if isinstance(value, (datetime, date)):
        return False
    text = str(value).strip().lower()
    return any(p in text for p in patterns)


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
        unresolved = []
        evidence = []
        for worksheet in workbook.worksheets:
            sheet_name = worksheet.title
            slug = slug_for_sheet(cur, sheet_name)
            if slug is None:
                continue
            cur.execute('PRAGMA table_info("%s")' % slug)
            cols = [row[1] for row in cur.fetchall()]
            width = len(cols)
            cached_ws = cached_wb[sheet_name]
            header_row = header_row_for(cur, sheet_name)
            reconcile_sheet(lines, cur, conn, worksheet, cached_ws, slug, cols,
                            width, sheet_name, tolerance, header_row,
                            unresolved=unresolved, evidence_out=evidence)
        if not lines:
            print("reconcile_totals: no declared totals found; probed label patterns: %s"
                  % ", ".join(TOTAL_LABEL_PATTERNS))
        for line in lines:
            print(line)
        for entry in unresolved:
            print("warn reconcile_totals unresolved error literal %s raw=%r "
                  "excluded from totals sum, never substituted"
                  % (entry["cell"], entry["raw"]))
        after = sha256_file(workbook_path)
        if before != after:
            raise SafetyRefusal("workbook changed during reconcile: %s" % workbook_path)
        print("reconcile done; workbook unchanged (%s)" % before[:12])
        if getattr(args, "json", False):
            print(json.dumps({"unresolved_error_literals": unresolved,
                              "evidence": evidence}, indent=2))
        return 0
    finally:
        conn.close()
        workbook.close()
        cached_wb.close()


def reconcile_sheet(lines, cur, conn, worksheet, cached_ws, slug, cols, width,
                    sheet_name, tolerance, header_row, unresolved=None,
                    evidence_out=None):
    """One sheet's declared totals against its extracted region.

    header_row is the detected header worksheet row carried by extract_to_db;
    extraction writes data rows from header_row + 1, so table rowid r is
    worksheet row header_row + r (rowid <-> worksheet alignment exact for
    merged-header and Paste-TB sheets).
    """
    quoted = ", ".join('"%s"' % c for c in cols) or "rowid"
    cur.execute('SELECT rowid, %s FROM "%s" ORDER BY rowid' % (quoted, slug))
    table_rows = cur.fetchall()
    base = header_row + 1  # first data row; never the header row itself
    wb_rows = list(worksheet.iter_rows(min_row=base, values_only=True))
    cached_rows = list(cached_ws.iter_rows(min_row=base, values_only=True))
    # declared-total rows: the Total label may sit in ANY cell of the row
    declared = {}  # workbook row -> (label cols, cells)
    for r_idx, row in enumerate(wb_rows):
        row_no = base + r_idx
        labels = [j for j, c in enumerate(row) if _total_label(c)]
        if labels:
            declared[row_no] = (labels, row)
    max_rowid = table_rows[-1][0] if table_rows else 0
    for row_no, (labels, row) in declared.items():
        rowid = row_no - header_row
        if rowid < 1 or rowid > max_rowid:
            continue  # outside the extracted region: no table rows to reconcile
        r_idx = rowid - 1
        label_col = labels[0]
        excluded = _excluded_rows(cur, slug, cols, table_rows, declared,
                                  label_col, header_row)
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
            if isinstance(raw, str) and str(raw).strip().startswith("="):
                fallback = _sum_ref_fallback(cached_ws, raw, sheet_name, unresolved)
                if fallback is not None:
                    declared_num = float(fallback)
            computed = _sum_column(cur, slug, cols, table_rows, wb_rows,
                                   cached_rows, j, col_slug, excluded, base)
            provenance = "%s!%s" % (sheet_name, _cell_ref(row_no, j + 1))
            if declared_num is None:
                lines.append(
                    "reconcile %s declared=%r computed=%s delta=n/a tolerance=%s "
                    "declared_not_numeric" % (provenance, raw, _fmt(computed), tolerance))
                if evidence_out is not None:
                    _reason = coerce_cell(raw)[1]
                    evidence_out.append(evidence_from_reason(provenance, _reason)
                                        if _reason else evidence_object(
                                            source_cell=provenance, check_passed=False))
                continue
            uncached_placeholder = (
                isinstance(raw, str) and str(raw).strip().startswith("=")
                and fallback is None
                and isinstance(cached_value, (int, float))
                and not isinstance(cached_value, bool)
                and float(cached_value) == 0.0)
            if uncached_placeholder:
                lines.append(
                    "reconcile %s declared=%s computed=%s delta=n/a tolerance=%s "
                    "declared_uncached_formula"
                    % (provenance, _fmt(declared_num), _fmt(computed),
                       _fmt(tolerance)))
                if evidence_out is not None:
                    evidence_out.append(evidence_object(
                        source_cell=provenance, check_passed=False))
                continue
            delta = declared_num - computed
            ok = abs(delta) <= tolerance
            lines.append(
                "reconcile %s declared=%s computed=%s delta=%s tolerance=%s %s"
                % (provenance, _fmt(declared_num), _fmt(computed), _fmt(delta),
                   _fmt(tolerance), "ok" if ok else "MISMATCH"))
            if evidence_out is not None:
                evidence_out.append(evidence_object(
                    source_cell=provenance, check_passed=ok))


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


def _excluded_rows(cur, slug, cols, table_rows, declared, label_col, header_row):
    """Rowids to keep out of the sum: declared-total rows themselves plus any
    row whose label column (the Total label's actual column) reads Total.

    NULL-safe: a NULL label keeps the row (empty first column must not drop
    every row); only a Total-like label excludes. Rowids map worksheet row ->
    table rowid via the detected header row (rowid = row - header_row), exact
    for merged-header and Paste-TB sheets.
    """
    label_name = cols[label_col] if label_col < len(cols) else "col_%d" % (label_col + 1)
    excluded = set()
    for prow, extra in declared.items():
        rowid = prow - header_row
        if rowid >= 1:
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


def _sum_ref_fallback(cached_ws, formula, sheet_name=None, unresolved=None):
    """Recompute a declared =SUM(range) from cached workbook values.

    XlsxWriter fixtures (and uncached saves) carry placeholder cached 0, so a
    declared formula total reads 0 and audits false MISMATCH; when the
    formula is a simple single-range SUM the declared total falls back to the
    cached cells it references. Other formulas keep the cached-value read.

    Cells the ZA parser refuses (number is None) keep the refusal: never
    substituted, never guessed. Error-literal cells are collected
    (sheet!cell provenance + raw) into unresolved instead of being silently
    skipped from the totals sum.
    """
    import re
    match = re.match(r"^=\s*SUM\s*\(\s*([A-Za-z]+\d+)\s*:\s*([A-Za-z]+\d+)\s*\)\s*$",
                     str(formula).strip(), re.IGNORECASE)
    if not match:
        return None
    def colnum(letters):
        n = 0
        for ch in letters.upper():
            n = n * 26 + (ord(ch) - 64)
        return n
    start_ref, end_ref = match.group(1), match.group(2)
    import re as _re
    sm = _re.match(r"([A-Za-z]+)(\d+)", start_ref)
    em = _re.match(r"([A-Za-z]+)(\d+)", end_ref)
    if not sm or not em:
        return None
    c1, r1 = colnum(sm.group(1)), int(sm.group(2))
    c2, r2 = colnum(em.group(1)), int(em.group(2))
    if c1 > c2 or r1 > r2:
        c1, c2 = min(c1, c2), max(c1, c2)
        r1, r2 = min(r1, r2), max(r1, r2)
    from datetime import date, datetime as _dt
    total = None
    for row_no, row in enumerate(cached_ws.iter_rows(min_row=r1, max_row=r2),
                                 start=r1):
        for offset, cell in enumerate(row[c1 - 1:c2]):
            value = cell.value
            if value is None or isinstance(value, bool):
                continue
            if isinstance(value, (_dt, date)):
                continue
            number = value if isinstance(value, (int, float)) else za_number(value)
            if number is None:
                if error_literal(value):
                    ref = _cell_ref(row_no, c1 + offset)
                    where = "%s!%s" % (sheet_name or cached_ws.title, ref)
                    if unresolved is not None:
                        ev = evidence_from_reason(where, "error_literal")
                        unresolved.append({"cell": where, "raw": str(value),
                                           "evidence": ev})
                continue  # refusal kept: never substitute, never guess 0
            total = (total or 0.0) + float(number)
    return total if total is not None else 0.0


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
    parser.add_argument("db", help="extracted sqlite db path")
    parser.add_argument("workbook", help="workbook to reconcile")
    parser.add_argument("--tolerance", type=float, default=0.01)
    parser.add_argument("--totals", default=None,
                        help="optional totals spec JSON (list of {sheet,cell,expected_source_range})")
    parser.add_argument("--json", action="store_true",
                        help="pipeline output: unresolved error literals as JSON")
    parser.set_defaults(fn=run)
    args = parser.parse_args(argv)
    try:
        return args.fn(args)
    except SafetyRefusal as exc:
        print("refused: %s" % exc, file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
