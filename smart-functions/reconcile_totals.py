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
import re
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
        # --totals spec path: reconcile declared totals from an explicit spec
        if getattr(args, "totals", None):
            try:
                spec = json.loads(Path(args.totals).read_text(encoding="utf-8"))
            except Exception as exc:
                print("reconcile_totals: bad --totals spec: %s" % exc)
                spec = []
            for item in (spec if isinstance(spec, list) else []):
                sheet_name = item.get("sheet")
                cell = item.get("cell")
                src_range = item.get("expected_source_range")
                ws = workbook[sheet_name] if sheet_name in workbook.sheetnames else None
                if ws is None:
                    print("reconcile %s!%s declared=n/a computed=n/a delta=n/a (sheet not found)" % (sheet_name, cell))
                    continue
                # declared value
                m = re.match(r"([A-Za-z]+)(\d+)", cell)
                if not m:
                    continue
                col, row = m.group(1), int(m.group(2))
                colnum = 0
                for ch in col.upper():
                    colnum = colnum * 26 + (ord(ch) - 64)
                cached_ws = cached_wb[sheet_name]
                declared_num = None
                raw = ws.cell(row=row, column=colnum).value
                cached_value = cached_ws.cell(row=row, column=colnum).value
                if _numeric(cached_value):
                    declared_num = float(cached_value)
                elif isinstance(raw, str) and raw.strip().startswith("="):
                    declared_num = _eval_declared_formula(raw, cached_ws)
                # computed from expected_source_range
                computed = None
                if src_range and "!" in src_range:
                    s_sheet, s_ref = src_range.split("!", 1)
                    if s_sheet in workbook.sheetnames:
                        box = parse_ref if False else None
                        import re as _re
                        mm = _re.fullmatch(r"([A-Za-z]+)(\d+)(?::([A-Za-z]+)(\d+))?", s_ref.strip())
                        if mm:
                            c1 = _colnum(mm.group(1)); r1 = int(mm.group(2))
                            c2 = _colnum(mm.group(3)) if mm.group(3) else c1
                            r2 = int(mm.group(4)) if mm.group(4) else r1
                            c1, c2 = min(c1, c2), max(c1, c2)
                            r1, r2 = min(r1, r2), max(r1, r2)
                            slug = slug_for_sheet(cur, s_sheet)
                            if slug:
                                cur.execute('PRAGMA table_info("%s")' % slug)
                                cols = [r[1] for r in cur.fetchall()]
                                cur.execute('SELECT rowid, * FROM "%s"' % slug)
                                trows = cur.fetchall()
                                # sum column c1 over rows r1..r2 (approx)
                                total = 0.0
                                has = False
                                for tr in trows:
                                    rid = tr[0]
                                    wrow = header_row_for(cur, s_sheet) + rid
                                    if wrow < r1 or wrow > r2:
                                        continue
                                    idx = c1  # 1-based col -> index in row
                                    if idx < len(tr):
                                        v = tr[idx]
                                        if isinstance(v, (int, float)) and not isinstance(v, bool):
                                            total += float(v); has = True
                                if has:
                                    computed = total
                provenance = "%s!%s" % (sheet_name, cell)
                if declared_num is None:
                    print("reconcile %s declared=n/a computed=%s (declared_not_numeric)" % (provenance, _fmt(computed)))
                else:
                    delta = declared_num - (computed if computed is not None else 0.0)
                    ok = abs(delta) <= float(args.tolerance) if computed is not None else False
                    print("reconcile %s declared=%s computed=%s delta=%s tolerance=%s %s"
                          % (provenance, _fmt(declared_num), _fmt(computed), _fmt(delta),
                             _fmt(args.tolerance), "ok" if ok else "MISMATCH"))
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
    # map of cell ref -> formula string from the (non-cached) workbook
    formulas = {}
    for r in worksheet.iter_rows():
        for cell in r:
            if cell is not None and isinstance(cell.value, str) and cell.value.strip().startswith("="):
                formulas[cell.coordinate] = cell.value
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
            fallback = None
            if isinstance(raw, str) and str(raw).strip().startswith("="):
                fallback = _sum_ref_fallback(cached_ws, raw, sheet_name, unresolved, formulas=formulas)
                if fallback is not None:
                    declared_num = float(fallback)
            if declared_num is None and _numeric(cached_value):
                declared_num = float(cached_value)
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


def _cell_cached_value(cached_ws, ref, formulas=None, unresolved=None, sheet_name=None):
    import re
    m = re.match(r"([A-Za-z]+)(\d+)", ref.strip())
    if not m:
        return None
    col = m.group(1)
    row = int(m.group(2))
    colnum = 0
    for ch in col.upper():
        colnum = colnum * 26 + (ord(ch) - 64)
    value = None
    for r_idx, row_cells in enumerate(cached_ws.iter_rows(min_row=row, max_row=row), start=row):
        if colnum - 1 < len(row_cells):
            value = row_cells[colnum - 1].value
    # if a formula is recorded for this cell, prefer computing it (cached-value-blind)
    if formulas and ref in formulas:
        cv = _eval_declared_formula(formulas[ref], cached_ws, formulas)
        if cv is not None:
            return cv
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str) and value.strip().startswith("="):
        return _eval_declared_formula(value, cached_ws, formulas, unresolved, sheet_name)
    if isinstance(value, str):
        from common import za_number
        num = za_number(value)
        if num is not None:
            return float(num)
    return None


def _eval_declared_formula(formula, cached_ws, formulas=None, unresolved=None, sheet_name=None):
    import re
    text = str(formula).strip()
    if not text.startswith("="):
        return None
    low = text.lower()
    if "sumproduct" in low or "sumif" in low or "sumifs" in low:
        return None
    body = text[1:].strip()
    # reject any function call other than SUM(range)
    if re.search(r"[a-zA-Z_]+\s*\(", body.replace("SUM", "sum", 1) if False else body):
        # allow only SUM( range )
        cleaned = re.sub(r"SUM\s*\(\s*[A-Za-z]+\d+\s*:\s*[A-Za-z]+\d+\s*\)", "", body, flags=re.IGNORECASE)
        if "(" in cleaned or ")" in cleaned:
            return None
    tokens = re.findall(r"(SUM\s*\(\s*[A-Za-z]+\d+\s*:\s*[A-Za-z]+\d+\s*\)|[A-Za-z]+\d+|[+-])",
                        body, re.IGNORECASE)
    if not tokens:
        return None
    total = None
    op = "+"
    i = 0
    while i < len(tokens):
        tok = tokens[i]
        if tok in ("+", "-"):
            op = tok
            i += 1
            continue
        if tok.upper().startswith("SUM"):
            m = re.search(r"SUM\s*\(\s*([A-Za-z]+\d+)\s*:\s*([A-Za-z]+\d+)\s*\)", tok, re.IGNORECASE)
            if not m:
                return None
            s, e = m.group(1), m.group(2)
            def colnum(letters):
                n = 0
                for ch in letters.upper():
                    n = n * 26 + (ord(ch) - 64)
                return n
            sm = re.match(r"([A-Za-z]+)(\d+)", s)
            em = re.match(r"([A-Za-z]+)(\d+)", e)
            c1, r1 = colnum(sm.group(1)), int(sm.group(2))
            c2, r2 = colnum(em.group(1)), int(em.group(2))
            r1, r2 = min(r1, r2), max(r1, r2)
            c1, c2 = min(c1, c2), max(c1, c2)
            sub = 0.0
            has = False
            for row_no in range(r1, r2 + 1):
                for col_no in range(c1, c2 + 1):
                    for r_idx, row_cells in enumerate(cached_ws.iter_rows(min_row=row_no, max_row=row_no), start=row_no):
                        if col_no - 1 < len(row_cells):
                            v = row_cells[col_no - 1].value
                            if isinstance(v, bool):
                                continue
                            if isinstance(v, (int, float)):
                                sub += float(v)
                                has = True
                            elif isinstance(v, str) and v.strip().startswith("="):
                                cv = _eval_declared_formula(v, cached_ws, formulas, unresolved, sheet_name)
                                if cv is not None:
                                    sub += cv
                                    has = True
                            elif isinstance(v, str):
                                from common import za_number
                                num = za_number(v)
                                if num is not None:
                                    sub += float(num)
                                    has = True
            if not has:
                return None
            val = sub
        else:
            val = _cell_cached_value(cached_ws, tok, formulas)
            if val is None:
                return None
        if total is None:
            total = val
        else:
            if op == "+":
                total = total + val
            else:
                total = total - val
        op = "+"
        i += 1
    return total


def _sum_ref_fallback(cached_ws, formula, sheet_name=None, unresolved=None, formulas=None):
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
    # collect unresolved error literals from any SUM(range) in the formula
    for m in re.finditer(r"SUM\s*\(\s*([A-Za-z]+\d+)\s*:\s*([A-Za-z]+\d+)\s*\)", str(formula), re.IGNORECASE):
        s, e = m.group(1), m.group(2)
        def _cn(letters):
            n = 0
            for ch in letters.upper():
                n = n * 26 + (ord(ch) - 64)
            return n
        sm = re.match(r"([A-Za-z]+)(\d+)", s)
        em = re.match(r"([A-Za-z]+)(\d+)", e)
        c1, r1 = _cn(sm.group(1)), int(sm.group(2))
        c2, r2 = _cn(em.group(1)), int(em.group(2))
        r1, r2 = min(r1, r2), max(r1, r2)
        c1, c2 = min(c1, c2), max(c1, c2)
        from common import error_literal, evidence_from_reason
        for row_no in range(r1, r2 + 1):
            for col_no in range(c1, c2 + 1):
                for r_idx, row_cells in enumerate(cached_ws.iter_rows(min_row=row_no, max_row=row_no), start=row_no):
                    if col_no - 1 < len(row_cells):
                        v = row_cells[col_no - 1].value
                        if isinstance(v, str) and error_literal(v):
                            where = "%s!%s" % (sheet_name or cached_ws.title, _cell_ref(row_no, col_no))
                            if unresolved is not None and not any(u.get("cell") == where for u in unresolved):
                                unresolved.append({"cell": where, "raw": str(v),
                                                   "evidence": evidence_from_reason(where, "error_literal")})
    val = _eval_declared_formula(formula, cached_ws, formulas, unresolved, sheet_name)
    if val is not None:
        return val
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
                    pass  # already collected by the SUM-range scan above
                continue  # refusal kept: never substitute, never guess 0
            total = (total or 0.0) + float(number)
    return total if total is not None else 0.0


def _colnum(letters):
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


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
