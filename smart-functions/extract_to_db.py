#!/usr/bin/env python3
"""extract_to_db — pull clean sheet tables into sqlite (the absorbed-data layer).

S9 §4: `<workbook...> [--db state/absorbed.sqlite]`. Detects headers + data
regions; skips pivot/cache sheets (logged cache_only, source-table advice);
coerces per column with ZA parsing; ambiguous values -> quarantine table
(sheet, cell, raw, reason); dates -> ISO (1904-corrected); writes one table
per sheet (slug-named) + an _extracts metadata table (workbook sha256,
extracted_at, script version). Writes ONLY under state/.

Safety: every open goes through common.open_workbook (read_only,
data_only=False so formulas surface as formulas — cached values are never
the default); .xlsm/.xlsb stay metadata-only inventory and are never
extracted; the write guard asserts confinement before any write.
"""
import argparse
import re
import sqlite3
import sys
import time
from datetime import date, datetime
from pathlib import Path

from common import (
    SafetyRefusal,
    assert_writes_confined,
    cell_ref,
    cell_iso,
    classify_format,
    open_workbook,
    sha256_file,
    za_date,
    za_number,
)

SCRIPT_VERSION = "1.0.0"
EXTRACTED_AT_FORMAT = "%Y-%m-%dT%H:%M:%S"


def slugify(text):
    """Sheet name -> stable table slug: lowercase alnum runs joined by _."""
    cleaned = []
    for ch in str(text).lower():
        cleaned.append(ch if (ch.isalnum() and ch.isascii()) else "_")
    slug = "".join(cleaned)
    while "__" in slug:
        slug = slug.replace("__", "_")
    return slug.strip("_") or "sheet"


def header_slug(text, index):
    """Header cell -> sqlite column slug (empty headers get col_<n>)."""
    if text is None or not str(text).strip():
        return "col_%d" % (index + 1)
    slug = slugify(str(text))
    return slug or "col_%d" % (index + 1)


def _is_pivot_cache_sheet(worksheet):
    """Pivot/cache sheets: name heuristic plus any pivot table part."""
    name = (worksheet.title or "").lower()
    if "pivot" in name or "cache" in name:
        return True
    pivots = []
    try:
        pivots = list(worksheet.pivot_tables or [])
    except Exception:
        pivots = []
    if not pivots:
        try:
            pivots = list(worksheet._pivots or [])
        except Exception:
            pivots = []
    return bool(pivots)


def coerce_cell(value):
    """Coerce one cell -> (stored, quarantine_reason|None).

    True numerics pass through; dates -> ISO; ZA text numerics parse; text
    dates parse DD/MM with ambiguity quarantined (never guess); formulas
    surface verbatim; anything unparseable quarantines with its reason.
    """
    if value is None:
        return None, None
    if isinstance(value, bool):
        return None, "unparseable_value"
    if isinstance(value, (int, float)):
        return float(value), None
    if isinstance(value, (datetime, date)):
        iso = cell_iso(value)
        if iso is None:
            return None, "unparseable_date"
        return iso, None
    text = str(value)
    if text.startswith("="):
        return text, None  # formulas surface as formulas, never cached values
    if not text.strip():
        return None, None
    number = za_number(text)
    if number is not None:
        return number, None
    iso, ambiguous = za_date(text)
    if ambiguous:
        return None, "ambiguous_date"
    if iso is not None:
        return iso, None
    if _date_like(text):
        return None, "unparseable_date"
    if _numeric_like(text):
        return None, "unparseable_number"  # never guess a locale the core refuses
    return text, None


_DATE_LIKE = re.compile(r"\d{1,2}[-/]\d{1,2}[-/]\d{2,4}")


def _date_like(text):
    return bool(_DATE_LIKE.search(text))


def _numeric_like(text):
    """Numeric-shaped text (digits with locale markers dot/comma/NBSP/R)."""
    body = text
    if body.startswith("R"):
        body = body[1:]
    body = body.replace("\u00a0", "").replace(" ", "")
    if not re.fullmatch(r"[+-]?[\d.,]+", body):
        return False
    return re.search(r"\d", body) is not None


def extract_workbook(path, db_path, log=print):
    """Extract one workbook into db_path; returns (sheets_written, quarantines)."""
    path = Path(path)
    token = classify_format(path)
    if token in ("xlsm", "xlsb"):
        log("skip %s: metadata-only inventory (%s), macros never executed"
            % (path, token))
        return 0, 0
    if token == "csv":
        raise SafetyRefusal(
            "csv workbooks open through open_csv; not extracted: %s" % path)
    workbook = open_workbook(path)
    try:
        digest = sha256_file(path)
        extracted_at = time.strftime(EXTRACTED_AT_FORMAT)
        conn = sqlite3.connect(str(db_path))
        try:
            cur = conn.cursor()
            # re-extract wipes only this workbook's own sheets' quarantines;
            # other workbooks' rows in a reused db survive
            own = [ws.title for ws in workbook.worksheets]
            if own:
                cur.execute("DELETE FROM quarantine WHERE sheet IN (%s)"
                            % ",".join("?" for _ in own), own)
            cur.execute(
                "CREATE TABLE IF NOT EXISTS _sheet_names ("
                " sheet_slug TEXT PRIMARY KEY, sheet TEXT)")
            slugs = {}
            total_q = 0
            for worksheet in workbook.worksheets:
                sheet_name = worksheet.title
                if _is_pivot_cache_sheet(worksheet):
                    log("sheet %r skipped: pivot/cache (cache_only); extract the "
                        "source table instead" % sheet_name)
                    continue
                rows = [list(r) for r in worksheet.iter_rows(values_only=True)]
                min_row = worksheet.min_row or 1
                header_idx = _detect_header_row(rows)
                if header_idx is None:
                    header_idx = 0
                rows = rows[: _region_end(rows, header_idx)]
                if not rows or header_idx >= len(rows):
                    continue
                header = rows[header_idx]
                width = max((len(r) for r in rows), default=0)
                header = (list(header) + [None] * width)[:width]
                cols = [header_slug(h, i) for i, h in enumerate(header)]
                slug = slugify(sheet_name)
                base = slug
                n = 2
                while slug in slugs.values() or _table_exists(cur, slug):
                    slug = "%s_%d" % (base, n)
                    n += 1
                slugs[sheet_name] = slug
                cur.execute("INSERT OR REPLACE INTO _sheet_names "
                            "(sheet_slug, sheet) VALUES (?,?)", (slug, sheet_name))
                col_defs = ", ".join('"%s"' % c for c in cols)
                cur.execute('DROP TABLE IF EXISTS "%s"' % slug)
                cur.execute('CREATE TABLE "%s" (%s)' % (slug, col_defs))
                quarantines = []
                placed = []
                for k, row in enumerate(rows[header_idx + 1:], start=header_idx + 1):
                    r_idx = min_row + k
                    cells = (list(row) + [None] * width)[:width]
                    stored = []
                    for c_idx, value in enumerate(cells):
                        stored_value, reason = coerce_cell(value)
                        if reason is not None:
                            raw = "" if value is None else str(value)
                            quarantines.append(
                                (sheet_name, cell_ref(r_idx, c_idx + 1), raw, reason))
                        stored.append(stored_value)
                    placed.append(stored)
                placeholders = ", ".join("?" for _ in cols)
                cur.executemany(
                    'INSERT INTO "%s" (%s) VALUES (%s)'
                    % (slug, ", ".join('"%s"' % c for c in cols), placeholders),
                    [tuple(r) for r in placed])
                cur.executemany(
                    "INSERT INTO quarantine (sheet, cell, raw, reason) "
                    "VALUES (?,?,?,?)", quarantines)
                total_q += len(quarantines)
                log("sheet %r -> table %s (%d rows, %d quarantined)"
                    % (sheet_name, slug, len(placed), len(quarantines)))
            cur.execute(
                "INSERT INTO _extracts (sha256, extracted_at, script_version) "
                "VALUES (?,?,?)", (digest, extracted_at, SCRIPT_VERSION))
            conn.commit()
            return len(slugs), total_q
        finally:
            conn.close()
    finally:
        workbook.close()


def _region_end(rows, header_idx=0):
    """Contiguous non-empty region after the header row; stop at first blank row."""
    end = header_idx + 1
    for r_idx in range(header_idx + 1, len(rows)):
        row = rows[r_idx]
        if all(c is None or (isinstance(c, str) and not c.strip()) for c in row):
            break
        end = r_idx + 1
    return end


def _detect_header_row(rows, cap_rows=25):
    """Index of the field header row among the sheet-top rows, or None.

    Mirrors index_scan.detect_header_row (AGENTS.md:97-99 shapes): a row
    qualifies when it holds >= 2 non-empty cells, >= 2 distinct string cells
    with unique values, and strings are at least half the non-empty cells.
    Merged-header blocks (anchor cell alone in its row) and single-cell junk
    rows above Paste-TB-style raw tabs do not qualify, so the field row below
    them wins; formula text never counts as a label.
    """
    for r_idx, row in enumerate(rows[:cap_rows]):
        cells = [(c, v) for c, v in enumerate(row)
                 if v is not None and not (isinstance(v, str) and not v.strip())]
        if len(cells) < 2:
            continue
        strings = [(c, v) for c, v in cells
                   if isinstance(v, str) and not v.startswith("=")]
        texts = [str(v) for c, v in strings]
        if len(strings) < 2:
            continue
        if len(set(texts)) != len(texts):
            continue
        if len(strings) * 2 < len(cells):
            continue
        return r_idx
    return None


def _table_exists(cur, slug):
    cur.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (slug,))
    return cur.fetchone() is not None


def run(args):
    db = Path(args.db)
    db = db if db.is_absolute() else Path.cwd() / db
    resolved = db.resolve()
    if "state" not in [p.name for p in resolved.parents]:
        raise SafetyRefusal("writes confined to state/: %s is outside state/" % db)
    workbooks = [Path(p) for p in args.workbooks]
    assert_writes_confined([db], workbooks)
    db.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(db))
    conn.execute(
        "CREATE TABLE IF NOT EXISTS _extracts ("
        " sha256 TEXT, extracted_at TEXT, script_version TEXT)")
    conn.execute(
        "CREATE TABLE IF NOT EXISTS quarantine ("
        " sheet TEXT, cell TEXT, raw TEXT, reason TEXT)")
    conn.execute(
        "CREATE TABLE IF NOT EXISTS _sheet_names ("
        " sheet_slug TEXT PRIMARY KEY, sheet TEXT)")
    conn.commit()
    conn.close()
    total_sheets = 0
    total_q = 0
    for path in workbooks:
        sheets, q = extract_workbook(path, db)
        total_sheets += sheets
        total_q += q
    print("extracted %d sheet(s) from %d workbook(s) into %s; %d quarantined"
          % (total_sheets, len(workbooks), db, total_q))
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(prog="extract_to_db")
    parser.add_argument("workbooks", nargs="+")
    parser.add_argument("--db", default="state/absorbed.sqlite")
    parser.set_defaults(fn=run)
    args = parser.parse_args(argv)
    try:
        return args.fn(args)
    except SafetyRefusal as exc:
        print("refused: %s" % exc, file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
