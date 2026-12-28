#!/usr/bin/env python3
"""dupes_deep — duplicate and re-capture detection on read-layer rows.

Story S3: `python smart-functions/dupes_deep.py <source> [--key COL]
[--sheet NAME] [--fields COL,COL,...] [--threshold 0.9] [--window N] [--json]`.

Three classes, flag-only (the tool never merges, deletes or rewrites
anything — AGENTS.md fuzzy findings FLAG-ONLY):
- same-key duplicates: data rows sharing a declared --key value;
- cross-key twins (re-capture class): rows with DIFFERENT keys whose declared
  --fields set matches after normalization; similarity = matched fields /
  declared fields >= --threshold -> FLAGGED pair with full provenance;
- full-row duplicates: exact full-row duplicates only, when no --key is
  declared (no --key -> no key classes at all).

--window N restricts the twin search to a recent window; the same-key scan
always covers the full sheet. Row-window = tail N data rows (header-excluded)
participate in twin search. Date-window: when a declared --fields/--key column
holds dates only (every non-null value parses via za_date/cell_iso
post-normalization), twin search covers rows whose date ranks among the N
most recent distinct dates in the sheet (ties included, N counts distinct
dates). Out-of-window twins are not searched — reported as a documented
limit, never silently dropped.

Fail-closed (diff_headers_schema.py:8-11 precedent): invalid input (absent
sheet, missing column, unreadable source, bad flags) exits 2 with a refusal
on stderr, never a silent empty report; findings themselves exit 0.
"""
import argparse
import csv as _csv
import json
import sqlite3
import sys
from datetime import date, datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    SafetyRefusal,
    cell_iso,
    cell_ref,
    coerce_cell,
    evidence_object,
    norm_text,
    open_csv,
    open_workbook,
    provenance,
    za_date,
)
from extract_to_db import _detect_header_row  # noqa: E402  (header detection seam)


def column_index(headers, name):
    """Header column index for declared COL (exact, then normalized match)."""
    for idx, header in enumerate(headers):
        if header is not None and str(header) == name:
            return idx
    for idx, header in enumerate(headers):
        if header is None:
            continue
        if norm_text(str(header)) == norm_text(name):
            return idx
    raise SafetyRefusal("column %r not found in header row" % name)


def field_equal(a, b):
    """One declared field matches after normalization (None==None matches)."""
    if a is None and b is None:
        return True
    if (a is None) != (b is None):
        return False
    if isinstance(a, bool) or isinstance(b, bool):
        return isinstance(a, bool) and isinstance(b, bool) and a == b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return float(a) == float(b)
    if isinstance(a, str) and isinstance(b, str):
        return norm_text(a) == norm_text(b)
    if isinstance(a, (date, datetime)) or isinstance(b, (date, datetime)):
        iso_a = cell_iso(a) if isinstance(a, (date, datetime)) else None
        iso_b = cell_iso(b) if isinstance(b, (date, datetime)) else None
        return iso_a is not None and iso_a == iso_b
    return False


def canonical(value):
    """Comparable canonical form of a cell for full-row grouping."""
    if value is None:
        return ("none",)
    if isinstance(value, bool):
        return ("bool", value)
    if isinstance(value, (int, float)):
        return ("num", float(value))
    if isinstance(value, str):
        return ("text", norm_text(value))
    if isinstance(value, (date, datetime)):
        return ("date", cell_iso(value))
    return ("raw", norm_text(str(value)))


def cell_of(row_no, col_no):
    """1-based sheet row/col -> Excel cell ref."""
    return cell_ref(row_no, col_no)


class SheetRows:
    """Read-layer rows: header index, headers, data rows with sheet locations."""

    def __init__(self, rows, sheet_label, header_idx):
        width = max((len(r) for r in rows), default=0)
        self.rows = [list(r) + [None] * (width - len(r)) for r in rows]
        self.header_idx = header_idx
        self.headers = [str(v) if v is not None else "" for v in self.rows[header_idx]]
        self.data = []
        for r_idx in range(header_idx + 1, len(self.rows)):
            row_no = r_idx + 1  # 1-based sheet row
            self.data.append({
                "row": self.rows[r_idx],
                "ref": cell_of(row_no, 1),
                "row_no": row_no,
            })
        self.sheet_label = sheet_label


def read_workbook_sheet(source, sheet_name):
    workbook = open_workbook(source)
    try:
        if sheet_name is None:
            sheet_name = workbook.sheetnames[0]
        if sheet_name not in workbook.sheetnames:
            raise SafetyRefusal("sheet %r not found in %s" % (sheet_name, source))
        ws = workbook[sheet_name]
        base_row = ws.min_row or 1
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
    finally:
        workbook.close()
    header_idx = _detect_header_row(rows)
    if header_idx is None:
        raise SafetyRefusal("no header row detected on sheet %r" % sheet_name)
    sheet = SheetRows(rows, sheet_name, header_idx)
    for offset, entry in enumerate(sheet.data):
        entry["row_no"] = base_row + header_idx + 1 + offset
        entry["ref"] = cell_of(entry["row_no"], 1)
    return sheet


def read_csv_sheet(source):
    handle, reader = open_csv(source)
    rows = []
    try:
        for row in reader:
            rows.append(list(row))
    finally:
        handle.close()
    header_idx = _detect_header_row(rows)
    if header_idx is None:
        raise SafetyRefusal("no header row detected in csv %s" % source)
    return SheetRows(rows, Path(source).name, header_idx)


def read_sqlite_sheet(source, sheet_name):
    uri = "file:%s?mode=ro" % str(Path(source).as_posix()).replace("?", "%3f")
    conn = sqlite3.connect(uri, uri=True)
    try:
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'")
        tables = [r[0] for r in cur.fetchall()]
        if sheet_name is None:
            sheet_name = tables[0] if tables else None
        if sheet_name is None or sheet_name not in tables:
            raise SafetyRefusal("table %r not found in %s" % (sheet_name, source))
        cur.execute('PRAGMA table_info("%s")' % sheet_name.replace('"', '""'))
        cols = [r[1] for r in cur.fetchall()]
        cur.execute('SELECT * FROM "%s" ORDER BY rowid' % sheet_name.replace('"', '""'))
        data = cur.fetchall()
    finally:
        conn.close()
    rows = [cols] + [list(r) for r in data]
    header_idx = 0
    sheet = SheetRows(rows, sheet_name, header_idx)
    # sqlite headers are the declared columns; data rows keep their location
    return sheet


def load_sheet(source, sheet_name):
    source = Path(source)
    if not source.is_file():
        raise SafetyRefusal("unreadable source %s" % source)
    suffix = source.suffix.lower()
    if suffix == ".csv":
        return read_csv_sheet(source)
    if suffix == ".sqlite" or suffix == ".db":
        return read_sqlite_sheet(source, sheet_name)
    return read_workbook_sheet(source, sheet_name)


# --------------------------------------------------------------------------
# duplicate classes
# --------------------------------------------------------------------------

def _evidence_for_rows(rows, source_cell, check_passed=True):
    """Code-derived evidence for a duplicate finding over its member rows."""
    reason = None
    ambiguous = False
    for row in rows:
        for value in row:
            _stored, r = coerce_cell(value)
            if r == "ambiguous_date":
                ambiguous = True
                reason = r
                break
            if r == "error_literal" and reason is None:
                reason = r
        if ambiguous:
            break
    return evidence_object(
        source_cell=source_cell,
        check_passed=(check_passed and reason is None),
        parse_ambiguous=ambiguous,
        reason_code=reason,
    )


def same_key_duplicates(sheet, key_idx):
    """Data rows sharing a declared key value (full sheet, window-independent)."""
    groups = {}
    order = []
    for entry in sheet.data:
        value = entry["row"][key_idx] if key_idx < len(entry["row"]) else None
        text = norm_text(value) if value is not None else ""
        if not text:
            continue  # undeclared/blank key: not a duplicate key claim
        if text not in groups:
            groups[text] = {"raw": value, "members": []}
            order.append(text)
        groups[text]["members"].append(entry)
    findings = []
    for text in order:
        members = groups[text]["members"]
        if len(members) > 1:
            rows = [provenance(sheet.sheet_label, m["ref"]) for m in members]
            findings.append({
                "key": describe_value(groups[text]["raw"]),
                "count": len(members),
                "rows": rows,
                "evidence": _evidence_for_rows(
                    [m["row"] for m in members], rows[0]),
            })
    return findings


def full_row_duplicates(sheet):
    groups = {}
    order = []
    for entry in sheet.data:
        canon = tuple(canonical(v) for v in entry["row"])
        if canon not in groups:
            groups[canon] = []
            order.append(canon)
        groups[canon].append(entry)
    findings = []
    for canon in order:
        members = groups[canon]
        if len(members) > 1:
            rows = [provenance(sheet.sheet_label, m["ref"]) for m in members]
            findings.append({
                "count": len(members),
                "rows": rows,
                "evidence": _evidence_for_rows(
                    [m["row"] for m in members], rows[0]),
            })
    return findings


def date_iso_of(value):
    """Clean ISO date for a cell, or None (unparseable/ambiguous is not clean)."""
    if value is None:
        return None
    if isinstance(value, (date, datetime)):
        iso = cell_iso(value)
        return iso if isinstance(iso, str) else None
    if isinstance(value, str):
        iso, ambiguous = za_date(value)
        if ambiguous or iso is None:
            return None
        return iso
    return None


def declared_date_column(sheet, field_idxs, key_idx):
    """First declared column whose non-null values all parse as dates."""
    candidates = list(field_idxs) + ([key_idx] if key_idx is not None else [])
    for idx in candidates:
        values = [e["row"][idx] for e in sheet.data
                  if idx < len(e["row"]) and e["row"][idx] is not None]
        if not values:
            continue
        if all(date_iso_of(v) is not None for v in values):
            return idx
    return None


def window_entries(sheet, window_n, field_idxs, key_idx):
    """Data rows participating in twin search under --window N."""
    if window_n is None:
        return sheet.data, None
    date_idx = declared_date_column(sheet, field_idxs, key_idx)
    if date_idx is not None:
        dated = []
        for e in sheet.data:
            value = e["row"][date_idx] if date_idx < len(e["row"]) else None
            iso = date_iso_of(value)
            if iso is not None:
                dated.append((iso, e))
        distinct = sorted({iso for iso, _ in dated}, reverse=True)[:window_n]
        keep = {iso for iso in distinct}
        selected = [e for iso, e in dated if iso in keep]
        return selected, {"mode": "date", "column": sheet.headers[date_idx] if date_idx < len(sheet.headers) else str(date_idx)}
    tail = sheet.data[-window_n:] if window_n < len(sheet.data) else sheet.data
    return tail, {"mode": "row"}


def twin_pairs(sheet, key_idx, field_idxs, threshold, window_n):
    """Cross-key twins: different keys, declared fields matched after normalization."""
    if not field_idxs or key_idx is None:
        return [], None
    selected, window_info = window_entries(sheet, window_n, field_idxs, key_idx)
    headers = sheet.headers
    pairs = []
    for i in range(len(selected)):
        for j in range(i + 1, len(selected)):
            row_a = selected[i]["row"]
            row_b = selected[j]["row"]
            key_a = row_a[key_idx] if key_idx < len(row_a) else None
            key_b = row_b[key_idx] if key_idx < len(row_b) else None
            norm_a = norm_text(key_a) if key_a is not None else ""
            norm_b = norm_text(key_b) if key_b is not None else ""
            if not norm_a or not norm_b or norm_a == norm_b:
                continue  # same-key class (or undeclared key): not cross-key twins
            matched = {}
            matched_count = 0
            for idx in field_idxs:
                va = row_a[idx] if idx < len(row_a) else None
                vb = row_b[idx] if idx < len(row_b) else None
                if field_equal(va, vb):
                    matched_count += 1
                    col_name = headers[idx] if idx < len(headers) else str(idx)
                    matched[col_name] = va
            similarity = matched_count / len(field_idxs)
            if similarity >= threshold:
                pairs.append({
                    "row_a": provenance(sheet.sheet_label, selected[i]["ref"]),
                    "row_b": provenance(sheet.sheet_label, selected[j]["ref"]),
                    "key_a": key_a,
                    "key_b": key_b,
                    "similarity": round(similarity, 6),
                    "matched": matched_count,
                    "declared": len(field_idxs),
                    "matched_fields": matched,
                    "evidence": _evidence_for_rows(
                        [selected[i]["row"], selected[j]["row"]],
                        provenance(sheet.sheet_label, selected[i]["ref"])),
                })
    window_info_out = None
    if window_n is not None:
        window_info_out = dict(window_info)
        window_info_out["n"] = window_n
        window_info_out["participating_rows"] = len(selected)
    return pairs, window_info_out


# --------------------------------------------------------------------------
# report
# --------------------------------------------------------------------------

def describe_value(value):
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def render_human(result):
    lines = []
    for finding in result.get("same_key_duplicates") or []:
        lines.append("same-key duplicate key %r x%d: %s" % (
            finding["key"], finding["count"], ", ".join(finding["rows"])))
    for finding in result.get("full_row_duplicates") or []:
        lines.append("full-row duplicate x%d: %s" % (
            finding["count"], ", ".join(finding["rows"])))
    for pair in result.get("twins") or []:
        fields = ", ".join("%s=%s" % (col, describe_value(val))
                           for col, val in sorted(pair["matched_fields"].items()))
        lines.append("twin %s ~ %s similarity %.2f (%d/%d fields) matched %s" % (
            pair["row_a"], pair["row_b"], pair["similarity"],
            pair["matched"], pair["declared"], fields))
    window = result.get("window")
    if window:
        mode = window.get("mode")
        lines.append("window %s N=%s: twins outside window not searched (%d rows participate)" % (
            mode, window.get("n"), window.get("participating_rows", 0)))
    if not lines:
        lines.append("no duplicate classes found")
    return lines


def run(args):
    if args.threshold < 0 or args.threshold > 1:
        raise SafetyRefusal("threshold must be within [0, 1], got %r" % args.threshold)
    if args.window is not None and args.window < 1:
        raise SafetyRefusal("window must be >= 1 row/date, got %r" % args.window)
    source = Path(args.source)
    sheet = load_sheet(source, args.sheet)
    headers = sheet.headers
    key_idx = column_index(headers, args.key) if args.key else None
    field_idxs = []
    if args.fields:
        for name in [f.strip() for f in args.fields.split(",") if f.strip()]:
            field_idxs.append(column_index(headers, name))
    result = {
        "source": str(source),
        "sheet": sheet.sheet_label,
        "key": args.key,
        "fields": [f.strip() for f in args.fields.split(",") if f.strip()] if args.fields else [],
        "threshold": args.threshold,
        "window": None,
        "same_key_duplicates": [],
        "full_row_duplicates": [],
        "twins": [],
    }
    if args.key:
        result["same_key_duplicates"] = same_key_duplicates(sheet, key_idx)
        pairs, window_info = twin_pairs(sheet, key_idx, field_idxs, args.threshold, args.window)
        result["twins"] = pairs
        result["window"] = window_info
    else:
        result["full_row_duplicates"] = full_row_duplicates(sheet)
    if args.json:
        print(json.dumps(result, indent=2, default=str))
    else:
        for line in render_human(result):
            print(line)
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(prog="dupes_deep")
    parser.add_argument("source", help="workbook, csv or sqlite source")
    parser.add_argument("--key", default=None, help="declared key column")
    parser.add_argument("--sheet", default=None, help="sheet (default first)")
    parser.add_argument("--fields", default=None, help="declared field columns COL,COL,...")
    parser.add_argument("--threshold", type=float, default=0.9)
    parser.add_argument("--window", type=int, default=None)
    parser.add_argument("--json", action="store_true")
    parser.set_defaults(fn=run)
    args = parser.parse_args(argv)
    try:
        return args.fn(args)
    except SafetyRefusal as exc:
        print("refused: %s" % exc, file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
