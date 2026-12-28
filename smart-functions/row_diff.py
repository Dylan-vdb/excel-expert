#!/usr/bin/env python3
"""row_diff — semantic row-level diff between two versions of a keyed table.

Contract S2: `python smart-functions/row_diff.py <versionA> <versionB>
--key COL [--key COL2 ...] [--sheet NAME] [--flag-col COL]... [--ignore COL]...
[--tolerance 0.01] [--json]`

Sources are anything the read layer opens: two workbooks (+ `--sheet`), two
sheets of one workbook (`--sheet NAME` diffs NAME against the next tab in tab
order), two sqlite tables, or a snapshot vs a live file. Read-only by
construction: the diff never writes either source; locked/cloud_sync sources
are copy-then-work scratch removed afterwards.

Buckets: NEW (key only in B) / DROPPED (key only in A) / CHANGED (same key,
>=1 differing field; WHICH fields old -> new with cell provenance both sides)
/ FLAG-FLIPPED (declared non-ignored --flag-col value changed old -> new;
precedence FLAG-FLIPPED > CHANGED > SAME, one bucket per key) / SAME.
Exact-key matching v1 only. Keys and fields compare after the parser's own
normalization (text via norm_text NBSP/whitespace/casefold, numeric within
--tolerance, dates post-normalization ISO epoch-aware; number-vs-text CHANGED,
None==None same, None-vs-value changed).

Fail-closed (diff_headers_schema.py:8-11 precedent): invalid input — no
--key, absent sheet, unreadable source, key column missing from the column
intersection — exits 2 with a refusal, never a silent empty report; success
exits 0 regardless of buckets (story S2 CLI has no --strict). Exceptions-only
report by default (SAME suppressed); --json carries every bucket for pipelines.
"""
import argparse
import json
import shutil
import sqlite3
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    SafetyRefusal, cell_iso, cell_ref, classify_format, coerce_cell,
    evidence_from_reason, evidence_object, load_index, norm_text, open_csv,
    open_workbook,
)

RESERVED_TABLES = ("_extracts", "quarantine", "_sheet_names")
SQLITE_SUFFIXES = (".sqlite", ".db")


# --------------------------------------------------------------------------
# safety: copy-then-work before any open (locked / cloud_sync sources)
# --------------------------------------------------------------------------

def lock_states(source, index):
    wanted = str(Path(source).resolve())
    return [sheet.get("lock_state")
            for sheet in index.get("sheets") or []
            if sheet.get("path") == wanted]


def copy_then_work(source, index):
    source = Path(source)
    states = lock_states(source, index)
    if not any(state in ("locked", "cloud_sync") for state in states):
        return source, None
    scratch_dir = Path(tempfile.mkdtemp(prefix="rowdiff-copy-"))
    scratch = scratch_dir / source.name
    try:
        shutil.copyfile(str(source), str(scratch))
    except OSError as exc:
        shutil.rmtree(scratch_dir, ignore_errors=True)
        raise SafetyRefusal("copy-then-work failed for %s (%s)" % (source, exc))
    return scratch, scratch_dir


def load_index_or_refuse(path="absorbed-sheets.json"):
    try:
        return load_index(path)
    except Exception as exc:
        raise SafetyRefusal("index unreadable: %s (%s)" % (path, exc))


# --------------------------------------------------------------------------
# compare primitives
# --------------------------------------------------------------------------

def _iso_or_none(value):
    iso = cell_iso(value)
    return iso if isinstance(iso, str) else None


def cell_equal(a, b, tolerance):
    """Field/flag compare rules: numeric within tolerance, text after norm_text."""
    if a is None or b is None:
        return a is None and b is None
    a_bool = isinstance(a, bool)
    b_bool = isinstance(b, bool)
    if a_bool or b_bool:
        return a_bool and b_bool and a == b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(float(a) - float(b)) <= tolerance
    if isinstance(a, str) and isinstance(b, str):
        return norm_text(a) == norm_text(b)
    a_iso = _iso_or_none(a)
    b_iso = _iso_or_none(b)
    if a_iso is not None and b_iso is not None:
        return norm_text(a_iso) == norm_text(b_iso)
    return False


def cell_evidence(source_cell, a, b, tolerance=0.01, passed=None):
    """Code-derived evidence for a compared pair of cells."""
    for value in (a, b):
        _stored, reason = coerce_cell(value)
        if reason in ("ambiguous_date", "error_literal", "numeric_coercion",
                      "unparseable_numeric", "unparseable_date"):
            return evidence_from_reason(source_cell or None, reason)
    ok = cell_equal(a, b, tolerance) if passed is None else passed
    return evidence_object(source_cell=source_cell or None, check_passed=ok)


def display(value):
    if value is None:
        return "(empty)"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


# --------------------------------------------------------------------------
# sources -> (label, columns, rows) rows: list of {col: (value, ref)}
# --------------------------------------------------------------------------

def classify_source(path):
    path = Path(path)
    if path.suffix.lower() in SQLITE_SUFFIXES:
        return "sqlite"
    token = classify_format(path)
    if token == "csv":
        return "csv"
    if token == "xlsb":
        raise SafetyRefusal(
            ".xlsb stays metadata-only zip inventory, not diffed: %s" % path)
    if token in ("xlsx", "xlsm"):
        return "workbook"
    try:
        with open(path, "rb") as handle:
            magic = handle.read(16)
    except OSError as exc:
        raise SafetyRefusal("unreadable source: %s (%s)" % (path, exc))
    if magic.startswith(b"SQLite format 3\x00"):
        return "sqlite"
    raise SafetyRefusal("unsupported source format: %s" % path)


def workbook_sheetnames(path):
    workbook = open_workbook(path)
    try:
        return list(workbook.sheetnames)
    finally:
        workbook.close()


def workbook_grid(path, sheet_name):
    workbook = open_workbook(path)
    try:
        if sheet_name not in workbook.sheetnames:
            raise SafetyRefusal("workbook has no sheet %r (have: %s)"
                                % (sheet_name, ", ".join(workbook.sheetnames)))
        ws = workbook[sheet_name]
        rows = [list(row) for row in ws.iter_rows(values_only=True)]
    finally:
        workbook.close()
    return rows


def csv_grid(path):
    handle, reader = open_csv(path)
    try:
        return [[cell for cell in row] for row in reader]
    finally:
        handle.close()


def _header_index(rows):
    from extract_to_db import _detect_header_row, _region_end
    header_idx = _detect_header_row(rows)
    if header_idx is None:
        return 0, len(rows)
    return header_idx, _region_end(rows, header_idx)


def grid_rows_to_records(rows_raw, header_idx, end, label):
    """Header columns + data rows -> ({col: (value, ref)}, rowref)."""
    header = rows_raw[header_idx] if rows_raw else []
    columns = []
    seen = {}
    for c_idx, cell in enumerate(header):
        name = "" if cell is None else str(cell).strip()
        if not name:
            name = "col_%d" % (c_idx + 1)
        if name in seen:
            seen[name] += 1
            name = "%s_%d" % (name, seen[name])
        else:
            seen[name] = 1
        columns.append(name)
    rows = []
    for r_idx in range(header_idx + 1, end):
        raw = rows_raw[r_idx] if r_idx < len(rows_raw) else []
        rec = {}
        for c_idx, name in enumerate(columns):
            value = raw[c_idx] if c_idx < len(raw) else None
            ref = "%s!%s" % (label, cell_ref(r_idx + 1, c_idx + 1))
            rec[name] = (value, ref)
        rows.append(rec)
    return columns, rows


def _sqlite_connect(path):
    path = Path(path)
    if not path.is_file():
        raise SafetyRefusal("no such source: %s" % path)
    from urllib.request import pathname2url
    uri = "file:%s?mode=ro" % pathname2url(str(path.resolve()))
    try:
        conn = sqlite3.connect(uri, uri=True)
        conn.execute("SELECT 1")
    except sqlite3.Error as exc:
        raise SafetyRefusal("unreadable sqlite source: %s (%s)" % (path, exc))
    return conn


def _sqlite_data_tables(conn):
    cur = conn.cursor()
    cur.execute("SELECT name FROM sqlite_master WHERE type='table' "
                "AND name NOT LIKE 'sqlite_%' AND name NOT IN "
                "('_extracts','quarantine','_sheet_names') ORDER BY name")
    return [row[0] for row in cur.fetchall()]


def _sqlite_slug_for_sheet(conn, sheet_name):
    cur = conn.cursor()
    cur.execute("SELECT sheet_slug FROM _sheet_names WHERE sheet=?", (sheet_name,))
    row = cur.fetchone()
    if row is None:
        raise SafetyRefusal("no sheet %r in source metadata" % sheet_name)
    return row[0]


def _sqlite_original_name(conn, slug):
    cur = conn.cursor()
    cur.execute("SELECT sheet FROM _sheet_names WHERE sheet_slug=?", (slug,))
    row = cur.fetchone()
    return row[0] if row else slug


def sqlite_sources(path, sheet_arg):
    """-> {slug: (label, columns, rows)} for one sqlite source."""
    conn = _sqlite_connect(path)
    try:
        has_meta = False
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='_sheet_names'")
        has_meta = cur.fetchone() is not None
        if sheet_arg:
            if not has_meta:
                raise SafetyRefusal(
                    "db lacks _sheet_names metadata: %s" % path)
            slug = _sqlite_slug_for_sheet(conn, sheet_arg)
            tables = [slug]
        else:
            tables = _sqlite_data_tables(conn)
        out = {}
        for slug in tables:
            cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?", (slug,))
            if cur.fetchone() is None:
                raise SafetyRefusal("table %r missing from source" % slug)
            cur.execute('PRAGMA table_info("%s")' % slug.replace('"', '""'))
            cols = [row[1] for row in cur.fetchall()]
            label = _sqlite_original_name(conn, slug) if has_meta else slug
            cur.execute('SELECT rowid, * FROM "%s"' % slug.replace('"', '""'))
            rows = []
            for rowid, *values in cur.fetchall():
                rec = {}
                for c_idx, name in enumerate(cols):
                    value = values[c_idx] if c_idx < len(values) else None
                    ref = "%s!rowid=%d" % (label, rowid)
                    rec[name] = (value, ref)
                rows.append(rec)
            out[slug] = (label, list(cols), rows)
        return out
    finally:
        conn.close()


def _warn_pivot_cache(path, sheet_name):
    from extract_to_db import _is_pivot_cache_sheet
    workbook = open_workbook(path)
    try:
        ws = workbook[sheet_name]
        if _is_pivot_cache_sheet(ws):
            print("warning: sheet %r is a pivot/cache sheet; source-table "
                  "advice follows, diff proceeds read-only" % sheet_name,
                  file=sys.stderr)
    finally:
        workbook.close()


def read_workbook_source(path, sheet_name):
    _warn_pivot_cache(path, sheet_name)
    rows_raw = workbook_grid(path, sheet_name)
    header_idx, end = _header_index(rows_raw)
    label = sheet_name
    columns, rows = grid_rows_to_records(rows_raw, header_idx, end, label)
    return label, columns, rows


def read_csv_source(path):
    rows_raw = csv_grid(path)
    header_idx, end = _header_index(rows_raw)
    label = Path(path).stem
    columns, rows = grid_rows_to_records(rows_raw, header_idx, end, label)
    return label, columns, rows


def pair_sheets(orig_a, orig_b, path_a, path_b, sheet_arg):
    """Resolve (sheetA, sheetB) for workbook sources (decided pairing rules)."""
    token_a = classify_source(path_a)
    token_b = classify_source(path_b)
    same = Path(orig_a).resolve() == Path(orig_b).resolve()
    if token_a == "csv" or token_b == "csv":
        if sheet_arg:
            raise SafetyRefusal("csv sources have no sheets: --sheet %r" % sheet_arg)
        return None, None
    if token_a == "sqlite" or token_b == "sqlite":
        return None, None
    names_a = workbook_sheetnames(path_a)
    names_b = workbook_sheetnames(path_b)
    if sheet_arg:
        if sheet_arg not in names_a:
            raise SafetyRefusal("versionA has no sheet %r (have: %s)"
                                % (sheet_arg, ", ".join(names_a)))
        if same:
            if sheet_arg not in names_b:
                raise SafetyRefusal("workbook has no sheet %r (have: %s)"
                                    % (sheet_arg, ", ".join(names_b)))
            pos = names_b.index(sheet_arg)
            if pos + 1 >= len(names_b):
                raise SafetyRefusal("sheet %r is the last tab; no next tab to diff against"
                                    % sheet_arg)
            return sheet_arg, names_b[pos + 1]
        if sheet_arg not in names_b:
            raise SafetyRefusal("versionB has no sheet %r (have: %s)"
                                % (sheet_arg, ", ".join(names_b)))
        return sheet_arg, sheet_arg
    if same:
        raise SafetyRefusal("versionA and versionB are the same workbook; --sheet NAME picks the second tab")
    return names_a[0], names_b[0]


# --------------------------------------------------------------------------
# diff engine
# --------------------------------------------------------------------------

def norm_scalar(value):
    if value is None:
        return None
    if isinstance(value, bool):
        return ("bool", value)
    if isinstance(value, (int, float)):
        return ("num", float(value))
    if isinstance(value, str):
        return ("text", norm_text(value))
    iso = _iso_or_none(value)
    if iso is not None:
        return ("date", norm_text(iso))
    return ("other", norm_text(str(value)))


def norm_key(record, key_cols):
    return tuple(norm_scalar(record[c][0]) if c in record else None
                 for c in key_cols)


def index_side(rows, key_cols, label, warnings):
    index = {}
    order = []
    for rec in rows:
        missing = [c for c in key_cols if c not in rec]
        if missing:
            raise SafetyRefusal("key column(s) missing from %s headers: %s"
                                % (label, ", ".join(missing)))
        kt = norm_key(rec, key_cols)
        if kt in index:
            warnings.append("duplicate key %r in %s: later rows unresolved"
                            % (tuple(display(rec[c][0]) for c in key_cols), label))
            continue
        index[kt] = rec
        order.append(kt)
    return index


def diff_pair(label_a, label_b, rows_a, rows_b, key_cols, flag_cols,
              ignore_cols, tolerance, warnings, drift_log, cols_a=None, cols_b=None):
    index_a = index_side(rows_a, key_cols, label_a, warnings)
    index_b = index_side(rows_b, key_cols, label_b, warnings)
    if cols_a is None:
        cols_a = set()
        for rec in rows_a:
            cols_a.update(rec.keys())
    else:
        cols_a = set(cols_a)
    if cols_b is None:
        cols_b = set()
        for rec in rows_b:
            cols_b.update(rec.keys())
    else:
        cols_b = set(cols_b)
    drift = sorted((cols_a - cols_b) | (cols_b - cols_a))
    for col in drift:
        side = "versionA only" if col in cols_a else "versionB only"
        drift_log.append("drift column unresolved: %s (%s)" % (col, side))
    inter = sorted(cols_a & cols_b)
    for col in key_cols:
        if col not in inter:
            raise SafetyRefusal("key column %r missing from the column intersection" % col)
    for col in flag_cols:
        if col not in inter:
            raise SafetyRefusal("flag column %r missing from the column intersection" % col)
    fields = [c for c in inter if c not in key_cols and c not in ignore_cols
              and c not in flag_cols]
    active_flags = [c for c in flag_cols if c not in ignore_cols]
    buckets = {"NEW": [], "DROPPED": [], "CHANGED": [], "FLAG-FLIPPED": [], "SAME": []}
    for kt in index_b:
        if kt not in index_a:
            rec = index_b[kt]
            loc = _location(rec, key_cols)
            ev = cell_evidence(loc, rec[key_cols[0]][0], None, tolerance,
                               passed=False)
            buckets["NEW"].append({"key": [display(rec[c][0]) if c in rec else "(empty)"
                                           for c in key_cols],
                                   "location": loc, "evidence": ev})
    for kt in index_a:
        if kt not in index_b:
            rec = index_a[kt]
            loc = _location(rec, key_cols)
            ev = cell_evidence(loc, rec[key_cols[0]][0], None, tolerance,
                               passed=False)
            buckets["DROPPED"].append({"key": [display(rec[c][0]) if c in rec else "(empty)"
                                              for c in key_cols],
                                       "location": loc, "evidence": ev})
    for kt in index_a:
        if kt not in index_b:
            continue
        rec_a = index_a[kt]
        rec_b = index_b[kt]
        keydisp = [display(rec_a[c][0]) if c in rec_a else "(empty)" for c in key_cols]
        loc_a = _location(rec_a, key_cols)
        loc_b = _location(rec_b, key_cols)
        flag_changes = []
        for col in active_flags:
            va = rec_a[col][0] if col in rec_a else None
            vb = rec_b[col][0] if col in rec_b else None
            if not cell_equal(va, vb, tolerance):
                ref_a = rec_a[col][1] if col in rec_a else ""
                flag_changes.append({"field": col, "old": display(va),
                                     "new": display(vb),
                                     "refA": ref_a,
                                     "refB": rec_b[col][1] if col in rec_b else "",
                                     "evidence": cell_evidence(ref_a, va, vb,
                                                               tolerance, False)})
        if flag_changes:
            buckets["FLAG-FLIPPED"].append({"key": keydisp,
                                            "locationA": loc_a,
                                            "locationB": loc_b,
                                            "flags": flag_changes,
                                            "evidence": cell_evidence(
                                                loc_a, rec_a[key_cols[0]][0],
                                                rec_b[key_cols[0]][0],
                                                tolerance, False)})
            continue
        changes = []
        for col in fields:
            va = rec_a[col][0] if col in rec_a else None
            vb = rec_b[col][0] if col in rec_b else None
            if not cell_equal(va, vb, tolerance):
                ref_a = rec_a[col][1] if col in rec_a else ""
                changes.append({"field": col, "old": display(va), "new": display(vb),
                                "refA": ref_a,
                                "refB": rec_b[col][1] if col in rec_b else "",
                                "evidence": cell_evidence(ref_a, va, vb,
                                                          tolerance, False)})
        if changes:
            buckets["CHANGED"].append({"key": keydisp,
                                       "locationA": loc_a,
                                       "locationB": loc_b,
                                       "fields": changes,
                                       "evidence": cell_evidence(
                                           loc_a, rec_a[key_cols[0]][0],
                                           rec_b[key_cols[0]][0],
                                           tolerance, False)})
        else:
            buckets["SAME"].append({"key": keydisp,
                                    "locationA": loc_a,
                                    "locationB": loc_b,
                                    "evidence": cell_evidence(
                                        loc_a, rec_a[key_cols[0]][0],
                                        rec_b[key_cols[0]][0],
                                        tolerance, True)})
    counts = {name: len(buckets[name]) for name in buckets}
    total = counts["NEW"] + counts["DROPPED"] + counts["CHANGED"] + \
        counts["FLAG-FLIPPED"] + counts["SAME"]
    union = len(set(index_a) | set(index_b))
    return {"labelA": label_a, "labelB": label_b, "buckets": buckets,
            "counts": counts, "total": total, "union_keys": union,
            "reconcile": total == union}


def _location(rec, key_cols):
    for c in key_cols:
        if c in rec:
            return rec[c][1]
    return ""


# --------------------------------------------------------------------------
# orchestration
# --------------------------------------------------------------------------

def run(args):
    args.flag_col = list(args.flag_col or [])
    args.ignore = list(args.ignore or [])
    args.key = list(args.key or [])
    path_a = Path(args.versionA)
    path_b = Path(args.versionB)
    if not path_a.is_file():
        raise SafetyRefusal("no such versionA source: %s" % path_a)
    if not path_b.is_file():
        raise SafetyRefusal("no such versionB source: %s" % path_b)
    if not args.key:
        raise SafetyRefusal("--key COL required: keys are declared, never guessed")
    index = load_index_or_refuse()
    work_a, scratch_a = copy_then_work(path_a, index)
    work_b, scratch_b = copy_then_work(path_b, index)
    try:
        return _diff_sources(work_a, work_b, args)
    finally:
        for scratch in (scratch_a, scratch_b):
            if scratch is not None:
                shutil.rmtree(scratch, ignore_errors=True)


def _diff_sources(path_a, path_b, args):
    token_a = classify_source(path_a)
    token_b = classify_source(path_b)
    if token_a != token_b:
        raise SafetyRefusal("mixed source kinds not paired: %s vs %s"
                            % (token_a, token_b))
    sheet_arg = args.sheet
    warnings = []
    drift_log = []
    sheets_out = []
    if token_a == "workbook":
        sheet_a, sheet_b = pair_sheets(args.versionA, args.versionB, path_a, path_b, sheet_arg)
        label_a, cols_a, rows_a = read_workbook_source(path_a, sheet_a)
        label_b, cols_b, rows_b = read_workbook_source(path_b, sheet_b)
        res = diff_pair(label_a, label_b, rows_a, rows_b, args.key,
                        args.flag_col, args.ignore, args.tolerance,
                        warnings, drift_log, cols_a, cols_b)
        sheets_out.append(res)
    elif token_a == "csv":
        label_a, cols_a, rows_a = read_csv_source(path_a)
        label_b, cols_b, rows_b = read_csv_source(path_b)
        res = diff_pair(label_a, label_b, rows_a, rows_b, args.key,
                        args.flag_col, args.ignore, args.tolerance,
                        warnings, drift_log, cols_a, cols_b)
        sheets_out.append(res)
    elif token_a == "sqlite":
        srcs_a = sqlite_sources(path_a, sheet_arg)
        srcs_b = sqlite_sources(path_b, sheet_arg)
        if sheet_arg:
            slugs_a = list(srcs_a)
            slugs_b = list(srcs_b)
            if len(slugs_a) != 1 or len(slugs_b) != 1:
                raise SafetyRefusal("sheet %r does not map to exactly one table"
                                    % sheet_arg)
            sa = slugs_a[0]
            sb = slugs_b[0]
            label_a, cols_a, rows_a = srcs_a[sa]
            label_b, cols_b, rows_b = srcs_b[sb]
            res = diff_pair(label_a, label_b, rows_a, rows_b, args.key,
                            args.flag_col, args.ignore, args.tolerance,
                            warnings, drift_log, cols_a, cols_b)
            sheets_out.append(res)
        else:
            common = sorted(set(srcs_a) & set(srcs_b))
            if not common:
                raise SafetyRefusal("no common tables between the two sqlite sources")
            for slug in common:
                label_a, cols_a, rows_a = srcs_a[slug]
                label_b, cols_b, rows_b = srcs_b[slug]
                res = diff_pair(label_a, label_b, rows_a, rows_b, args.key,
                                args.flag_col, args.ignore, args.tolerance,
                                warnings, drift_log, cols_a, cols_b)
                sheets_out.append(res)
    else:
        raise SafetyRefusal("unsupported source kind: %s" % token_a)
    totals = {}
    for name in ("NEW", "DROPPED", "CHANGED", "FLAG-FLIPPED", "SAME"):
        totals[name] = sum(s["counts"][name] for s in sheets_out)
    total_rows = sum(s["total"] for s in sheets_out)
    union_keys = sum(s["union_keys"] for s in sheets_out)
    grand_reconcile = total_rows == union_keys
    out = {"versionA": str(path_a), "versionB": str(path_b),
           "sheets": sheets_out,
           "totals": dict(totals, total=total_rows, union_keys=union_keys,
                          reconcile=grand_reconcile),
           "warnings": warnings, "drift_columns": drift_log}
    for warning in warnings:
        print("warning: %s" % warning, file=sys.stderr)
    for line in drift_log:
        print("drift: %s" % line, file=sys.stderr)
    if args.json:
        print(json.dumps(out, indent=2))
    else:
        _print_text(out)
    return 0


def _print_text(out):
    for sheet in out["sheets"]:
        print("sheet %s -> %s" % (sheet["labelA"], sheet["labelB"]))
        for row in sheet["buckets"]["NEW"]:
            print("NEW: %s at %s" % (", ".join(str(k) for k in row["key"]),
                                     row["location"]))
        for row in sheet["buckets"]["DROPPED"]:
            print("DROPPED: %s at %s" % (", ".join(str(k) for k in row["key"]),
                                         row["location"]))
        for row in sheet["buckets"]["FLAG-FLIPPED"]:
            print("FLAG-FLIPPED: %s %s -> %s" % (
                ", ".join(str(k) for k in row["key"]),
                row["locationA"], row["locationB"]))
            for ch in row["flags"]:
                print("    flag %s: %s -> %s (%s -> %s)"
                      % (ch["field"], ch["old"], ch["new"], ch["refA"], ch["refB"]))
        for row in sheet["buckets"]["CHANGED"]:
            print("CHANGED: %s %s -> %s" % (
                ", ".join(str(k) for k in row["key"]),
                row["locationA"], row["locationB"]))
            for ch in row["fields"]:
                print("    field %s: %s -> %s (%s -> %s)"
                      % (ch["field"], ch["old"], ch["new"], ch["refA"], ch["refB"]))
        c = sheet["counts"]
        print("counts %s -> %s: new=%d dropped=%d changed=%d flag-flipped=%d same=%d total=%d reconcile=%s"
              % (sheet["labelA"], sheet["labelB"], c["NEW"], c["DROPPED"],
                 c["CHANGED"], c["FLAG-FLIPPED"], c["SAME"], sheet["total"],
                 "ok" if sheet["reconcile"] else "FAIL"))
    t = out["totals"]
    print("grand totals: new=%d dropped=%d changed=%d flag-flipped=%d same=%d total=%d reconcile=%s"
          % (t["NEW"], t["DROPPED"], t["CHANGED"], t["FLAG-FLIPPED"],
             t["SAME"], t["total"], "ok" if t["reconcile"] else "FAIL"))


def main(argv=None):
    parser = argparse.ArgumentParser(prog="row_diff")
    parser.add_argument("versionA", help="first version source (.xlsx/.xlsm/.csv/.sqlite)")
    parser.add_argument("versionB", help="second version source (.xlsx/.xlsm/.csv/.sqlite)")
    parser.add_argument("--key", action="append", default=None, metavar="COL",
                        help="key column (repeatable); declared, never guessed")
    parser.add_argument("--sheet", metavar="NAME", default=None,
                        help="sheet name (two workbooks: same sheet both sides; "
                             "same workbook: NAME vs next tab)")
    parser.add_argument("--flag-col", action="append", default=None, metavar="COL",
                        help="flag column (repeatable): value changed old -> new")
    parser.add_argument("--ignore", action="append", default=None, metavar="COL",
                        help="column excluded from field diff and flag detection")
    parser.add_argument("--tolerance", type=float, default=0.01,
                        help="numeric equality window (default 0.01)")
    parser.add_argument("--json", action="store_true", help="JSON report for pipelines")
    parser.set_defaults(fn=run)
    args = parser.parse_args(argv)
    try:
        return args.fn(args)
    except SafetyRefusal as exc:
        print("refused: %s" % exc, file=sys.stderr)
        return 2
    except Exception as exc:  # fail closed: unreadable source never a silent report
        print("refused: %s: %s" % (type(exc).__name__, exc), file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
