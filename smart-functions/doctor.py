#!/usr/bin/env python3
"""doctor — friend-facing diagnostic bundle (xl-014).

    python smart-functions/doctor.py [WORKBOOK ...] [--out DIR] [--db DB]

Read-only, metadata-only bundle generator. Reuses common + index_scan by import.
Writes a JSON + Markdown pair under --out. Exit 0 on success (including
missing/unreadable workbooks); exit 2 only if the bundle cannot be written.
"""
from __future__ import annotations

import argparse
import json
import platform
import sqlite3
import sys
from datetime import datetime, timezone
from pathlib import Path

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

import common  # noqa: E402
import index_scan  # noqa: E402

DOCTOR_SCHEMA_VERSION = "1.0.0"

PRIVACY_CONTAINS = (
    "sheet names and workbook structure facts only; no cell values, "
    "computed numbers, or workbook contents"
)
PRIVACY_WARNING = (
    "Sheet names may contain client or personal names. Review this bundle "
    "before sending it to Dylan."
)

REASON_CODES = list(common.REASON_CODES)


def derive_tool_commit():
    """Best-effort short commit hash from .git/HEAD (no subprocess)."""
    try:
        root = Path(__file__).resolve().parents[1]
        git = root / ".git"
        git_dir = None
        if git.is_file():
            first = git.read_text(encoding="utf-8", errors="replace").strip()
            if first.startswith("gitdir:"):
                gd = first[len("gitdir:"):].strip()
                git_dir = Path(gd)
                if not git_dir.is_absolute():
                    git_dir = (git.parent / git_dir).resolve()
        elif git.is_dir():
            git_dir = git
        if git_dir is None or not git_dir.is_dir():
            return None
        head_path = git_dir / "HEAD"
        if not head_path.is_file():
            return None
        head = head_path.read_text(encoding="utf-8", errors="replace").strip()
        if head.startswith("ref: "):
            ref = head[len("ref: "):].strip()
            ref_path = git_dir / ref
            if ref_path.is_file():
                sha = ref_path.read_text(encoding="utf-8", errors="replace").strip()
            else:
                # packed-refs fallback
                packed = git_dir / "packed-refs"
                sha = None
                if packed.is_file():
                    for line in packed.read_text(encoding="utf-8", errors="replace").splitlines():
                        line = line.strip()
                        if line and not line.startswith("#") and not line.startswith("^"):
                            parts = line.split()
                            if len(parts) == 2 and parts[1] == ref:
                                sha = parts[0]
                                break
                if sha is None:
                    return None
        else:
            sha = head
        sha = sha.strip()
        if len(sha) < 7:
            return None
        if not all(c in "0123456789abcdefABCDEF" for c in sha[:7]):
            return None
        return sha[:7]
    except Exception:
        return None


def discover_db(workbook_path, explicit_db):
    """Return (db_path or None, db_error or None). Declared candidates only."""
    if explicit_db is not None:
        p = Path(explicit_db)
        if p.is_file():
            return str(p), None
        return None, "db not found: %s" % explicit_db
    parent = Path(workbook_path).resolve().parent
    stem = Path(workbook_path).stem
    repo_root = Path(__file__).resolve().parents[1]
    candidates = [
        parent / ("%s.sqlite" % stem),
        parent / "absorbed.sqlite",
        repo_root / "state" / "absorbed.sqlite",
    ]
    for c in candidates:
        if c.is_file():
            return str(c), None
    return None, None


def build_quarantine(workbook_path, db_path):
    if db_path is None:
        return {"not_extracted": True,
                "extract_command": "python smart-functions/extract_to_db.py %s" % workbook_path}
    counts = {rc: 0 for rc in REASON_CODES}
    total_checked = 0
    total_quarantined = 0
    db_error = None
    try:
        conn = sqlite3.connect("file:%s?mode=ro" % db_path, uri=True)
        try:
            cur = conn.cursor()
            # quarantine table
            try:
                cur.execute("SELECT reason, COUNT(*) FROM quarantine GROUP BY reason")
                for reason, cnt in cur.fetchall():
                    if reason in counts:
                        counts[reason] += int(cnt)
            except sqlite3.Error:
                raise
            total_quarantined = sum(counts.values())
            # total_checked_cells: sum row_count * column_count over user data tables
            try:
                cur.execute("SELECT name FROM sqlite_master WHERE type='table'")
                tables = [r[0] for r in cur.fetchall()]
            except sqlite3.Error:
                tables = []
            skip = {"_extracts", "_sheet_names", "quarantine"}
            for t in tables:
                if t in skip:
                    continue
                if t.startswith("formula_"):
                    continue
                try:
                    cur.execute('PRAGMA table_info("%s")' % t.replace('"', '""'))
                    cols = cur.fetchall()
                    ncol = len(cols)
                    cur.execute('SELECT COUNT(*) FROM "%s"' % t.replace('"', '""'))
                    nrow = cur.fetchone()[0]
                    total_checked += int(nrow) * int(ncol)
                except sqlite3.Error:
                    continue
        finally:
            conn.close()
    except Exception as exc:
        return {"not_extracted": True,
                "extract_command": "python smart-functions/extract_to_db.py %s --db state/absorbed.sqlite" % workbook_path,
                "db_path": db_path,
                "db_error": "%s: %s" % (type(exc).__name__, exc)}
    result = {
        "db_path": db_path,
        "total_checked_cells": total_checked,
        "counts": counts,
        "total_quarantined": total_quarantined,
    }
    return result


def build_metadata(scan):
    sheets = []
    for sh in scan.get("sheets", []) or []:
        sheets.append({
            "name": sh.get("name"),
            "visibility": sh.get("visibility", "visible"),
            "used_range": sh.get("used_range"),
            "header_row": sh.get("header_row"),
            "column_names": list(sh.get("column_names") or []),
            "formula_count": sh.get("formula_count"),
            "external_links": list(sh.get("external_links") or []),
        })
    return {
        "format": scan.get("format"),
        "macros": bool(scan.get("macros")),
        "date1904": bool(scan.get("date1904")),
        "lock_state": scan.get("lock_state"),
        "location_class": scan.get("location_class"),
        "formula_count": scan.get("formulas"),
        "non_empty_cells": scan.get("non_empty"),
        "formula_density": scan.get("formula_density", 0.0),
        "defined_names_count": len(scan.get("defined_names") or []),
        "external_links": list(scan.get("external_links") or []),
        "unresolved_external_links": list(scan.get("unresolved") or []),
        "sheets": sheets,
    }


def build_hints(scan, metadata):
    hints = []
    fmt = scan.get("format")
    macros = bool(scan.get("macros"))
    if fmt == "xlsm" or macros:
        hints.append({
            "code": "macro_enabled_workbook",
            "message": "Workbook is macro-enabled (vbaProject present); macros are inventoried metadata-only and never executed.",
            "evidence": common.evidence_object(source_cell="workbook", check_passed=True,
                                               parse_ambiguous=False, reason_code=None),
        })
    if scan.get("date1904"):
        hints.append({
            "code": "date1904_epoch",
            "message": "Workbook uses the 1904 date epoch; dates are normalized to ISO on ingest.",
            "evidence": common.evidence_object(source_cell="workbook", check_passed=True,
                                               parse_ambiguous=False, reason_code=None),
        })
    ext = scan.get("external_links") or []
    unres = scan.get("unresolved") or []
    if ext or unres:
        hints.append({
            "code": "external_links_present",
            "message": "Workbook contains external links (%d package links, %d unresolved); broken links are logged and never silently substituted with 0." % (len(ext), len(unres)),
            "evidence": common.evidence_object(source_cell="workbook", check_passed=True,
                                               parse_ambiguous=False, reason_code=None),
        })
    hidden_sheets = []
    for sh in scan.get("sheets", []) or []:
        if sh.get("visibility", "visible") != "visible":
            hidden_sheets.append(sh.get("name"))
    if hidden_sheets:
        hints.append({
            "code": "hidden_or_protected_sheet",
            "message": "Workbook contains hidden or protected sheet(s): %s; review before sharing." % ", ".join(str(x) for x in hidden_sheets),
            "evidence": common.evidence_object(source_cell="%s!A1" % hidden_sheets[0],
                                               check_passed=True, parse_ambiguous=False, reason_code=None),
        })
    return hints


def process_workbook(path, explicit_db):
    entry = {"path": str(path), "status": "ok", "error": None,
             "metadata": None, "quarantine": None, "hints": []}
    try:
        today = datetime.now(timezone.utc).date().isoformat()
        scan = index_scan.scan_workbook(Path(path), today)
        entry["metadata"] = build_metadata(scan)
        db_path, db_err = discover_db(path, explicit_db)
        if db_path is None and db_err is not None:
            q = {"not_extracted": True,
                 "extract_command": "python smart-functions/extract_to_db.py %s --db state/absorbed.sqlite" % path,
                 "db_error": db_err}
            entry["quarantine"] = q
        else:
            entry["quarantine"] = build_quarantine(path, db_path)
        entry["hints"] = build_hints(scan, entry["metadata"])
    except (Exception, SystemExit) as exc:
        entry["status"] = "error"
        entry["error"] = "%s: %s" % (type(exc).__name__, exc)
        entry["metadata"] = None
        entry["quarantine"] = None
        entry["hints"] = []
    # missing file handling (scan_workbook raises; but ensure clear message)
    if not Path(path).is_file():
        entry["status"] = "error"
        entry["error"] = "workbook not found: %s" % path
        entry["metadata"] = None
        entry["quarantine"] = None
        entry["hints"] = []
    return entry


def render_markdown(doc):
    lines = []
    lines.append("# Excel doctor bundle")
    lines.append("")
    lines.append("Generated: %s" % doc["environment"]["generated_at_utc"])
    lines.append("Doctor schema version: %s" % doc["environment"]["doctor_schema_version"])
    lines.append("")
    lines.append("## Privacy")
    lines.append(doc["privacy"]["contains"])
    lines.append("Warning: %s" % doc["privacy"]["warning"])
    lines.append("")
    lines.append("## Environment")
    lines.append("- Python: %s" % doc["environment"]["python_version"])
    lines.append("- openpyxl: %s" % doc["environment"]["openpyxl_version"])
    lines.append("- Platform: %s" % doc["environment"]["platform"])
    lines.append("- Tool commit: %s" % (doc["environment"]["tool_commit"] or "not available"))
    lines.append("- Generated (UTC): %s" % doc["environment"]["generated_at_utc"])
    lines.append("")
    lines.append("## Workbooks")
    lines.append("")
    if not doc["workbooks"]:
        lines.append("(none)")
    for wb in doc["workbooks"]:
        lines.append("### %s" % wb["path"])
        lines.append("Status: %s" % wb["status"])
        if wb["status"] == "error":
            lines.append("Error: %s" % wb["error"])
            lines.append("")
            continue
        if wb["status"] == "error":
            lines.append("Error: %s" % wb["error"])
            lines.append("")
            continue
        md = wb["metadata"]
        lines.append("Format: %s" % md["format"])
        lines.append("Macros: %s" % md["macros"])
        lines.append("Date1904: %s" % md["date1904"])
        lines.append("Lock state: %s" % md["lock_state"])
        lines.append("Location class: %s" % md["location_class"])
        lines.append("Formula count: %s" % md["formula_count"])
        lines.append("Non-empty cells: %s" % md["non_empty_cells"])
        lines.append("Formula density: %s" % md["formula_density"])
        lines.append("Defined names: %s" % md["defined_names_count"])
        lines.append("External links: %s" % md["external_links"])
        lines.append("Unresolved external links: %s" % md["unresolved_external_links"])
        lines.append("Sheets:")
        for s in md["sheets"]:
            lines.append("  - %s (%s): used_range=%s, header_row=%s, formula_count=%s, columns=%s, external_links=%s"
                         % (s["name"], s["visibility"], s["used_range"], s["header_row"],
                            s["formula_count"], s["column_names"], s["external_links"]))
        q = wb["quarantine"]
        if q is not None:
            if q.get("not_extracted"):
                lines.append("Quarantine: not extracted (run: %s)" % q.get("extract_command"))
            else:
                lines.append("Quarantine: %s" % json.dumps(q.get("counts", {})))
                lines.append("Total checked cells: %s" % q.get("total_checked_cells"))
        else:
            lines.append("Quarantine: (none)")
        hints = wb.get("hints") or []
        if hints:
            lines.append("Hints:")
            for h in hints:
                lines.append("- %s" % h["message"])
        else:
            lines.append("Hints: (none)")
        lines.append("")
    return "\n".join(lines) + "\n"


def main(argv=None):
    parser = argparse.ArgumentParser(prog="doctor")
    parser.add_argument("workbooks", nargs="*", help="workbook paths")
    parser.add_argument("--out", default="xl-doctor-output", help="output directory")
    parser.add_argument("--db", default=None, help="extraction SQLite db")
    args = parser.parse_args(argv)

    workbooks = args.workbooks or []
    out_dir = Path(args.out)
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
    except Exception as exc:
        print("doctor: cannot create output dir: %s" % exc, file=sys.stderr)
        return 2

    ts = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    json_name = "xl-doctor-%s.json" % ts
    md_name = "xl-doctor-%s.md" % ts
    json_path = (out_dir / json_name).resolve()
    md_path = (out_dir / md_name).resolve()

    # originals-sacred guard
    try:
        common.assert_writes_confined([json_path, md_path], [Path(p) for p in workbooks])
    except common.SafetyRefusal as exc:
        print("doctor: %s" % exc, file=sys.stderr)
        return 2

    entries = [process_workbook(p, args.db) for p in workbooks]

    doc = {
        "privacy": {
            "contains": PRIVACY_CONTAINS,
            "warning": PRIVACY_WARNING,
            "strips_sheet_names": False,
        },
        "environment": {
            "doctor_schema_version": DOCTOR_SCHEMA_VERSION,
            "python_version": platform.python_version(),
            "openpyxl_version": __import__("openpyxl").__version__,
            "platform": platform.platform(),
            "tool_commit": derive_tool_commit(),
            "generated_at_utc": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        },
        "workbooks": entries,
    }

    try:
        json_path.write_text(json.dumps(doc, indent=2, ensure_ascii=False) + "\n",
                            encoding="utf-8")
        md_path.write_text(render_markdown(doc), encoding="utf-8")
    except Exception as exc:
        print("doctor: cannot write bundle: %s" % exc, file=sys.stderr)
        return 2

    print("wrote: %s" % json_path)
    print("wrote: %s" % md_path)
    print("Send the .md (or .json) bundle to Dylan for diagnosis.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
