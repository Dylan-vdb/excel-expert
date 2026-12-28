#!/usr/bin/env python3
"""qa_report — one-page intake QA sheet for one workbook.

Story S4: `python smart-functions/qa_report.py <workbook> [--out report.md]
[--key COL]...`. Composes existing capabilities into one human-readable
pre-flight page, read-only:

- structure summary: sheets in-scope / out-of-scope classification with
  REASONS (empty tab, unrenamed WIP tab `(?i)^sheet\d+$`, hidden) — every
  out-of-scope tab listed, never silently dropped; pivot/cache tabs stay
  IN-scope with a cache_only warning note;
- validate_core findings (scratch-extract to state/ then unlink) mapped
  verbatim, every finding carrying its Sheet!cell provenance;
- dupes_deep results by import, read-only: composed with no --key the
  section is exact full-row duplicates only (caller-declared keys pass
  through later via packs);
- prior version: when a prior version of this file exists in archive
  manifest or the absorbed-sheets index (read-only fallback), a row_diff
  summary against it when --key COL... is declared; without keys the prior
  section is existence-only (path/sha/date) — keys are never guessed;
  sha equal states identical file, no diff rows; no candidates states no
  prior version found.

Markdown out; --out report.md default stdout. --out must never target an
original (assert_writes_confined). .xlsm/.xlsb refuse exit 2 metadata-only
inventory, not validated; macros never executed; no report body rendered.
"""
import argparse
import io
import json
import os
import re
import sys
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    SafetyRefusal,
    assert_writes_confined,
    classify_format,
    detect_1904,
    open_readonly,
    sha256_file,
)
from extract_to_db import _is_pivot_cache_sheet  # noqa: E402 (pivot/cache heuristic)

ROOT = Path(__file__).resolve().parents[1]
ARCHIVE_MANIFEST = ROOT / "archive" / "manifest.jsonl"
INDEX_PATH = ROOT / "absorbed-sheets.json"


def wip_tab(name):
    """Unrenamed WIP tab: name fullmatch (?i)^sheet\d+$ (one rule)."""
    return re.fullmatch(r"(?i)sheet\d+", name or "") is not None


def sheet_facts(ws):
    """One sheet's classification facts: hidden, empty, pivot/cache."""
    state = str(getattr(ws, "sheet_state", "") or "visible").lower()
    hidden = state in ("hidden", "veryhidden")
    values = []
    for row in ws.iter_rows(values_only=True):
        values.extend(v for v in row if v is not None)
    empty = not values
    try:
        pivot = bool(_is_pivot_cache_sheet(ws))
    except Exception:
        name = (ws.title or "").lower()
        pivot = "pivot" in name or "cache" in name
    return {"hidden": hidden, "empty": empty, "pivot_cache": pivot}


def classify_sheet(name, facts):
    """Out-of-scope reasons (empty tab / unrenamed WIP tab / hidden), else in-scope."""
    reasons = []
    if facts["hidden"]:
        reasons.append("hidden")
    if wip_tab(name):
        reasons.append("unrenamed WIP tab")
    if facts["empty"]:
        reasons.append("empty tab")
    return reasons


# --------------------------------------------------------------------------
# prior-version matching (decided rule, read-only)
# --------------------------------------------------------------------------

def _resolve_eq(a, b):
    try:
        return Path(a).resolve() == Path(b).resolve()
    except OSError:
        return False


def read_manifest_rows():
    rows = []
    if ARCHIVE_MANIFEST.is_file():
        with ARCHIVE_MANIFEST.open(encoding="utf-8") as fh:
            for line in fh:
                line = line.strip()
                if not line:
                    continue
                try:
                    rows.append(json.loads(line))
                except ValueError:
                    continue
    return rows


def index_sheets():
    try:
        data = json.loads(INDEX_PATH.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return []
    sheets = data.get("sheets") or []
    return sheets if isinstance(sheets, list) else []


def find_prior(workbook, current_sha):
    """Prior version candidate: (kind, record, snapshot_path|None).

    kind: identical | archive | index | none. Read-only everywhere; the
    absorbed-sheets index is never written by qa_report.
    """
    target = Path(workbook)
    wanted = str(target.resolve())
    rows = read_manifest_rows()
    matches = [r for r in rows
               if isinstance(r, dict) and _resolve_eq(r.get("source_path"), wanted)]
    same = [r for r in matches if r.get("sha256") == current_sha]
    if same:
        return ("identical", same[0], same[0].get("path"))
    differing = [r for r in matches
                 if r.get("sha256") != current_sha
                 and r.get("path") and r.get("snapshot_date")]
    if differing:
        best = max(differing, key=lambda r: (r.get("snapshot_date") or "", r.get("sha256") or ""))
        return ("archive", best, best.get("path"))
    entries = [e for e in index_sheets()
               if isinstance(e, dict) and _resolve_eq(e.get("path"), wanted)]
    same_idx = [e for e in entries if e.get("sha256") == current_sha]
    if same_idx:
        return ("identical", same_idx[0], None)
    differing_idx = [e for e in entries if e.get("sha256") != current_sha]
    if differing_idx:
        best = max(differing_idx, key=lambda e: e.get("sha256") or "")
        return ("index", best, None)
    return ("none", None, None)


# --------------------------------------------------------------------------
# composition (by import, read-only)
# --------------------------------------------------------------------------

def compose_validate(workbook):
    """validate_core findings verbatim via scratch-extract to state/, unlinked."""
    import validate_core
    db_path = validate_core._scratch_extract(workbook)
    try:
        findings, counts = validate_core.validate_db(db_path)
    finally:
        try:
            Path(db_path).unlink()
        except OSError:
            pass
    return findings, counts


def compose_dupes(path, sheet_name):
    """(result dict|None, refusal|None) for one sheet, by import.

    Composed with no --key: exact full-row duplicates only. A refused sheet
    is reported as skipped-with-reason, never silently dropped.
    """
    import argparse as _argparse
    import dupes_deep
    args = _argparse.Namespace(
        source=str(path), sheet=sheet_name, key=None, fields=None,
        threshold=0.9, window=None, json=True)
    buf = io.StringIO()
    try:
        with redirect_stdout(buf):
            dupes_deep.run(args)
    except SafetyRefusal as exc:
        return None, str(exc)
    except Exception as exc:  # fail closed: never a silent empty section
        return None, "%s: %s" % (type(exc).__name__, exc)
    try:
        return json.loads(buf.getvalue()), None
    except ValueError as exc:
        return None, "unreadable dupes_deep output: %s" % exc


# --------------------------------------------------------------------------
# report
# --------------------------------------------------------------------------

def render_structure(wb, lines):
    lines.append("## Sheets")
    in_scope = []
    out_scope = []
    pivot_notes = []
    for ws in wb.worksheets:
        name = ws.title
        facts = sheet_facts(ws)
        reasons = classify_sheet(name, facts)
        if reasons:
            detail = ""
            if "unrenamed WIP tab" in reasons and "empty tab" in reasons:
                detail = " (default name)"
            out_scope.append((name, ", ".join(reasons) + detail))
        else:
            in_scope.append(name)
            if facts["pivot_cache"]:
                pivot_notes.append(name)
    lines.append("in-scope: " + (", ".join(in_scope) if in_scope else "(none)"))
    for name in pivot_notes:
        lines.append("- %s — IN-SCOPE cache_only warning: pivot/cache sheet; "
                     "extraction skips cache sheets, source-table advice" % name)
    lines.append("out-of-scope (listed, never silently dropped):")
    if not out_scope:
        lines.append("  (none)")
    for name, reasons in out_scope:
        lines.append("- %s — OUT-OF-SCOPE: %s" % (name, reasons))
    return in_scope, pivot_notes


def render_validate(findings, counts, lines):
    lines.append("")
    lines.append("## validate_core findings")
    if not findings:
        lines.append("(none)")
    for f in findings:
        lines.append("- check=%s sheet=%s cell=%s detail=%s evidence=%s" % (
            f.get("check"), f.get("sheet"), f.get("cell"), f.get("detail"),
            json.dumps(f.get("evidence"), sort_keys=True)))
    lines.append("counts: %s" % json.dumps(counts, sort_keys=True))


def render_dupes(path, in_scope, lines):
    lines.append("")
    lines.append("## duplicates (dupes_deep, full-row)")
    for name in in_scope:
        result, refusal = compose_dupes(path, name)
        if refusal is not None:
            lines.append("- %s — dupes skipped: %s" % (name, refusal))
            continue
        dups = (result or {}).get("full_row_duplicates") or []
        if not dups:
            lines.append("- %s: no full-row duplicates" % name)
        for finding in dups:
            rows = ", ".join(finding.get("rows") or [])
            lines.append("- %s: full-row duplicate x%s: %s" % (
                name, finding.get("count"), rows))


def render_prior(kind, record, snapshot_path, workbook, keys, lines):
    lines.append("")
    lines.append("## prior version")
    if kind == "none":
        lines.append("no prior version found")
        return
    if kind == "identical":
        sha = record.get("sha256") if record else None
        lines.append("identical file: sha256 %s matches the current workbook; no diff rows" % sha)
        return
    if kind == "index":
        lines.append("prior version recorded in absorbed-sheets index (read-only fallback): "
                     "path=%s sha256=%s changed since index; no snapshot file to diff" % (
                         record.get("path"), record.get("sha256")))
        lines.append("existence-only: path/sha recorded; no diff rows without a snapshot file")
        return
    # archive snapshot
    lines.append("prior version snapshot: path=%s sha256=%s snapshot_date=%s source_path=%s" % (
        record.get("path"), record.get("sha256"), record.get("snapshot_date"),
        record.get("source_path")))
    if not keys:
        lines.append("existence-only: --key not declared by caller; no diff rows (keys never guessed)")
        return
    if not snapshot_path or not Path(snapshot_path).is_file():
        lines.append("prior snapshot file missing; no diff rows")
        return
    text, _err = compose_rowdiff(snapshot_path, workbook, keys)
    lines.append("row_diff summary (prior -> current):")
    for line in text.strip().splitlines():
        lines.append("  " + line)


def compose_rowdiff(prior_path, current, keys):
    """row_diff summary prior -> current by import; SafetyRefusal propagates fail-closed."""
    import argparse as _argparse
    import row_diff
    args = _argparse.Namespace(
        versionA=str(prior_path), versionB=str(current), key=list(keys),
        sheet=None, flag_col=[], ignore=[], tolerance=0.01, json=False)
    buf = io.StringIO()
    err = io.StringIO()
    prev = os.getcwd()
    try:
        os.chdir(str(ROOT))
        with redirect_stdout(buf), redirect_stderr(err):
            row_diff.run(args)
    finally:
        os.chdir(prev)
    return buf.getvalue(), err.getvalue()


def run(args):
    workbook = Path(args.workbook)
    if not workbook.is_file():
        raise SafetyRefusal("no such workbook: %s" % workbook)
    token = classify_format(workbook)
    if token in ("xlsm", "xlsb"):
        raise SafetyRefusal(
            "metadata-only inventory, not validated: %s" % workbook)
    out_path = Path(args.out).resolve() if args.out else None
    if out_path is not None:
        assert_writes_confined([out_path], [workbook])
    current_sha = sha256_file(workbook)
    wb = open_readonly(workbook)
    lines = ["# Intake QA sheet", ""]
    lines.append("workbook: %s" % workbook)
    lines.append("sha256: %s" % current_sha)
    lines.append("format: %s" % (token or "unknown"))
    if detect_1904(wb):
        lines.append("note: date1904 epoch detected — dates normalized to ISO on ingest")
    lines.append("sheets: %d" % len(wb.worksheets))
    lines.append("")
    in_scope, _pivot = render_structure(wb, lines)
    wb.close()
    findings, counts = compose_validate(workbook)
    render_validate(findings, counts, lines)
    render_dupes(workbook, in_scope, lines)
    kind, record, snapshot_path = find_prior(workbook, current_sha)
    render_prior(kind, record, snapshot_path, workbook, args.key or [], lines)
    report = "\n".join(lines) + "\n"
    if out_path is None:
        sys.stdout.write(report)
    else:
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(report, encoding="utf-8")
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(prog="qa_report")
    parser.add_argument("workbook", help="workbook to QA (.xlsx)")
    parser.add_argument("--out", default=None, metavar="report.md",
                        help="markdown output file (default stdout)")
    parser.add_argument("--key", action="append", default=None, metavar="COL",
                        help="key column (repeatable) declared by caller for the "
                             "prior-version diff; without keys the prior section "
                             "is existence-only")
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
