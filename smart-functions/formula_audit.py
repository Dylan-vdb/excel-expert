#!/usr/bin/env python3
"""formula_audit — static formula analysis + dependency graph (xl-012 S2).

Read-only, flag-only, zero LLM. Every finding is deterministic and carries a
severity, exact Sheet!A1 provenance, stable rule id and the S1 evidence object.

Rules:
  FA001_HARDCODED_CONSTANT            numeric literal embedded in a formula
  FA002_FIXED_RANGE_VS_TABLE_GROWTH   finite range ending exactly at table end
  FA003_SHORT_RANGE_AT_BOUNDARY       range stops before contiguous data ends
  FA004_CIRCULAR_REFERENCE            cycle in the local cell dependency graph
  FA005_VOLATILE_FUNCTION             INDIRECT / OFFSET (non-traceable)
  FA006_ERROR_LITERAL                 #REF! / #DIV/0! / #VALUE! (closed seven)
  FA007_ERROR_PROPAGATION_TARGET      downstream dependents of error literals
  FA008_FORMULA_CONSISTENCY_BREAK     one-formula-per-row pattern deviation
  FA009_CROSS_WORKBOOK_LINK           external workbook reference inventory

The dependency graph (directed formula -> referenced cell/range/external) and
the findings serialise to the extraction db under state/ (tables
formula_dependencies, formula_audit_findings, formula_audit_meta) so "where
does this number come from" is queryable without opening a workbook.

Usage: formula_audit.py <workbook> [--db state/absorbed.sqlite] [--json]
"""
import argparse
import collections
import json
import re
import sqlite3
import sys
import time
from pathlib import Path

from common import (
    ERROR_LITERALS,
    SafetyRefusal,
    assert_writes_confined,
    cell_ref,
    classify_format,
    evidence_object,
    open_workbook,
    provenance,
    sha256_file,
)
from extract_to_db import _detect_header_row, _region_end, slugify
from index_scan import external_links, formula_external_refs

SCRIPT_VERSION = "1.0.0"
RULE_IDS = (
    "FA001_HARDCODED_CONSTANT",
    "FA002_FIXED_RANGE_VS_TABLE_GROWTH",
    "FA003_SHORT_RANGE_AT_BOUNDARY",
    "FA004_CIRCULAR_REFERENCE",
    "FA005_VOLATILE_FUNCTION",
    "FA006_ERROR_LITERAL",
    "FA007_ERROR_PROPAGATION_TARGET",
    "FA008_FORMULA_CONSISTENCY_BREAK",
    "FA009_CROSS_WORKBOOK_LINK",
)
SEVERITIES = ("critical", "high", "medium", "warning")
SEVERITY_RANK = {name: i for i, name in enumerate(SEVERITIES)}
MAX_RANGE_EXPANSION = 1000

_STRING_RE = re.compile(r'"(?:[^"]|"")*"')
_VOLATILE_RE = re.compile(r"\b(INDIRECT|OFFSET)\s*\(", re.IGNORECASE)
_TOKEN_RE = re.compile(r"(?:#DIV0!|#DIV/0!|#VALUE!|#REF!|#NAME\?|#NUM!|#N/A|#NULL!)",
                       re.IGNORECASE)
_EXTERNAL_REF_RE = re.compile(
    r"(?:(?:'[^']*\[([^\]]+)\][^']*'|\[([^\]]+)\](?:'[^']+'|[A-Za-z0-9_. ]+))!"
    r"\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)")
_LOCAL_RANGE_RE = re.compile(
    r"(?<![A-Za-z0-9_!.\]$])"
    r"(?:(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_]*))!)?"
    r"(\$?[A-Z]{1,3})\$?(\d+)"
    r"(?::(\$?[A-Z]{1,3})\$?(\d+))?")
_COL_REF_RE = re.compile(r"^\$?([A-Z]{1,3})\$?(\d+)$")


def _col_to_num(letters):
    value = 0
    for ch in letters.upper():
        value = value * 26 + (ord(ch) - 64)
    return value


def _num_to_col(num):
    letters = ""
    while num:
        num, rem = divmod(num - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def _mask_strings(text):
    return _STRING_RE.sub(lambda m: '"' * len(m.group(0)), text)


def _numeric_literals(formula):
    """Numeric constants in a formula after removing strings, refs and sheet names."""
    text = _mask_strings(formula)
    text = re.sub(r"(?:'[^']+'|\[[^\]]+\](?:'[^']+'|[A-Za-z0-9_. ]+)|"
                  r"[A-Za-z_][A-Za-z0-9_]*)!", "@", text)
    text = re.sub(r"\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?", "@", text)
    return [tok for tok in re.findall(r"(?<![\w.@])\d+(?:\.\d+)?(?![\w!])", text)
            if tok not in ("0", "1")]


def _cell_coords(ref_text):
    match = _COL_REF_RE.match(ref_text or "")
    if not match:
        return None
    return int(match.group(2)), _col_to_num(match.group(1))


def _expand_range(sheet, c1, r1, c2, r2):
    """Sorted cell coordinates inside a range (bounded for determinism)."""
    r_lo, r_hi = min(r1, r2), max(r1, r2)
    c_lo, c_hi = min(c1, c2), max(c1, c2)
    out = []
    for r in range(r_lo, r_hi + 1):
        for c in range(c_lo, c_hi + 1):
            out.append((sheet, r, c))
            if len(out) >= MAX_RANGE_EXPANSION:
                return out
    return out


def _local_refs(formula, default_sheet):
    """Local references -> [(sheet, c1, r1, c2, r2, is_range, raw)]."""
    text = _mask_strings(formula)
    # External refs are inventoried separately; blank their spans here.
    text = _EXTERNAL_REF_RE.sub(lambda m: " " * len(m.group(0)), text)
    found = []
    for match in _LOCAL_RANGE_RE.finditer(text):
        sheet = match.group(1) or match.group(2) or default_sheet
        c1 = _col_to_num(match.group(3).replace("$", ""))
        r1 = int(match.group(4))
        if match.group(5):
            c2 = _col_to_num(match.group(5).replace("$", ""))
            r2 = int(match.group(6))
            is_range = True
        else:
            c2, r2, is_range = c1, r1, False
        raw = match.group(0)
        found.append((sheet, c1, r1, c2, r2, is_range, raw))
    return found


def _external_refs(formula):
    """External workbook references in one formula -> [target]."""
    text = _mask_strings(formula)
    targets = []
    for match in _EXTERNAL_REF_RE.finditer(text):
        targets.append(match.group(1) or match.group(2))
    # Fallback for bracket refs without a cell coordinate (e.g. defined names).
    for match in re.finditer(r"\[([^\]]+)\]", _EXTERNAL_REF_RE.sub(" ", text)):
        targets.append(match.group(1))
    return sorted(set(targets))


def _sheet_tables(workbook, rows_by_sheet):
    """Per-sheet table bounds (first_row, last_row, width) from contiguous data."""
    tables = {}
    for sheet, rows in rows_by_sheet.items():
        if not rows:
            continue
        header_idx = _detect_header_row(rows)
        if header_idx is None:
            continue
        end = _region_end(rows, header_idx)
        width = max((len(r) for r in rows), default=0)
        if end - (header_idx + 1) >= 1 and width >= 1:
            tables[sheet] = (header_idx + 2, end, width)  # 1-based data rows
    return tables


def _normalize_pattern(formula):
    """Row-number-independent shape for one-formula-per-row comparison."""
    text = _mask_strings(formula)
    text = re.sub(r"(\$?[A-Z]{1,3}\$?)(\d+)", r"\1<r>", text)
    return text.upper()


def _error_tokens(text):
    """Closed Excel error literals (plus the #DIV0! spec shorthand)."""
    return sorted(set(tok.upper() for tok in _TOKEN_RE.findall(text or "")))


def _finding(rule_id, severity, sheet, ref, detail, reason_code=None):
    where = provenance(sheet, ref)
    return {
        "rule_id": rule_id,
        "severity": severity,
        "provenance": where,
        "sheet": sheet,
        "cell": ref,
        "detail": detail,
        "evidence": evidence_object(
            source_cell=where,
            check_passed=False,
            parse_ambiguous=False,
            reason_code=reason_code,
        ),
    }


def audit_workbook(path, db_path=None, log=print):
    """Static audit of one workbook; returns the structured report."""
    path = Path(path)
    token = classify_format(path)
    if token == "csv":
        raise SafetyRefusal("formula_audit requires a workbook, not csv: %s" % path)
    if token in ("xlsm", "xlsb"):
        raise SafetyRefusal(
            "formula_audit stays read-only inventory for %s (%s); macros never "
            "executed" % (path, token))
    before = sha256_file(path)
    wb = open_workbook(path)
    try:
        rows_by_sheet = {}
        formulas = {}  # (sheet, row, col) -> formula text
        error_cells = []
        for ws in wb.worksheets:
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            rows_by_sheet[ws.title] = rows
            for r_idx, row in enumerate(rows, start=1):
                for c_idx, value in enumerate(row, start=1):
                    if value is None:
                        continue
                    text = str(value)
                    if text.startswith("="):
                        formulas[(ws.title, r_idx, c_idx)] = text
                        tokens = _error_tokens(text)
                        if tokens:
                            error_cells.append((ws.title, cell_ref(r_idx, c_idx),
                                                ", ".join(tokens), text))
                    elif any(tok in ERROR_LITERALS for tok in (text.strip(),)):
                        error_cells.append((ws.title, cell_ref(r_idx, c_idx),
                                            text.strip(), None))
        tables = _sheet_tables(wb, rows_by_sheet)
        findings = []
        external_inventory = []
        # Directed graph: source (sheet,row,col) -> target (sheet,row,col).
        edges = []
        serialized_edges = []
        for key in sorted(formulas):
            sheet, r_idx, c_idx = key
            here = provenance(sheet, cell_ref(r_idx, c_idx))
            formula = formulas[key]
            # FA001 hardcoded constants
            literals = _numeric_literals(formula)
            if literals:
                findings.append(_finding(
                    "FA001_HARDCODED_CONSTANT", "high", sheet,
                    cell_ref(r_idx, c_idx),
                    "numeric literal(s) %s in formula %s"
                    % (", ".join(literals), formula)))
            # FA005 volatile functions
            volatile = sorted(set(m.group(1).upper()
                                  for m in _VOLATILE_RE.finditer(formula)))
            if volatile:
                findings.append(_finding(
                    "FA005_VOLATILE_FUNCTION", "high", sheet,
                    cell_ref(r_idx, c_idx),
                    "volatile function(s) %s in %s" % (", ".join(volatile), formula)))
            # FA009 external workbook links
            for target in _external_refs(formula):
                entry = {"source_cell": here, "target": target, "formula": formula}
                external_inventory.append(entry)
                findings.append(_finding(
                    "FA009_CROSS_WORKBOOK_LINK", "warning", sheet,
                    cell_ref(r_idx, c_idx),
                    "external workbook link [%s] in %s" % (target, formula)))
                serialized_edges.append({
                    "source_cell": here, "target_cell": "[%s]" % target,
                    "edge_type": "external", "formula": formula})
            for ref_sheet, c1, r1, c2, r2, is_range, raw in _local_refs(formula, sheet):
                target_ref = ("%s:%s" % (cell_ref(r1, c1), cell_ref(r2, c2))
                              if is_range else cell_ref(r1, c1))
                target_label = "%s!%s" % (ref_sheet, target_ref)
                serialized_edges.append({
                    "source_cell": here, "target_cell": target_label,
                    "edge_type": "range" if is_range else "cell",
                    "formula": formula})
                for point in _expand_range(ref_sheet, c1, r1, c2, r2):
                    edges.append((key, point))
                # FA002 fixed range ending exactly at the table boundary
                # FA003 short range stopping before contiguous data ends
                if is_range and ref_sheet in tables:
                    first_data, last_data, _width = tables[ref_sheet]
                    if r1 <= first_data and r2 == last_data:
                        findings.append(_finding(
                            "FA002_FIXED_RANGE_VS_TABLE_GROWTH", "medium", sheet,
                            cell_ref(r_idx, c_idx),
                            "fixed range %s ends at table boundary %s row %d; "
                            "new rows will not be included"
                            % (raw, ref_sheet, last_data)))
                    elif (r1 <= first_data and first_data <= r2 < last_data
                          and not (r_idx == r2 and ref_sheet == sheet)):
                        rows = rows_by_sheet.get(ref_sheet, [])
                        has_data_after = any(
                            rr <= len(rows) and c <= len(rows[rr - 1])
                            and rows[rr - 1][c - 1] is not None
                            for rr in range(r2 + 1, last_data + 1)
                            for c in (c1, c2))
                        if has_data_after:
                            findings.append(_finding(
                                "FA003_SHORT_RANGE_AT_BOUNDARY", "high", sheet,
                                cell_ref(r_idx, c_idx),
                                "range %s stops at row %d while %s data continues "
                                "to row %d" % (raw, r2, ref_sheet, last_data)))
        # FA006 error literals + FA007 propagation targets
        error_keys = set()
        for sheet, ref, tokens, formula in error_cells:
            findings.append(_finding(
                "FA006_ERROR_LITERAL", "critical", sheet, ref,
                "error literal %s%s" % (tokens, (" in %s" % formula) if formula else ""),
                reason_code="error_literal"))
            coord = _cell_coords(ref)
            if coord:
                error_keys.add((sheet, coord[0], coord[1]))
        downstream = collections.defaultdict(set)
        reverse = collections.defaultdict(set)
        for src, dst in edges:
            reverse[dst].add(src)
        for err in error_keys:
            queue = collections.deque([err])
            seen = {err}
            while queue:
                node = queue.popleft()
                for parent in reverse.get(node, ()):
                    if parent in seen:
                        continue
                    seen.add(parent)
                    queue.append(parent)
                    if parent not in error_keys:
                        downstream[parent].add(err)
        for parent, origins in sorted(downstream.items()):
            sheet, r_idx, c_idx = parent
            origin_labels = sorted(provenance(s, cell_ref(r, c))
                                   for s, r, c in origins)
            findings.append(_finding(
                "FA007_ERROR_PROPAGATION_TARGET", "critical", sheet,
                cell_ref(r_idx, c_idx),
                "depends on error literal cell(s) %s"
                % ", ".join(origin_labels[:10]),
                reason_code="error_literal"))
        # FA004 circular references (DFS on the local cell graph)
        adj = collections.defaultdict(set)
        for src, dst in edges:
            adj[src].add(dst)
        cycles = []
        seen_cycles = set()
        for start in sorted(adj):
            stack = [(start, [start], {start})]
            while stack:
                node, dfs_path, on_path = stack.pop()
                for nxt in sorted(adj.get(node, ())):
                    if nxt == start and len(dfs_path) > 1:
                        key = tuple(sorted(dfs_path))
                        if key not in seen_cycles:
                            seen_cycles.add(key)
                            cycles.append(dfs_path)
                    elif nxt not in on_path and len(dfs_path) < 40:
                        stack.append((nxt, dfs_path + [nxt], on_path | {nxt}))
        for cycle in cycles:
            labels = [provenance(s, cell_ref(r, c)) for s, r, c in cycle]
            findings.append(_finding(
                "FA004_CIRCULAR_REFERENCE", "critical", cycle[0][0],
                cell_ref(cycle[0][1], cycle[0][2]),
                "cycle: %s -> %s" % (" -> ".join(labels), labels[0])))
        # FA008 one-formula-per-row consistency breaks (within table formula runs)
        by_col = collections.defaultdict(list)
        for key, formula in formulas.items():
            sheet, r_idx, c_idx = key
            if sheet in tables:
                first_data, last_data, _width = tables[sheet]
                if first_data <= r_idx <= last_data:
                    by_col[(sheet, c_idx)].append((r_idx, formula))
        for (sheet, c_idx), entries in sorted(by_col.items()):
            entries.sort()
            patterns = [(r, _normalize_pattern(f), f) for r, f in entries]
            counts = collections.Counter(p for _r, p, _f in patterns)
            dominant, hits = counts.most_common(1)[0]
            if len(entries) < 3 or hits * 2 <= len(entries):
                continue
            for r_idx, pattern, formula in patterns:
                if pattern != dominant:
                    findings.append(_finding(
                        "FA008_FORMULA_CONSISTENCY_BREAK", "medium", sheet,
                        cell_ref(r_idx, c_idx),
                        "formula %s breaks column pattern %s" % (formula, dominant)))
        # Stable order: severity, rule id, provenance
        findings.sort(key=lambda f: (SEVERITY_RANK[f["severity"]],
                                     f["rule_id"], f["provenance"]))
        # Central check-sheet rollup
        by_rule = dict(collections.Counter(f["rule_id"] for f in findings))
        by_severity = dict(collections.Counter(f["severity"] for f in findings))
        by_sheet = dict(collections.Counter(f["sheet"] for f in findings))
        check_sheets = [ws.title for ws in wb.worksheets
                        if re.search(r"check|audit|control", ws.title, re.IGNORECASE)]
        check_sheet_rollup = []
        for sheet in check_sheets:
            for key, formula in sorted(formulas.items()):
                if key[0] != sheet:
                    continue
                refs = _local_refs(formula, sheet)
                ref_sheets = (sorted(set(r[0] for r in refs if r[0] != sheet))
                              or [sheet])
                scope_findings = [f["rule_id"] for f in findings
                                  if f["sheet"] in ref_sheets]
                check_sheet_rollup.append({
                    "source_cell": provenance(sheet, cell_ref(key[1], key[2])),
                    "formula": formula,
                    "referenced_sheets": ref_sheets,
                    "findings_in_scope": len(scope_findings),
                })
        report = {
            "workbook": str(path),
            "sha256": before,
            "script_version": SCRIPT_VERSION,
            "rule_ids": list(RULE_IDS),
            "severities": list(SEVERITIES),
            "findings": findings,
            "rollup": {
                "by_rule": by_rule,
                "by_severity": by_severity,
                "by_sheet": by_sheet,
                "check_sheets": check_sheets,
                "check_sheet_rollup": check_sheet_rollup,
            },
            "external_links": {
                "formula_refs": formula_external_refs(wb),
                "package_links": external_links(path),
                "inventory": external_inventory,
            },
            "dependency_graph": {
                "nodes": sorted(set(provenance(s, cell_ref(r, c))
                                    for s, r, c in set(formulas)
                                    | {p for _src, p in edges})),
                "edges": serialized_edges,
                "edge_count": len(serialized_edges),
                "cycle_count": len(cycles),
            },
        }
        if db_path is not None:
            _serialize_db(db_path, before, path, report)
        after = sha256_file(path)
        if before != after:
            raise SafetyRefusal("workbook changed during formula_audit: %s" % path)
        return report
    finally:
        wb.close()


def _serialize_db(db_path, digest, workbook_path, report):
    """Serialise the dependency graph + findings into the extraction db."""
    db = Path(db_path)
    if not db.is_absolute():
        db = Path.cwd() / db
    resolved = db.resolve()
    if "state" not in [p.name for p in resolved.parents]:
        raise SafetyRefusal("writes confined to state/: %s is outside state/" % db)
    assert_writes_confined([db], [workbook_path])
    db.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(db))
    try:
        cur = conn.cursor()
        cur.execute(
            "CREATE TABLE IF NOT EXISTS formula_dependencies ("
            " sha256 TEXT, source_cell TEXT, target_cell TEXT, "
            " edge_type TEXT, formula TEXT)")
        cur.execute(
            "CREATE TABLE IF NOT EXISTS formula_audit_findings ("
            " sha256 TEXT, rule_id TEXT, severity TEXT, provenance TEXT, "
            " sheet TEXT, cell TEXT, detail TEXT, evidence TEXT)")
        cur.execute(
            "CREATE TABLE IF NOT EXISTS formula_audit_meta ("
            " sha256 TEXT, workbook TEXT, audited_at TEXT, script_version TEXT, "
            " formula_cells INTEGER, edges INTEGER, findings INTEGER)")
        for table in ("formula_dependencies", "formula_audit_findings",
                      "formula_audit_meta"):
            cur.execute("DELETE FROM %s WHERE sha256=?" % table, (digest,))
        cur.executemany(
            "INSERT INTO formula_dependencies "
            "(sha256, source_cell, target_cell, edge_type, formula) "
            "VALUES (?,?,?,?,?)",
            [(digest, e["source_cell"], e["target_cell"],
              e["edge_type"], e["formula"])
             for e in report["dependency_graph"]["edges"]])
        cur.executemany(
            "INSERT INTO formula_audit_findings "
            "(sha256, rule_id, severity, provenance, sheet, cell, detail, evidence) "
            "VALUES (?,?,?,?,?,?,?,?)",
            [(digest, f["rule_id"], f["severity"], f["provenance"],
              f["sheet"], f["cell"], f["detail"],
              json.dumps(f["evidence"], sort_keys=True))
             for f in report["findings"]])
        cur.execute(
            "INSERT INTO formula_audit_meta "
            "(sha256, workbook, audited_at, script_version, "
            " formula_cells, edges, findings) VALUES (?,?,?,?,?,?,?)",
            (digest, str(workbook_path), time.strftime("%Y-%m-%dT%H:%M:%S"),
             SCRIPT_VERSION, len(report["dependency_graph"]["nodes"]),
             report["dependency_graph"]["edge_count"], len(report["findings"])))
        conn.commit()
    finally:
        conn.close()


def print_report(report):
    print("formula_audit %s sha=%s" % (report["workbook"], report["sha256"][:12]))
    if not report["findings"]:
        print("formula_audit: 0 findings")
    for f in report["findings"]:
        print("%s %s %s %s | evidence=%s"
              % (f["severity"].upper(), f["rule_id"], f["provenance"],
                 f["detail"], json.dumps(f["evidence"], sort_keys=True)))
    rollup = report["rollup"]
    print("rollup findings=%d by_severity=%s by_rule=%s"
          % (len(report["findings"]),
             json.dumps(rollup["by_severity"], sort_keys=True),
             json.dumps(rollup["by_rule"], sort_keys=True)))
    print("rollup by_sheet=%s check_sheets=%s"
          % (json.dumps(rollup["by_sheet"], sort_keys=True),
             json.dumps(rollup["check_sheets"])))
    for entry in rollup["check_sheet_rollup"]:
        print("check_sheet_rollup %s -> %s findings_in_scope=%d"
              % (entry["source_cell"], entry["formula"],
                 entry["findings_in_scope"]))
    links = report["external_links"]
    print("external_links formula_refs=%s package_links=%d inventory=%d"
          % (json.dumps(links["formula_refs"]),
             len(links["package_links"]), len(links["inventory"])))
    graph = report["dependency_graph"]
    print("dependency_graph nodes=%d edges=%d cycles=%d"
          % (len(graph["nodes"]), graph["edge_count"], graph["cycle_count"]))


def main(argv=None):
    parser = argparse.ArgumentParser(prog="formula_audit")
    parser.add_argument("workbook", help="xlsx workbook (read-only, flag-only)")
    parser.add_argument("--db", default=None,
                        help="extraction db under state/ for dependency graph")
    parser.add_argument("--json", action="store_true",
                        help="structured findings, rollup, links and graph")
    args = parser.parse_args(argv)
    try:
        report = audit_workbook(args.workbook, db_path=args.db)
    except SafetyRefusal as exc:
        print("refused: %s" % exc, file=sys.stderr)
        return 2
    if args.json:
        print(json.dumps(report, indent=2, sort_keys=True))
    else:
        print_report(report)
    return 0


if __name__ == "__main__":
    sys.exit(main())
