#!/usr/bin/env python3
"""checks_formula_audit — xl-012 S2 formula-audit lane checks.

Rows (gate-invoked as tests/checks_formula_audit.py; standalone exit 0 green):
  check_formula_audit_clean_book_zero_findings
  check_formula_audit_seeded_every_planted_error
  check_formula_audit_db_serialization_and_idempotency
  check_formula_audit_text_and_readonly_guards
"""
import json
import sqlite3
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "state" / "fixtures"
SCRIPTS = ROOT / "smart-functions"
sys.path.insert(0, str(SCRIPTS))
from common import is_evidence, sha256_file  # noqa: E402
from formula_audit import RULE_IDS, SEVERITIES  # noqa: E402

FAILURES = []
DB = ROOT / "state" / "checks_formula_audit.sqlite"


def row(name, ok, detail=""):
    print("%s -> %s" % (name, "PASS" if ok else "FAIL"))
    if detail:
        for line in detail.strip().splitlines():
            print("    " + line)
    if not ok:
        FAILURES.append(name)


def run_script(argv, cwd=ROOT):
    proc = subprocess.run([sys.executable] + argv, cwd=str(cwd),
                          capture_output=True, text=True)
    return proc.returncode, proc.stdout + proc.stderr


def json_report(path, db=None):
    argv = [str(SCRIPTS / "formula_audit.py"), str(path), "--json"]
    if db is not None:
        argv += ["--db", str(db)]
    code, out = run_script(argv)
    if code != 0:
        return code, None, out
    return code, json.loads(out[out.index("{"):]), out


def db_rows(sql, params=()):
    conn = sqlite3.connect(str(DB))
    try:
        return conn.execute(sql, params).fetchall()
    finally:
        conn.close()


def check_clean():
    book = FIXTURES / "ZZ-Test-formula_clean.xlsx"
    before = sha256_file(book)
    code, report, out = json_report(book)
    problems = []
    if code != 0 or report is None:
        row("check_formula_audit_clean_book_zero_findings", False,
            "exit %d: %s" % (code, out[-400:]))
        return
    if report["findings"]:
        problems.append("clean book has findings: %r" % report["findings"])
    if report["rollup"]["by_rule"] or report["rollup"]["by_severity"]:
        problems.append("clean book rollup not empty")
    if report["rollup"]["check_sheets"] != ["Checks"]:
        problems.append("check sheet not identified")
    if not report["rollup"]["check_sheet_rollup"]:
        problems.append("central check-sheet rollup missing")
    if report["external_links"]["inventory"]:
        problems.append("clean book external links found")
    if report["dependency_graph"]["cycle_count"] != 0:
        problems.append("clean book cycle found")
    if sha256_file(book) != before:
        problems.append("audit modified clean workbook")
    row("check_formula_audit_clean_book_zero_findings", not problems,
        "\n".join(problems))


def check_seeded():
    doc = json.loads((FIXTURES / "ZZ-Test-formula_seeded.json").read_text(encoding="utf-8"))
    book = FIXTURES / doc["seeded_workbook"]
    before = sha256_file(book)
    code, report, out = json_report(book)
    problems = []
    if code != 0 or report is None:
        row("check_formula_audit_seeded_every_planted_error", False,
            "exit %d: %s" % (code, out[-400:]))
        return
    findings = report["findings"]
    got = {(f["rule_id"], f["severity"], f["provenance"]) for f in findings}
    for planted in doc["planted_errors"]:
        key = (planted["rule_id"], planted["severity"], planted["provenance"])
        if key not in got:
            problems.append("planted error not caught: %r" % (key,))
    for f in findings:
        if f["rule_id"] not in RULE_IDS or f["severity"] not in SEVERITIES:
            problems.append("unknown rule/severity: %r" % f)
        if not is_evidence(f.get("evidence")):
            problems.append("finding lacks evidence object: %r" % f)
        elif f["evidence"]["source_cell"] != f["provenance"]:
            problems.append("evidence provenance mismatch: %r" % f)
        if "confidence" in f:
            problems.append("confidence field present")
        if f["rule_id"].startswith("FA006") or f["rule_id"].startswith("FA007"):
            if f["evidence"]["reason_code"] != "error_literal":
                problems.append("error finding reason_code wrong: %r" % f)
    # rollup consistency
    counts = {}
    for f in findings:
        counts[f["rule_id"]] = counts.get(f["rule_id"], 0) + 1
    if report["rollup"]["by_rule"] != counts:
        problems.append("rollup by_rule disagrees with findings")
    sev_counts = {}
    for f in findings:
        sev_counts[f["severity"]] = sev_counts.get(f["severity"], 0) + 1
    if report["rollup"]["by_severity"] != sev_counts:
        problems.append("rollup by_severity disagrees with findings")
    if not report["rollup"]["check_sheet_rollup"]:
        problems.append("central check-sheet rollup missing")
    links = report["external_links"]
    if "ZZ-Test-external.xlsx" not in links["formula_refs"]:
        problems.append("cross-workbook link not inventoried")
    if len(links["inventory"]) != 1 or links["inventory"][0]["source_cell"] != "Checks!B10":
        problems.append("external link inventory wrong: %r" % links["inventory"])
    graph = report["dependency_graph"]
    if graph["cycle_count"] < 1 or graph["edge_count"] < 10:
        problems.append("dependency graph incomplete: %r"
                        % (graph["cycle_count"], graph["edge_count"]))
    if any("Data!Data!" in e["target_cell"] for e in graph["edges"]):
        problems.append("double sheet prefix in graph target")
    if sha256_file(book) != before:
        problems.append("audit modified seeded workbook")
    row("check_formula_audit_seeded_every_planted_error", not problems,
        "\n".join(problems))


def check_db():
    book = FIXTURES / "ZZ-Test-formula_seeded.xlsx"
    if DB.exists():
        DB.unlink()
    code, report, out = json_report(book, db=DB)
    problems = []
    if code != 0 or report is None:
        row("check_formula_audit_db_serialization_and_idempotency", False,
            "exit %d: %s" % (code, out[-400:]))
        return
    digest = report["sha256"]
    deps1 = db_rows("SELECT source_cell, target_cell, edge_type, formula "
                    "FROM formula_dependencies WHERE sha256=? ORDER BY 1,2,3",
                    (digest,))
    finds1 = db_rows("SELECT rule_id, severity, provenance, detail, evidence "
                     "FROM formula_audit_findings WHERE sha256=? ORDER BY 1,3",
                     (digest,))
    meta1 = db_rows("SELECT workbook, script_version, formula_cells, edges, findings "
                    "FROM formula_audit_meta WHERE sha256=?", (digest,))
    if not deps1 or not finds1 or not meta1:
        problems.append("dependency graph / findings not serialised to db")
    elif meta1[0][4] != len(report["findings"]):
        problems.append("meta findings count disagrees")
    for _rule, _sev, _prov, _detail, ev_text in finds1:
        if not is_evidence(json.loads(ev_text)):
            problems.append("db evidence invalid: %r" % ev_text)
    # identical re-run -> identical graph + findings (metadata timestamp may change)
    code2, report2, out2 = json_report(book, db=DB)
    if code2 != 0 or report2 is None:
        problems.append("second audit run failed: %s" % out2[-300:])
    else:
        deps2 = db_rows("SELECT source_cell, target_cell, edge_type, formula "
                        "FROM formula_dependencies WHERE sha256=? ORDER BY 1,2,3",
                        (digest,))
        finds2 = db_rows("SELECT rule_id, severity, provenance, detail, evidence "
                         "FROM formula_audit_findings WHERE sha256=? ORDER BY 1,3",
                         (digest,))
        metas = db_rows("SELECT audited_at FROM formula_audit_meta WHERE sha256=?",
                        (digest,))
        if (deps1, finds1) != (deps2, finds2):
            problems.append("db graph/findings not idempotent")
        if len(metas) != 1:
            problems.append("meta rows duplicated: %d" % len(metas))
    row("check_formula_audit_db_serialization_and_idempotency", not problems,
        "\n".join(problems))


def check_text_and_guards():
    problems = []
    book = FIXTURES / "ZZ-Test-formula_seeded.xlsx"
    code, out = run_script([str(SCRIPTS / "formula_audit.py"), str(book)])
    if code != 0:
        problems.append("text report exit %d" % code)
    else:
        for needle in ("FA004_CIRCULAR_REFERENCE Checks!B4",
                       "FA006_ERROR_LITERAL Data!D4",
                       "FA007_ERROR_PROPAGATION_TARGET Checks!B2",
                       "FA009_CROSS_WORKBOOK_LINK Checks!B10",
                       "rollup findings=", "check_sheet_rollup ",
                       "external_links formula_refs=", "dependency_graph nodes="):
            if needle not in out:
                problems.append("text report missing %r" % needle)
    # read-only inventory refusals + write confinement
    for name in ("ZZ-Test-price_list.xlsm", "ZZ-Test-csv_export.csv"):
        code, out = run_script([str(SCRIPTS / "formula_audit.py"),
                                str(FIXTURES / name)])
        if code != 2:
            problems.append("%s should refuse exit 2, got %d" % (name, code))
    outside = ROOT / "checks_formula_audit_outside.sqlite"
    if outside.exists():
        outside.unlink()
    code, out = run_script([str(SCRIPTS / "formula_audit.py"), str(book),
                            "--db", str(outside)])
    if code != 2 or outside.exists():
        problems.append("--db outside state/ not refused: exit %d" % code)
    row("check_formula_audit_text_and_readonly_guards", not problems,
        "\n".join(problems))


def main():
    check_clean()
    check_seeded()
    check_db()
    check_text_and_guards()
    print("")
    if FAILURES:
        print("checks_formula_audit: FAIL %s" % ", ".join(FAILURES))
        return 1
    print("checks_formula_audit: PASS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
