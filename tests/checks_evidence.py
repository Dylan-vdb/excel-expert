#!/usr/bin/env python3
"""checks_evidence — xl-012 S1 evidence-object + reason-taxonomy lane checks.

Rows (gate-invoked as tests/checks_evidence.py; standalone exit 0 green):
  check_calibration_labelled_set
  check_quarantine_taxonomy_and_evidence
  check_finding_evidence_objects
  check_qa_report_evidence

All fixtures are synthetic ZZ-Test only; scratch dbs live under state/ and are
unlinked after the run. The frozen run clock makes year-less calibration cases
deterministic.
"""
import json
import os
import re
import sqlite3
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "state" / "fixtures"
SCRIPTS = ROOT / "smart-functions"
sys.path.insert(0, str(SCRIPTS))
from common import EVIDENCE_FIELDS, REASON_CODES, coerce_evidence, is_evidence  # noqa: E402

FAILURES = []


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


def scratch_db(name):
    path = ROOT / "state" / name
    if path.exists():
        path.unlink()
    return path


def db_rows(path, sql, params=()):
    conn = sqlite3.connect(str(path))
    try:
        cur = conn.cursor()
        cur.execute(sql, params)
        return cur.fetchall()
    finally:
        conn.close()


def load_labels():
    doc = json.loads((FIXTURES / "ZZ-Test-calibration.json").read_text(encoding="utf-8"))
    os.environ["EXCEL_SMART_RUN_DATE"] = doc["run_date"]
    return doc


def evidence_schema_ok(ev, provenance_required=True):
    if not is_evidence(ev):
        return False
    if provenance_required and not ev["source_cell"]:
        return False
    return True


def walk_evidence(obj, found):
    """Collect every evidence key in a parsed JSON payload."""
    if isinstance(obj, dict):
        if "evidence" in obj:
            value = obj["evidence"]
            if isinstance(value, list):
                found.extend(value)
            else:
                found.append(value)
        for value in obj.values():
            walk_evidence(value, found)
    elif isinstance(obj, list):
        for value in obj:
            walk_evidence(value, found)


def check_calibration_labelled_set():
    doc = load_labels()
    problems = []
    seen_reasons = set()
    ambiguous = 0
    for case in doc["cases"]:
        exp = case["expected"]
        stored, ev = coerce_evidence(case["raw"], case["cell"])
        if ev != exp["evidence"]:
            problems.append("%s evidence %r != %r" % (case["case"], ev, exp["evidence"]))
        want_stored = exp["stored_value"]
        if exp["outcome"] == "quarantined":
            if stored is not None:
                problems.append("%s quarantined case stored %r" % (case["case"], stored))
            if ev["reason_code"] != exp["reason_code"]:
                problems.append("%s reason wrong" % case["case"])
        else:
            if isinstance(want_stored, float):
                if stored != want_stored:
                    problems.append("%s stored %r != %r" % (case["case"], stored, want_stored))
            elif stored != want_stored:
                problems.append("%s stored %r != %r" % (case["case"], stored, want_stored))
        if ev["check_passed"] != exp["check_passed"]:
            problems.append("%s check_passed wrong" % case["case"])
        if ev["parse_ambiguous"] != exp["parse_ambiguous"]:
            problems.append("%s parse_ambiguous wrong" % case["case"])
        if ev["reason_code"]:
            seen_reasons.add(ev["reason_code"])
        if ev["parse_ambiguous"]:
            ambiguous += 1
    if set(REASON_CODES) - seen_reasons:
        problems.append("taxonomy codes unexercised: %r" % sorted(set(REASON_CODES) - seen_reasons))
    if ambiguous < 2:
        problems.append("labelled set lacks ambiguous values: %d" % ambiguous)
    row("check_calibration_labelled_set", not problems, "\n".join(problems))


def check_quarantine_taxonomy_and_evidence():
    doc = load_labels()
    problems = []
    db = scratch_db("checks_evidence_cal.sqlite")
    book = FIXTURES / doc["source"]
    argv = [str(SCRIPTS / "extract_to_db.py"), str(book), "--db", str(db)]
    code, out = run_script(argv)
    if code != 0:
        row("check_quarantine_taxonomy_and_evidence", False, "extract exit %d: %s" % (code, out[-400:]))
        return False
    q = db_rows(db, "SELECT sheet, cell, raw, reason, evidence FROM quarantine")
    expected_q = {c["cell"]: c for c in doc["cases"]
                  if c["expected"]["outcome"] == "quarantined"}
    got_q = {("%s!%s" % (s, cell)): (raw, reason, ev) for s, cell, raw, reason, ev in q}
    if set(got_q) != set(expected_q):
        problems.append("quarantine cells %r != %r" % (sorted(got_q), sorted(expected_q)))
    for cell, exp in expected_q.items():
        if cell not in got_q:
            continue
        raw, reason, ev_text = got_q[cell]
        if reason != exp["expected"]["reason_code"]:
            problems.append("%s reason %r != %r" % (cell, reason, exp["expected"]["reason_code"]))
        try:
            ev = json.loads(ev_text)
        except (TypeError, ValueError):
            problems.append("%s evidence column not JSON: %r" % (cell, ev_text))
            continue
        if ev != exp["expected"]["evidence"] or not evidence_schema_ok(ev):
            problems.append("%s quarantine evidence wrong: %r" % (cell, ev))
    # stored column values: quarantined cells are NULL, accepted cells match labels
    stored_rows = db_rows(db, 'SELECT "case", "raw" FROM calibration ORDER BY rowid')
    if len(stored_rows) != len(doc["cases"]):
        problems.append("stored rows %d != %d" % (len(stored_rows), len(doc["cases"])))
    else:
        for (case_name, value), exp in zip(stored_rows, doc["cases"]):
            want = exp["expected"]["stored_value"]
            if exp["expected"]["outcome"] == "quarantined":
                if value is not None:
                    problems.append("%s quarantined cell stored %r" % (case_name, value))
            elif isinstance(want, float):
                if value != want:
                    problems.append("%s stored numeric %r != %r" % (case_name, value, want))
            elif str(value) != str(want):
                problems.append("%s stored %r != %r" % (case_name, value, want))
    # deterministic evidence across identical re-extraction
    first = db_rows(db, "SELECT cell, reason, evidence FROM quarantine ORDER BY cell")
    code2, out2 = run_script(argv)
    if code2 != 0:
        problems.append("re-extract failed: %s" % out2[-300:])
    else:
        second = db_rows(db, "SELECT cell, reason, evidence FROM quarantine ORDER BY cell")
        if first != second:
            problems.append("evidence not deterministic across identical runs")
    # closed taxonomy across every quarantine table produced by the repo checks
    other_dbs = ["checks_sqlite_e4.sqlite", "checks_sqlite_s1_hostile.sqlite"]
    for name in other_dbs:
        path = ROOT / "state" / name
        if not path.is_file():
            continue
        for (_reason,) in db_rows(path, "SELECT DISTINCT reason FROM quarantine"):
            if _reason not in REASON_CODES:
                problems.append("legacy reason_code %r in %s" % (_reason, name))
    if any(reason not in REASON_CODES for _s, _c, _raw, reason, _e in q):
        problems.append("reason outside locked taxonomy")
    db.unlink(missing_ok=True)
    row("check_quarantine_taxonomy_and_evidence", not problems, "\n".join(problems))
    return not problems


def check_finding_evidence_objects():
    doc = load_labels()
    problems = []
    found = []
    # validate_core on calibration + hostile books
    db = scratch_db("checks_evidence_vc.sqlite")
    for book in (FIXTURES / doc["source"], FIXTURES / "ZZ-Test-broking_hostile.xlsx"):
        code, out = run_script([str(SCRIPTS / "extract_to_db.py"), str(book), "--db", str(db)])
        if code != 0:
            problems.append("extract failed %s" % book.name)
            continue
        code, out = run_script([str(SCRIPTS / "validate_core.py"), str(db), "--json"])
        if code != 0:
            problems.append("validate_core exit %d" % code)
            continue
        payload = json.loads(out[out.index("{"):])
        findings = payload["findings"]
        if not findings:
            problems.append("no findings on %s" % book.name)
        for f in findings:
            ev = f.get("evidence")
            if not evidence_schema_ok(ev):
                problems.append("validate_core finding missing evidence: %r" % f)
            elif ev["source_cell"] != f.get("cell"):
                problems.append("validate_core evidence source_cell != cell: %r" % f)
            found.append(ev)
        if "confidence" in out:
            problems.append("confidence field still present in validate_core")
    db.unlink(missing_ok=True)
    # dupes_deep / row_diff --json
    code, out = run_script([str(SCRIPTS / "dupes_deep.py"),
                            str(FIXTURES / "ZZ-Test-register_vB.xlsx"),
                            "--key", "Ref", "--fields", "Name,Amount,Status,Region",
                            "--json"])
    if code != 0:
        problems.append("dupes_deep exit %d" % code)
    else:
        payload = json.loads(out)
        if not payload["twins"]:
            problems.append("dupes_deep twins missing")
        walk_evidence(payload, found)
    code, out = run_script([str(SCRIPTS / "row_diff.py"),
                            str(FIXTURES / "ZZ-Test-register_vA.xlsx"),
                            str(FIXTURES / "ZZ-Test-register_vB.xlsx"),
                            "--key", "Ref", "--flag-col", "Status", "--json"])
    if code != 0:
        problems.append("row_diff exit %d" % code)
    else:
        payload = json.loads(out)
        walk_evidence(payload, found)
    # reconcile_totals --json
    db = scratch_db("checks_evidence_rec.sqlite")
    book = FIXTURES / "ZZ-Test-mgmt_accounts.xlsx"
    code, _ = run_script([str(SCRIPTS / "extract_to_db.py"), str(book), "--db", str(db)])
    if code != 0:
        problems.append("mgmt extract failed")
    else:
        code, out = run_script([str(SCRIPTS / "reconcile_totals.py"),
                                str(db), str(book), "--json"])
        if code != 0:
            problems.append("reconcile_totals exit %d" % code)
        else:
            payload = json.loads(out[out.index("{"):])
            if not payload.get("evidence"):
                problems.append("reconcile_totals --json lacks evidence")
            walk_evidence(payload, found)
    db.unlink(missing_ok=True)
    # qa_readonly --json (answers carry evidence)
    code, out = run_script([str(SCRIPTS / "qa_readonly.py"),
                            str(FIXTURES / "ZZ-Test-calibration.xlsx"),
                            "Calibration!B2", "Calibration!B3", "sum Calibration!B10:B11",
                            "--json"])
    if code != 0:
        problems.append("qa_readonly --json exit %d" % code)
    else:
        payload = json.loads(out)
        answers = payload["answers"]
        if len(answers) < 3:
            problems.append("qa_readonly answers missing")
        # ambiguous B2 (01/02/2026) and B3 (10.11) pair with ambiguous_date evidence
        by_cell = {a["evidence"]["source_cell"]: a["evidence"] for a in answers
                   if a["evidence"].get("source_cell")}
        for cell in ("Calibration!B2", "Calibration!B3"):
            ev = by_cell.get(cell)
            if not ev or ev["reason_code"] != "ambiguous_date" or not ev["parse_ambiguous"]:
                problems.append("%s not flagged ambiguous in qa_readonly: %r" % (cell, ev))
        walk_evidence(payload, found)
    # every evidence object collected satisfies the closed schema, no float confidence
    for ev in found:
        if not is_evidence(ev):
            problems.append("invalid evidence object: %r" % (ev,))
        if "confidence" in ev:
            problems.append("confidence field in evidence")
    if len(found) < 20:
        problems.append("too few evidence objects collected: %d" % len(found))
    row("check_finding_evidence_objects", not problems, "\n".join(problems))


def check_qa_report_evidence():
    code, out = run_script([str(SCRIPTS / "qa_report.py"),
                            str(FIXTURES / "ZZ-Test-broking_hostile.xlsx")])
    problems = []
    if code != 0:
        problems.append("qa_report exit %d" % code)
    else:
        lines = [ln for ln in out.splitlines()
                 if ln.startswith("- check=error_literals ")]
        if len(lines) != 3:
            problems.append("expected 3 error_literals lines, got %d" % len(lines))
        for ln in lines:
            if " evidence=" not in ln:
                problems.append("qa_report finding lacks evidence: %r" % ln)
                continue
            try:
                ev = json.loads(ln.split(" evidence=", 1)[1])
            except ValueError as exc:
                problems.append("qa_report evidence not JSON: %s" % exc)
                continue
            if not evidence_schema_ok(ev) or ev["reason_code"] != "error_literal":
                problems.append("qa_report evidence wrong: %r" % ev)
    row("check_qa_report_evidence", not problems, "\n".join(problems))


def main():
    load_labels()
    check_calibration_labelled_set()
    check_quarantine_taxonomy_and_evidence()
    check_finding_evidence_objects()
    check_qa_report_evidence()
    print("")
    if FAILURES:
        print("checks_evidence: FAIL %s" % ", ".join(FAILURES))
        return 1
    print("checks_evidence: PASS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
