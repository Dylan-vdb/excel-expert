#!/usr/bin/env python3
"""checks_qa — qa_report lane checks for the excel smart-tool directory.

Slice s4-qa rows: the one-page intake QA sheet on the hostile book — WIP
tabs listed out-of-scope with reasons, hidden tab reason `hidden`,
pivot/cache tab IN-scope with the cache_only warning note, validate_core
findings verbatim with provenance, dupes_deep full-row section, prior
version sections (no prior / identical / archive row_diff with caller-
declared --key / index fallback existence-only / no candidates), read-only
index discipline (day-one honest-empty preserved) and fail-closed refusals
(.xlsm/.xlsb exit 2 metadata-only inventory, --out on an original refused).
Standalone: exit 0 green.
"""
import json
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "state" / "fixtures"
SCRIPTS = ROOT / "smart-functions"
HOSTILE = FIXTURES / "ZZ-Test-broking_hostile.xlsx"
REGISTER_B = FIXTURES / "ZZ-Test-register_vB.xlsx"
REGISTER_A = FIXTURES / "ZZ-Test-register_vA.xlsx"
INDEX = ROOT / "absorbed-sheets.json"

ROWS = []


def row(script, check, result, detail=""):
    ROWS.append((script, check, result))
    print("%s -> %s -> %s" % (script, check, result))
    if detail:
        for line in detail.strip().splitlines():
            print("    " + line)


def run_script(argv, cwd=ROOT):
    proc = subprocess.run([sys.executable] + argv, cwd=str(cwd),
                          capture_output=True, text=True)
    return proc.returncode, proc.stdout + proc.stderr


def qa_report(argv, cwd=ROOT):
    return run_script([str(SCRIPTS / "qa_report.py")] + argv, cwd)


def ensure_fixtures():
    wanted = [HOSTILE, REGISTER_A, REGISTER_B]
    if all(p.is_file() for p in wanted):
        return
    code, out = run_script([str(ROOT / "tests" / "make_fixtures.py")])
    assert code == 0, "fixtures generation failed: %s" % out[-500:]


def scratch_book(name, sheets):
    """sheets: list of (title, state, rows) rows list of tuples; xlsx via openpyxl."""
    tmp = tempfile.mkdtemp(prefix="ZZ-Test-qa-")
    path = Path(tmp) / name
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)
    for title, state, rows in sheets:
        ws = wb.create_sheet(title)
        ws.sheet_state = state
        for r, row in enumerate(rows, start=1):
            ws.append(list(row))
    wb.save(str(path))
    return path


# --------------------------------------------------------------------------
# rows
# --------------------------------------------------------------------------

def check_structure_out_of_scope():
    ensure_fixtures()
    code, out = qa_report([str(HOSTILE)])
    assert code == 0, out
    low = out
    for tab in ("Sheet1", "Sheet2", "Sheet3"):
        assert ("%s — OUT-OF-SCOPE" % tab) in low, tab
        seg = low[low.find("%s — OUT-OF-SCOPE" % tab): low.find("%s — OUT-OF-SCOPE" % tab) + 120]
        assert "unrenamed WIP tab" in seg, seg
        assert "empty tab" in seg, seg
    assert "LedgerH — OUT-OF-SCOPE: hidden" in low, low
    assert "PivotSummary" in low
    seg = low[low.find("PivotSummary"): low.find("PivotSummary") + 160]
    assert "IN-SCOPE" in seg and "cache_only" in seg, seg
    for tab in ("FEB", "MARCH2026", "NOV26"):
        assert tab in low
    row("qa_report", "structure_out_of_scope_listed_with_reasons", "PASS")


def check_validate_findings_verbatim():
    ensure_fixtures()
    code, out = qa_report([str(HOSTILE)])
    assert code == 0, out
    assert "check=error_literals sheet=FEB cell=FEB!C6 detail=reason=error_literal raw='#REF!'" in out
    assert "check=error_literals sheet=MARCH2026 cell=MARCH2026!C4" in out
    assert "check=error_literals sheet=NOV26 cell=NOV26!C4" in out
    assert '"error_literals": 3' in out
    assert "check=unparseable_dates sheet=NOV26 cell=NOV26!E3" in out
    row("qa_report", "validate_core_findings_verbatim_provenance", "PASS")


def check_dupes_section():
    ensure_fixtures()
    code, out = qa_report([str(HOSTILE)])
    assert code == 0, out
    assert "## duplicates (dupes_deep, full-row)" in out
    assert "- FEB: no full-row duplicates" in out
    assert "PivotSummary — dupes skipped: no header row detected" in out
    row("qa_report", "dupes_full_row_section", "PASS")


def check_prior_sections():
    ensure_fixtures()
    sys.path.insert(0, str(SCRIPTS))
    import qa_report as Q
    tmp = Path(tempfile.mkdtemp(prefix="ZZ-Test-qa-prior-"))
    man = tmp / "manifest.jsonl"
    idx = tmp / "absorbed-sheets.json"
    idx.write_text(json.dumps({"version": 1, "sheets": [], "edges": []}))
    Q.ARCHIVE_MANIFEST = man
    Q.INDEX_PATH = idx
    import hashlib
    cur = REGISTER_B.resolve()
    sha = hashlib.sha256(cur.read_bytes()).hexdigest()
    snap = tmp / "snap_prior.xlsx"
    import shutil
    shutil.copyfile(str(REGISTER_A), str(snap))
    snap_sha = hashlib.sha256(snap.read_bytes()).hexdigest()

    # no candidates -> no prior version found
    man.write_text("")
    kind, rec, sp = Q.find_prior(cur, sha)
    lines = []
    Q.render_prior(kind, rec, sp, cur, ["Ref"], lines)
    assert any("no prior version found" in l for l in lines), lines
    row("qa_report", "prior_no_candidates", "PASS")

    # identical file (archive sha equal) -> identical section, no diff rows
    man.write_text(json.dumps({"path": str(snap), "sha256": sha,
                               "snapshot_date": "2026-01-02",
                               "source_path": str(cur)}) + "\n")
    kind, rec, sp = Q.find_prior(cur, sha)
    assert kind == "identical", kind
    lines = []
    Q.render_prior(kind, rec, sp, cur, ["Ref"], lines)
    text = "\n".join(lines)
    assert "identical file" in text and "no diff rows" in text, text
    assert "NEW:" not in text
    row("qa_report", "prior_archive_identical_no_diff", "PASS")

    # archive prior with caller-declared keys -> row_diff summary
    man.write_text(json.dumps({"path": str(snap), "sha256": snap_sha,
                               "snapshot_date": "2026-01-02",
                               "source_path": str(cur)}) + "\n")
    kind, rec, sp = Q.find_prior(cur, sha)
    assert kind == "archive", kind
    lines = []
    Q.render_prior(kind, rec, sp, cur, ["Ref"], lines)
    text = "\n".join(lines)
    assert "row_diff summary (prior -> current):" in text, text
    assert "NEW: K-06" in text and "DROPPED: K-01" in text, text
    assert "field Amount" in text, text
    row("qa_report", "prior_archive_rowdiff_declared_keys", "PASS")

    # without keys the prior section is existence-only, never guessed keys
    lines = []
    Q.render_prior(kind, rec, sp, cur, [], lines)
    text = "\n".join(lines)
    assert "existence-only: --key not declared" in text, text
    assert "NEW:" not in text
    row("qa_report", "prior_existence_only_without_keys", "PASS")

    # index fallback (archive empty): differing sha -> existence-only, read-only
    man.write_text("")
    idx.write_text(json.dumps({"version": 1, "sheets": [
        {"id": "x", "path": str(cur), "role": "r", "owner": "o",
         "touch_cadence": "d", "sha256": snap_sha, "format": "xlsx",
         "macros": False, "client_data": False, "location_class": "local",
         "lock_state": "clean", "formula_density": 0.0,
         "staleness_status": "current", "signoff_state": "none"}],
        "edges": []}))
    before = idx.read_text()
    kind, rec, sp = Q.find_prior(cur, sha)
    assert kind == "index", kind
    lines = []
    Q.render_prior(kind, rec, sp, cur, ["Ref"], lines)
    text = "\n".join(lines)
    assert "read-only fallback" in text and "no snapshot file to diff" in text, text
    assert idx.read_text() == before, "qa_report wrote the index (day-one rule)"
    row("qa_report", "prior_index_fallback_read_only", "PASS")

    # index sha equal -> identical file section
    idx.write_text(json.dumps({"version": 1, "sheets": [
        {"id": "x", "path": str(cur), "role": "r", "owner": "o",
         "touch_cadence": "d", "sha256": sha, "format": "xlsx",
         "macros": False, "client_data": False, "location_class": "local",
         "lock_state": "clean", "formula_density": 0.0,
         "staleness_status": "current", "signoff_state": "none"}],
        "edges": []}))
    kind, rec, sp = Q.find_prior(cur, sha)
    assert kind == "identical", kind
    row("qa_report", "prior_index_identical", "PASS")


def check_day_one_index_read_only():
    ensure_fixtures()
    before = INDEX.read_text(encoding="utf-8") if INDEX.is_file() else None
    code, out = qa_report([str(HOSTILE)])
    assert code == 0, out
    after = INDEX.read_text(encoding="utf-8") if INDEX.is_file() else None
    assert before == after, "qa_report wrote absorbed-sheets.json (day-one rule)"
    row("qa_report", "index_read_only_day_one", "PASS")


def check_wip_tab_rule():
    sys.path.insert(0, str(SCRIPTS))
    import qa_report as Q
    assert Q.wip_tab("Sheet1") and Q.wip_tab("SHEET1") and Q.wip_tab("sheet2")
    assert Q.wip_tab("Sheet12")
    assert not Q.wip_tab("sheet")
    assert not Q.wip_tab("Sheet12x")
    assert not Q.wip_tab("LedgerH")
    row("qa_report", "wip_tab_regex_one_rule", "PASS")


def check_hidden_veryhidden_and_wip_content():
    ensure_fixtures()
    book = scratch_book("ZZ-Test-qa-hidden.xlsx", [
        ("Sheet9", "visible", [("a", "b")]),
        ("SecretH", "veryHidden", []),
        ("Data", "visible", [("k", "v")]),
    ])
    code, out = qa_report([str(book)])
    assert code == 0, out
    assert "Sheet9 — OUT-OF-SCOPE: unrenamed WIP tab" in out, out
    assert "SecretH — OUT-OF-SCOPE: hidden, empty tab" in out, out
    assert "in-scope: Data" in out, out
    row("qa_report", "hidden_veryhidden_wip_regardless_of_content", "PASS")


def check_out_flag():
    ensure_fixtures()
    code, out = qa_report([str(HOSTILE), "--out", str(HOSTILE)])
    assert code == 2 and "refused" in out, (code, out)
    tmp = Path(tempfile.mkdtemp(prefix="ZZ-Test-qa-out-"))
    target = tmp / "report.md"
    code, out = qa_report([str(HOSTILE), "--out", str(target)])
    assert code == 0, out
    assert target.is_file() and "Intake QA sheet" in target.read_text(encoding="utf-8")
    row("qa_report", "out_confined_and_writes", "PASS")


def check_xlsm_refusal():
    ensure_fixtures()
    book = FIXTURES / "ZZ-Test-price_list.xlsm"
    code, out = qa_report([str(book)])
    assert code == 2, (code, out)
    assert "metadata-only inventory, not validated" in out, out
    proc = subprocess.run([sys.executable, str(SCRIPTS / "qa_report.py"), str(book)],
                          cwd=str(ROOT), capture_output=True, text=True)
    assert proc.stdout.strip() == "", proc.stdout
    row("qa_report", "xlsm_refusal_exit2_no_body", "PASS")


def check_date1904_note():
    ensure_fixtures()
    book = FIXTURES / "ZZ-Test-mgmt_accounts_1904.xlsx"
    code, out = qa_report([str(book)])
    assert code == 0, out
    assert "date1904 epoch detected" in out, out
    row("qa_report", "date1904_flagged_note", "PASS")


def check_fail_closed():
    code, out = qa_report([str(ROOT / "state" / "no_such_source.xlsx")])
    assert code == 2 and "refused" in out, (code, out)
    code, out = qa_report([str(HOSTILE), "--key"])
    assert code == 2, (code, out)
    row("qa_report", "fail_closed_exit2", "PASS")


def main():
    check_wip_tab_rule()
    check_structure_out_of_scope()
    check_validate_findings_verbatim()
    check_dupes_section()
    check_prior_sections()
    check_day_one_index_read_only()
    check_hidden_veryhidden_and_wip_content()
    check_out_flag()
    check_xlsm_refusal()
    check_date1904_note()
    check_fail_closed()
    fails = [r for r in ROWS if r[2] != "PASS"]
    print("checks_qa: %d pass, %d fail" % (len(ROWS) - len(fails), len(fails)))
    return 1 if fails else 0


if __name__ == "__main__":
    raise SystemExit(main())
