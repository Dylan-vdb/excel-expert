#!/usr/bin/env python3
"""checks_sqlite — sqlite-lane checks for the excel smart-tool directory.

Rows (S9 slice 3 / sqlite-lane acceptance AC1): check_extract_to_db_contract4,
check_validate_core_contract5, check_reconcile_totals_contract9. Standalone:
exit 0 green; the merged gate invokes this file with python tests/checks_sqlite.py
once the lane is merged.

Fixtures are synthetic ZZ-Test only; scratch workbooks created here carry the
ZZ-Test prefix and live outside the repo. No client-identifiable content.
"""
import hashlib
import json
import os
import shutil
import sqlite3
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "state" / "fixtures"
SCRIPTS = ROOT / "smart-functions"
EXPECTED = [
    "ZZ-Test-mgmt_accounts.xlsx",
    "ZZ-Test-mgmt_accounts_1904.xlsx",
    "ZZ-Test-price_list.xlsm",
    "ZZ-Test-csv_export.csv",
    "ZZ-Test-broking_hostile.xlsx",
    "ZZ-Test-register_vA.xlsx",
    "ZZ-Test-register_vB.xlsx",
]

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


def ensure_fixtures():
    if all((FIXTURES / name).is_file() for name in EXPECTED):
        return
    code, out = run_script([str(ROOT / "tests" / "make_fixtures.py")])
    if code != 0:
        raise AssertionError("fixtures generation failed: %s" % out[-500:])


def sha_of(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def db_rows(db_path, sql, params=()):
    conn = sqlite3.connect(str(db_path))
    try:
        cur = conn.cursor()
        cur.execute(sql, params)
        return cur.fetchall()
    finally:
        conn.close()


def table_columns(db_path, table):
    conn = sqlite3.connect(str(db_path))
    try:
        cur = conn.cursor()
        cur.execute('PRAGMA table_info("%s")' % table)
        return [row[1] for row in cur.fetchall()]
    finally:
        conn.close()


def scratch_db(name):
    path = ROOT / "state" / name
    if path.exists():
        path.unlink()
    return path


# --------------------------------------------------------------------------
# contract 4
# --------------------------------------------------------------------------

def check_extract_to_db_contract4():
    workbook = FIXTURES / "ZZ-Test-mgmt_accounts.xlsx"
    before = sha_of(workbook)
    db = scratch_db("checks_sqlite_e4.sqlite")
    code, out = run_script([str(SCRIPTS / "extract_to_db.py"),
                            str(workbook), "--db", str(db)])
    if code != 0:
        row("extract_to_db", "check_extract_to_db_contract4", "FAIL", out[-800:])
        return False
    problems = []
    # slug tables exist
    tables = {r[0] for r in db_rows(db, "SELECT name FROM sqlite_master WHERE type='table'")}
    for slug in ("income_statement", "tb", "mapping"):
        if slug not in tables:
            problems.append("missing slug table %s" % slug)
    # _extracts columns locked: workbook sha256, extracted_at, script version
    cols = table_columns(db, "_extracts")
    for needed in ("sha256", "extracted_at", "script_version"):
        if needed not in cols:
            problems.append("_extracts missing column %s (have %s)" % (needed, cols))
    rows_meta = db_rows(db, "SELECT sha256, script_version FROM _extracts")
    if not rows_meta:
        problems.append("_extracts empty")
    else:
        digest = sha_of(workbook)
        if digest not in [r[0] for r in rows_meta]:
            problems.append("_extracts sha256 does not match workbook")
        if not rows_meta[0][1]:
            problems.append("_extracts script_version empty")
    # quarantine: the ambiguous 01/02/2026 lands quarantined, never guessed
    q = db_rows(db, "SELECT sheet, cell, raw, reason FROM quarantine")
    amb = [r for r in q if r[1] == "B5" and "01/02/2026" in (r[2] or "")]
    if len(amb) != 1 or amb[0][3] != "ambiguous_date":
        problems.append("ambiguous 01/02/2026 not quarantined exactly once: %r" % (q,))
    if any("2026-02-01" == r[0] for r in db_rows(db, 'SELECT "date" FROM tb WHERE "date" IS NOT NULL')):
        problems.append("ambiguous date guessed into the table")
    # dates ISO 1904-corrected: same ISO dates from the 1904 workbook
    db1904 = scratch_db("checks_sqlite_e4_1904.sqlite")
    code2, out2 = run_script([str(SCRIPTS / "extract_to_db.py"),
                              str(FIXTURES / "ZZ-Test-mgmt_accounts_1904.xlsx"),
                              "--db", str(db1904)])
    if code2 != 0:
        problems.append("1904 extract failed: %s" % out2[-300:])
    else:
        plain = [r[0] for r in db_rows(db, 'SELECT statement_date FROM income_statement ORDER BY rowid')]
        shifted = [r[0] for r in db_rows(db1904, 'SELECT statement_date FROM income_statement ORDER BY rowid')]
        if plain != shifted:
            problems.append("1904 dates not normalized to same ISO: %r vs %r" % (plain, shifted))
    # AGENTS.md:96 extract side logs unresolved external links
    if "unresolved" not in out:
        problems.append("extract side unresolved external links not logged")
    # macro workbook never extracted
    dbx = scratch_db("checks_sqlite_e4_xlsm.sqlite")
    code3, out3 = run_script([str(SCRIPTS / "extract_to_db.py"),
                              str(FIXTURES / "ZZ-Test-price_list.xlsm"), "--db", str(dbx)])
    if code3 != 0:
        problems.append("xlsm run should skip, got exit %d: %s" % (code3, out3[-300:]))
    else:
        if "cache_only" in out3 or "price_list" in [r[0] for r in db_rows(dbx, "SELECT name FROM sqlite_master WHERE type='table'")]:
            problems.append("xlsm extracted despite metadata-only inventory")
        if "metadata-only" not in out3:
            problems.append("xlsm skip not logged")
    # pivot/cache sheet skipped with source-table advice
    tmp = Path(tempfile.mkdtemp(prefix="ZZ-Test-checks-"))
    try:
        pivot = tmp / "ZZ-Test-pivotcheck.xlsx"
        import xlsxwriter
        wb = xlsxwriter.Workbook(str(pivot))
        ws = wb.add_worksheet("Data")
        ws.write(0, 0, "A")
        ws.write(1, 0, 1)
        pc = wb.add_worksheet("PivotCache1")
        pc.write(0, 0, "pivot")
        wb.close()
        dbp = scratch_db("checks_sqlite_e4_pivot.sqlite")
        code4, out4 = run_script([str(SCRIPTS / "extract_to_db.py"),
                                  str(pivot), "--db", str(dbp)])
        if code4 != 0:
            problems.append("pivot run failed: %s" % out4[-300:])
        else:
            if "cache_only" not in out4 or "source table" not in out4:
                problems.append("pivot skip not logged with advice: %s" % out4[-300:])
            if "pivotcache1" in [r[0] for r in db_rows(dbp, "SELECT name FROM sqlite_master WHERE type='table'")]:
                problems.append("pivot sheet extracted")
        # warn-on-mismatch (AGENTS.md:94-95): a cache sheet whose cached
        # values disagree with the source table warns; an agreeing copy stays
        # silent; cache_only flag and source-table advice unchanged
        stale = tmp / "ZZ-Test-pivotstale.xlsx"
        import xlsxwriter as _xw
        wbs = _xw.Workbook(str(stale))
        d = wbs.add_worksheet("Data")
        d.write(0, 0, "A"); d.write(1, 0, 1); d.write(2, 0, 2)
        pc = wbs.add_worksheet("PivotCache1")
        pc.write(0, 0, "A"); pc.write(1, 0, 9); pc.write(2, 0, 2)
        wbs.close()
        dbs = scratch_db("checks_sqlite_e4_stale.sqlite")
        code5, out5 = run_script([str(SCRIPTS / "extract_to_db.py"),
                                 str(stale), "--db", str(dbs)])
        if code5 != 0:
            problems.append("stale-pivot extract failed: %s" % out5[-300:])
        else:
            if "cache_only" not in out5 or "source table" not in out5:
                problems.append("stale-pivot skip lost advice: %s" % out5[-300:])
            if "mismatch" not in out5.lower():
                problems.append("stale pivot cache not warned: %s" % out5[-300:])
        fresh = tmp / "ZZ-Test-pivotfresh.xlsx"
        wbf = _xw.Workbook(str(fresh))
        d2 = wbf.add_worksheet("Data")
        d2.write(0, 0, "A"); d2.write(1, 0, 1); d2.write(2, 0, 2)
        pc2 = wbf.add_worksheet("PivotCache1")
        pc2.write(0, 0, "A"); pc2.write(1, 0, 1); pc2.write(2, 0, 2)
        wbf.close()
        dbf = scratch_db("checks_sqlite_e4_fresh.sqlite")
        code6, out6 = run_script([str(SCRIPTS / "extract_to_db.py"),
                                  str(fresh), "--db", str(dbf)])
        if code6 != 0:
            problems.append("fresh-pivot extract failed: %s" % out6[-300:])
        elif "mismatch" in out6.lower():
            problems.append("agreeing cache warned anyway: %s" % out6[-300:])
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    # writes only under state/: a db outside state/ is refused before any write
    outside = Path(tempfile.mkdtemp(prefix="ZZ-Test-checks-")) / "outside.sqlite"
    code5, out5 = run_script([str(SCRIPTS / "extract_to_db.py"),
                              str(workbook), "--db", str(outside)])
    if code5 == 0 or outside.exists():
        problems.append("extract outside state/ not refused")
    shutil.rmtree(outside.parent, ignore_errors=True)
    # writes only under state/: source untouched, db under state/
    after = sha_of(workbook)
    if before != after:
        problems.append("source workbook changed by extraction")
    if not str(db).replace("\\", "/").startswith(str(ROOT).replace("\\", "/") + "/state/"):
        problems.append("db outside state/")
    detail = "\n".join(problems) if problems else ""
    row("extract_to_db", "check_extract_to_db_contract4",
        "PASS" if not problems else "FAIL", detail)
    return not problems


# --------------------------------------------------------------------------
# contract 5
# --------------------------------------------------------------------------

def check_validate_core_contract5():
    workbook = FIXTURES / "ZZ-Test-mgmt_accounts.xlsx"
    db = scratch_db("checks_sqlite_v5.sqlite")
    code, out = run_script([str(SCRIPTS / "extract_to_db.py"),
                            str(workbook), "--db", str(db)])
    if code != 0:
        row("validate_core", "check_validate_core_contract5", "FAIL",
            "extract failed: %s" % out[-400:])
        return False
    problems = []
    code, out = run_script([str(SCRIPTS / "validate_core.py"), str(db), "--json"])
    if code != 0:
        row("validate_core", "check_validate_core_contract5", "FAIL",
            "exit %d: %s" % (code, out[-600:]))
        return False
    try:
        payload = json.loads(out[out.index("{"):])
    except ValueError as exc:
        row("validate_core", "check_validate_core_contract5", "FAIL",
            "--json not parseable: %s / %s" % (exc, out[-300:]))
        return False
    counts = payload.get("counts", {})
    for key in ("duplicate_key_rows", "unparseable_dates",
                "numeric_coercion_failures", "missing_empty_headers"):
        if not isinstance(counts.get(key), int):
            problems.append("counts missing %s in %r" % (key, counts))
    if counts.get("unparseable_dates") != 1:
        problems.append("unparseable_dates != quarantine count 1: %r" % counts)
    findings = payload.get("findings", [])
    provenances = [f.get("cell", "") for f in findings]
    if not any("TB!B5" in p for p in provenances):
        problems.append("quarantine finding lost provenance: %r" % provenances[:6])
    if not any("Mapping!C1" in p for p in provenances):
        problems.append("empty-header finding lost provenance: %r" % provenances[:6])
    for f in findings:
        if not f.get("check") or not f.get("cell"):
            problems.append("finding without provenance: %r" % f)
    # human mode still exit 0 with findings lines
    code, out = run_script([str(SCRIPTS / "validate_core.py"), str(db)])
    if code != 0 or "finding" not in out:
        problems.append("human mode broken: exit %d out %s" % (code, out[-300:]))
    # workbook mode shares the same checks
    code, out = run_script([str(SCRIPTS / "validate_core.py"), str(workbook), "--json"])
    if code != 0:
        problems.append("workbook mode exit %d: %s" % (code, out[-300:]))
    else:
        try:
            payload2 = json.loads(out[out.index("{"):])
        except ValueError:
            payload2 = {}
        if payload2.get("counts", {}).get("unparseable_dates") != 1:
            problems.append("workbook mode counts off: %r" % payload2.get("counts"))
    # metadata-only workbook refused loudly
    code, out = run_script([str(SCRIPTS / "validate_core.py"),
                            str(FIXTURES / "ZZ-Test-price_list.xlsm")])
    if code == 0:
        problems.append("xlsm validate should refuse")
    detail = "\n".join(problems) if problems else ""
    row("validate_core", "check_validate_core_contract5",
        "PASS" if not problems else "FAIL", detail)
    return not problems


# --------------------------------------------------------------------------
# contract 9
# --------------------------------------------------------------------------

def check_reconcile_totals_contract9():
    workbook = FIXTURES / "ZZ-Test-mgmt_accounts.xlsx"
    db = scratch_db("checks_sqlite_r9.sqlite")
    code, out = run_script([str(SCRIPTS / "extract_to_db.py"),
                            str(workbook), "--db", str(db)])
    if code != 0:
        row("reconcile_totals", "check_reconcile_totals_contract9", "FAIL",
            "extract failed: %s" % out[-400:])
        return False
    db_before = sha_of(db)
    wb_before = sha_of(workbook)
    problems = []
    code, out = run_script([str(SCRIPTS / "reconcile_totals.py"), str(db), str(workbook)])
    if code != 0:
        row("reconcile_totals", "check_reconcile_totals_contract9", "FAIL",
            "exit %d: %s" % (code, out[-600:]))
        return False
    lines = [ln for ln in out.splitlines()
             if ln.startswith("reconcile ") and " declared=" in ln]
    if not lines:
        problems.append("no reconcile lines: %s" % out[-300:])
    import re
    pattern = re.compile(
        r"^reconcile .+!([A-Z]+\d+) declared=\S+ computed=\S+ delta=\S+ "
        r"tolerance=\S+ (ok|MISMATCH|declared_not_numeric|declared_uncached_formula)$")
    bad = [ln for ln in lines if not pattern.match(ln)]
    if bad:
        problems.append("reconcile line shape broken: %r" % bad[:3])
    if not any("Income Statement!B8" in ln for ln in lines):
        problems.append("declared Total row provenance missing: %r" % lines[:6])
    if "declared=" not in out or "computed=" not in out or "delta=" not in out:
        problems.append("declared/computed/delta missing")
    # never edits: db and workbook unchanged
    if sha_of(db) != db_before:
        problems.append("reconcile edited the db")
    if sha_of(workbook) != wb_before:
        problems.append("reconcile edited the workbook")
    # --tolerance flag honoured
    code, out = run_script([str(SCRIPTS / "reconcile_totals.py"), str(db),
                            str(workbook), "--tolerance", "0.5"])
    if code != 0 or "tolerance=0.5" not in out:
        problems.append("--tolerance broken: exit %d out %s" % (code, out[-300:]))
    # literal declared total reconciles within tolerance on a synthetic sheet
    tmp = Path(tempfile.mkdtemp(prefix="ZZ-Test-checks-"))
    try:
        import xlsxwriter
        lit = tmp / "ZZ-Test-literal-totals.xlsx"
        wb = xlsxwriter.Workbook(str(lit))
        ws = wb.add_worksheet("Totals")
        ws.write(0, 0, "Item"); ws.write(0, 1, "Amount")
        ws.write(1, 0, "a"); ws.write(1, 1, 10)
        ws.write(2, 0, "b"); ws.write(2, 1, 20)
        ws.write(3, 0, "c"); ws.write(3, 1, 30)
        ws.write(4, 0, "Total"); ws.write(4, 1, 60)
        wb.close()
        dbl = scratch_db("checks_sqlite_r9_lit.sqlite")
        code, out = run_script([str(SCRIPTS / "extract_to_db.py"),
                                str(lit), "--db", str(dbl)])
        if code != 0:
            problems.append("literal extract failed: %s" % out[-300:])
        else:
            code, out = run_script([str(SCRIPTS / "reconcile_totals.py"),
                                    str(dbl), str(lit)])
            if code != 0:
                problems.append("literal reconcile exit %d: %s" % (code, out[-300:]))
            else:
                line = [ln for ln in out.splitlines() if ln.startswith("reconcile Totals!")]
                if not line or " ok" not in line[0]:
                    problems.append("literal total not ok: %r" % line[:3])
                if line and "declared=60" not in line[0]:
                    problems.append("declared value wrong: %r" % line[:2])
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    # regression rows (retry): formula detail cells reconcile through their
    # cached workbook values aligned to the extracted region, never a bare
    # CAST of the verbatim formula text; a Total label outside the first
    # column still reconciles its total
    tmp2 = Path(tempfile.mkdtemp(prefix="ZZ-Test-checks-"))
    try:
        import xlsxwriter
        frm = tmp2 / "ZZ-Test-formula-detail.xlsx"
        wb = xlsxwriter.Workbook(str(frm))
        ws = wb.add_worksheet("Items")
        ws.write(0, 0, "Item"); ws.write(0, 1, "Amount")
        ws.write(1, 0, "a"); ws.write_formula(1, 1, "=1+9", None, 10)
        ws.write(2, 0, "b"); ws.write_formula(2, 1, "=2+18", None, 20)
        ws.write(3, 0, "Total"); ws.write(3, 1, 30)
        wb.close()
        dbf = scratch_db("checks_sqlite_r9_frm.sqlite")
        code, out = run_script([str(SCRIPTS / "extract_to_db.py"),
                                str(frm), "--db", str(dbf)])
        if code != 0:
            problems.append("formula extract failed: %s" % out[-300:])
        else:
            code, out = run_script([str(SCRIPTS / "reconcile_totals.py"),
                                    str(dbf), str(frm)])
            if code != 0:
                problems.append("formula reconcile exit %d: %s" % (code, out[-300:]))
            else:
                line = [ln for ln in out.splitlines() if ln.startswith("reconcile Items!")]
                if not line or " ok" not in line[0]:
                    problems.append("formula-detail total not ok (CAST of formula text?): %r" % line[:3])
                if line and "computed=30" not in line[0]:
                    problems.append("formula-detail computed wrong: %r" % line[:2])
        lbl = tmp2 / "ZZ-Test-label-outside.xlsx"
        wb2 = xlsxwriter.Workbook(str(lbl))
        ws2 = wb2.add_worksheet("Ledger")
        ws2.write(0, 0, "Code"); ws2.write(0, 1, "Label"); ws2.write(0, 2, "Amount")
        ws2.write(1, 0, "K-1"); ws2.write(1, 1, "Revenue"); ws2.write(1, 2, 100)
        ws2.write(2, 0, "K-2"); ws2.write(2, 1, "Expenses"); ws2.write(2, 2, 40)
        ws2.write(3, 0, "ZZ-T"); ws2.write(3, 1, "Total"); ws2.write(3, 2, 140)
        wb2.close()
        dbl2 = scratch_db("checks_sqlite_r9_lbl.sqlite")
        code, out = run_script([str(SCRIPTS / "extract_to_db.py"),
                                str(lbl), "--db", str(dbl2)])
        if code != 0:
            problems.append("label extract failed: %s" % out[-300:])
        else:
            code, out = run_script([str(SCRIPTS / "reconcile_totals.py"),
                                    str(dbl2), str(lbl)])
            if code != 0:
                problems.append("label reconcile exit %d: %s" % (code, out[-300:]))
            else:
                line = [ln for ln in out.splitlines() if ln.startswith("reconcile Ledger!")]
                if not line or " ok" not in line[0]:
                    problems.append("label-outside-first-column total missing: %r" % line[:3])
                if line and "computed=140" not in line[0]:
                    problems.append("label total computed wrong: %r" % line[:2])
    finally:
        shutil.rmtree(tmp2, ignore_errors=True)
    # regression row (remediation-2): header-not-row-1 sheets reconcile
    # worksheet-exact -- junk rows above a row-3 header, a labelled Total row
    # with an agreeing total must reconcile ok with exact provenance, and a
    # merged-header field row whose column header reads Total must not mint
    # a declared row from the header itself
    tmp3 = Path(tempfile.mkdtemp(prefix="ZZ-Test-checks-"))
    try:
        import xlsxwriter
        off = tmp3 / "ZZ-Test-header-offset.xlsx"
        wb = xlsxwriter.Workbook(str(off))
        ws = wb.add_worksheet("Ledger")
        ws.write(0, 0, "bank dump")
        ws.write(1, 0, "downloaded")
        ws.write(2, 0, "Account"); ws.write(2, 1, "Amount")
        ws.write(3, 0, "ZZ-1"); ws.write(3, 1, 10)
        ws.write(4, 0, "ZZ-2"); ws.write(4, 1, 20)
        ws.write(5, 0, "ZZ-3"); ws.write(5, 1, 30)
        ws.write(6, 0, "Total"); ws.write(6, 1, 60)
        wb.close()
        dbo = scratch_db("checks_sqlite_r9_off.sqlite")
        code, out = run_script([str(SCRIPTS / "extract_to_db.py"),
                                str(off), "--db", str(dbo)])
        if code != 0:
            problems.append("header-offset extract failed: %s" % out[-300:])
        else:
            code, out = run_script([str(SCRIPTS / "reconcile_totals.py"),
                                    str(dbo), str(off)])
            if code != 0:
                problems.append("header-offset reconcile exit %d: %s"
                                % (code, out[-300:]))
            else:
                line = [ln for ln in out.splitlines()
                        if ln.startswith("reconcile Ledger!")]
                if not line or " ok" not in line[0]:
                    problems.append("header-offset total not ok: %r" % line[:3])
                if line and "Ledger!B7 declared=60.0 computed=60.0" not in line[0]:
                    problems.append("header-offset provenance/value wrong: %r"
                                    % line[:2])
        mrg = tmp3 / "ZZ-Test-merged-total-header.xlsx"
        wb2 = xlsxwriter.Workbook(str(mrg))
        ws2 = wb2.add_worksheet("Data")
        ws2.merge_range(0, 0, 0, 3, "Merged Header Block")
        ws2.write(1, 0, "Name"); ws2.write(1, 1, "Qty")
        ws2.write(1, 2, "Price"); ws2.write(1, 3, "Total")
        ws2.write(2, 0, "a"); ws2.write(2, 1, 2)
        ws2.write(3, 0, "b"); ws2.write(3, 1, 3)
        ws2.write(4, 0, "Total"); ws2.write(4, 1, 5)
        wb2.close()
        dbm = scratch_db("checks_sqlite_r9_mrg.sqlite")
        code, out = run_script([str(SCRIPTS / "extract_to_db.py"),
                                str(mrg), "--db", str(dbm)])
        if code != 0:
            problems.append("merged-header extract failed: %s" % out[-300:])
        else:
            code, out = run_script([str(SCRIPTS / "reconcile_totals.py"),
                                    str(dbm), str(mrg)])
            if code != 0:
                problems.append("merged-header reconcile exit %d: %s"
                                % (code, out[-300:]))
            else:
                lines = [ln for ln in out.splitlines()
                         if ln.startswith("reconcile Data!")]
                ok_lines = [ln for ln in lines if " ok" in ln]
                if not ok_lines or "Data!B5 declared=5.0 computed=5.0" not in ok_lines[0]:
                    problems.append("merged-header total wrong: %r" % lines[:4])
                if any("!D2 " in ln or "!B2 " in ln for ln in lines):
                    problems.append("header row minted a declared row: %r" % lines[:4])
                if any("MISMATCH" in ln for ln in lines):
                    problems.append("merged-header false MISMATCH: %r" % lines[:4])
    finally:
        shutil.rmtree(tmp3, ignore_errors=True)
    detail = "\n".join(problems) if problems else ""
    row("reconcile_totals", "check_reconcile_totals_contract9",
        "PASS" if not problems else "FAIL", detail)
    return not problems


# --------------------------------------------------------------------------
# S1 parser hardening: hostile book + closed gates (xl-008 slice s1-parser)
# --------------------------------------------------------------------------

def check_s1_parser_rows():
    os.environ["EXCEL_SMART_RUN_DATE"] = "2026-10-31"  # lanes freeze the run clock
    problems = []
    hostile = FIXTURES / "ZZ-Test-broking_hostile.xlsx"
    before = sha_of(hostile)
    db = scratch_db("checks_sqlite_s1_hostile.sqlite")
    code, out = run_script([str(SCRIPTS / "extract_to_db.py"),
                            str(hostile), "--db", str(db)])
    if code != 0:
        row("s1_parser", "check_s1_parser_rows", "FAIL",
            "hostile extract exit %d: %s" % (code, out[-500:]))
        return False
    q = db_rows(db, "SELECT sheet, cell, raw, reason FROM quarantine")
    err = [r for r in q if r[3] == "error_literal"]
    want = {("FEB", "C6", "#REF!"), ("MARCH2026", "C4", "#VALUE!"),
            ("NOV26", "C4", "#DIV/0!")}
    got = {(r[0], r[1], r[2]) for r in err}
    if got != want:
        problems.append("error_literal rows wrong: %r want %r" % (sorted(got), sorted(want)))
    # strings column intact: entity/alias drift pass through verbatim
    ent = db_rows(db, 'SELECT entity FROM feb ORDER BY rowid')
    if [r[0] for r in ent][:4] != ["ZZ-Test Broker A", "ZZ-Test Broker B",
                                   "ZZ-Test Broker C", "ZZ-Test Broker D"]:
        problems.append("entity strings mangled: %r" % (ent[:4],))
    ali = db_rows(db, "SELECT alias FROM feb WHERE ref=1")
    if ali != [("ZZ-Test broker a",)]:
        problems.append("alias drift string not preserved verbatim: %r" % (ali,))
    # parens accounting negatives parse negative; plain numbers unchanged
    amt = db_rows(db, "SELECT ref, amount FROM feb ORDER BY rowid")
    if amt[0][1] != -1234.56 or amt[2][1] != -1100000.0 or amt[1][1] != 12500.5:
        problems.append("feb amounts wrong: %r" % (amt[:4],))
    if db_rows(db, "SELECT amount FROM march2026 WHERE ref=4") != [(-9800.0,)]:
        problems.append("(R 9 800,00) not negative: %r" % db_rows(db, "SELECT amount FROM march2026 WHERE ref=4"))
    if db_rows(db, "SELECT amount FROM nov26 WHERE ref=3") != [(-1234.56,)]:
        problems.append("(1 234,56) not negative")
    if db_rows(db, "SELECT amount FROM march2026 WHERE ref=1") != [(4250.75,)]:
        problems.append("R4 250,75 plain parse broken")
    # dot-dates day-first by locale, never MM.DD
    if db_rows(db, "SELECT dotdate FROM nov26 WHERE ref=1") != [("2026-11-10",)]:
        problems.append("10.11.2026 not day-first: %r" % db_rows(db, "SELECT dotdate FROM nov26 WHERE ref=1"))
    if db_rows(db, "SELECT dotdate FROM feb WHERE ref=1") != [("2026-02-05",)]:
        problems.append("05.02.2026 not day-first")
    # year-less: adjacent month quarantines never guess; non-adjacent run-year
    yl = db_rows(db, "SELECT yearlessdate FROM nov26 ORDER BY rowid LIMIT 4")
    if yl != [(None,)] * 4:
        problems.append("yearless adjacent month not quarantined: %r" % (yl,))
    amb = [r for r in q if r[3] == "ambiguous_date" and r[0] == "NOV26"]
    if sorted((r[1], r[2]) for r in amb) != [("E3", "10.11"), ("E4", "25.11"),
                                             ("E5", "30.11"), ("E6", "18.11")]:
        problems.append("yearless adjacent quarantine rows wrong: %r" % (amb,))
    if db_rows(db, "SELECT yearlessdate FROM feb WHERE ref=1") != [("2026-02-05",)]:
        problems.append("yearless non-adjacent run-year parse broken")
    if db_rows(db, "SELECT yearlessdate FROM march2026 WHERE ref=1") != [("2026-03-15",)]:
        problems.append("yearless march run-year parse broken")
    # ISO any column parses unambiguous; slash year-first stays unparseable;
    # near-miss literals stay strings (closed gate, no over-match)
    tmp = Path(tempfile.mkdtemp(prefix="ZZ-Test-checks-"))
    try:
        import xlsxwriter
        iso = tmp / "ZZ-Test-s1iso.xlsx"
        wb = xlsxwriter.Workbook(str(iso))
        ws = wb.add_worksheet("Data")
        ws.write(0, 0, "Date"); ws.write(0, 1, "Amount")
        ws.write(1, 0, "2026-10-31"); ws.write(1, 1, 10)
        ws.write(2, 0, "2026/10/31"); ws.write(2, 1, 20)
        ws.write(3, 0, "note"); ws.write(3, 1, "#ref!")
        ws.write(4, 0, "tag"); ws.write(4, 1, "#FOO!")
        wb.close()
        dbi = scratch_db("checks_sqlite_s1_iso.sqlite")
        code, out = run_script([str(SCRIPTS / "extract_to_db.py"),
                                str(iso), "--db", str(dbi)])
        if code != 0:
            problems.append("iso extract exit %d" % code)
        else:
            dates = db_rows(dbi, "SELECT date FROM data ORDER BY rowid")
            if dates[0][0] != "2026-10-31":
                problems.append("ISO 2026-10-31 not parsed unambiguous: %r" % (dates[:3],))
            qi = db_rows(dbi, "SELECT cell, raw, reason FROM quarantine")
            slash = [r for r in qi if "2026/10/31" in (r[1] or "")]
            if not slash or slash[0][2] != "unparseable_date":
                problems.append("slash year-first not quarantined unparseable_date: %r" % (slash,))
            allrows = db_rows(dbi, "SELECT date, amount FROM data ORDER BY rowid")
            if allrows[2] != ("note", "#ref!"):
                problems.append("#ref! over-matched: %r" % (allrows,))
            if any(r[2] == "error_literal" for r in qi):
                problems.append("near-miss literals quarantined as error_literal: %r" % (qi,))
            if allrows[3] != ("tag", "#FOO!"):
                problems.append("#FOO! string not preserved: %r" % (allrows,))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    # reconcile: error literals collected unresolved, never silently excluded,
    # never substituted 0; totals math unchanged (ok lines, no MISMATCH)
    code, out = run_script([str(SCRIPTS / "reconcile_totals.py"), str(db),
                            str(hostile), "--json"])
    if code != 0:
        problems.append("hostile reconcile exit %d: %s" % (code, out[-400:]))
    else:
        for cell in ("FEB!C6", "MARCH2026!C4", "NOV26!C4"):
            if cell not in out:
                problems.append("unresolved error literal %s not reported" % cell)
        if "raw='#REF!'" not in out or "raw='#VALUE!'" not in out or "raw='#DIV/0!'" not in out:
            problems.append("unresolved raws missing from warn lines")
        try:
            payload = json.loads(out[out.index("{"):])
        except ValueError as exc:
            payload = {}
            problems.append("reconcile --json not parseable: %s" % exc)
        uns = payload.get("unresolved_error_literals") or []
        cells = sorted(e.get("cell") for e in uns)
        if cells != ["FEB!C6", "MARCH2026!C4", "NOV26!C4"]:
            problems.append("unresolved_error_literals wrong: %r" % (cells,))
        for sheet in ("FEB", "MARCH2026", "NOV26"):
            if not any(ln.startswith("reconcile %s!C7" % sheet) and " ok" in ln
                       for ln in out.splitlines()):
                problems.append("%s total not ok (never substitute 0)" % sheet)
        if "MISMATCH" in out:
            problems.append("false MISMATCH on hostile book")
    # validate_core: error_literal findings + counts not missed
    code, out = run_script([str(SCRIPTS / "validate_core.py"), str(db), "--json"])
    if code != 0:
        problems.append("validate hostile exit %d" % code)
    else:
        try:
            payload = json.loads(out[out.index("{"):])
        except ValueError:
            payload = {}
        errf = [f for f in payload.get("findings", []) if f.get("check") == "error_literals"]
        if sorted(f.get("cell") for f in errf) != ["FEB!C6", "MARCH2026!C4", "NOV26!C4"]:
            problems.append("error_literals findings wrong: %r" % (errf,))
        cnt = payload.get("counts", {}).get("error_literals")
        if cnt != 3:
            problems.append("error_literals count wrong: %r" % cnt)
        detail = [f for f in errf if "reason=error_literal raw='#REF!'" in f.get("detail", "")]
        if not detail:
            problems.append("error_literal finding detail missing reason/raw")
    if sha_of(hostile) != before:
        problems.append("hostile book changed by the lane")
    detail = "\n".join(problems) if problems else ""
    row("s1_parser", "check_s1_parser_rows", "PASS" if not problems else "FAIL", detail)
    return not problems


def main():
    ensure_fixtures()
    ok4 = check_extract_to_db_contract4()
    ok5 = check_validate_core_contract5()
    ok9 = check_reconcile_totals_contract9()
    oks1 = check_s1_parser_rows()
    fails = [r for r in ROWS if r[2] == "FAIL"]
    print("")
    print("checks_sqlite: %d pass, %d fail" % (len(ROWS) - len(fails), len(fails)))
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
