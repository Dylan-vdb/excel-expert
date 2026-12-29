#!/usr/bin/env python3
"""run_checks — the repository verify gate for the excel smart-tool directory.

Contract (S9 slice 5 / fixtures-gate): integration matrix over the ten core
scripts plus the xl pytest suite; exit non-zero on any failure; prints a
pass/fail matrix naming script -> check -> result. Must fit the factory
verify budget (`.factory.json` verify_timeout_ms 900000) together with
fixtures generation and the pytest suite.

Early state (wave 1, before the lanes merge): exits zero with the xl pytest
suite green plus the checks that already hold. Lane check files that are not
yet merged are skipped WITHOUT failing; once a lane's checks file exists
(lanes merged) it is invoked with `python <file>` and a nonzero exit from a
present lane check fails this gate — a merged lane's broken script is never
skipped. At PR state every lane is merged, so the full ten-script matrix runs
through the lanes' own check files.

POPIA AC3: every fixture under state/fixtures/ must start ZZ-Test (synthetic
only). The PM verify #4 name grep stays outside this file by design.
"""
import json
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "state" / "fixtures"
EXPECTED_FIXTURES = [
    "ZZ-Test-mgmt_accounts.xlsx",
    "ZZ-Test-mgmt_accounts_1904.xlsx",
    "ZZ-Test-price_list.xlsm",
    "ZZ-Test-csv_export.csv",
    "ZZ-Test-csv_export_baseline.json",
    "ZZ-Test-broking_hostile.xlsx",
    "ZZ-Test-register_vA.xlsx",
    "ZZ-Test-register_vB.xlsx",
    "ZZ-Test-calibration.xlsx",
    "ZZ-Test-calibration.json",
    "ZZ-Test-formula_clean.xlsx",
    "ZZ-Test-formula_seeded.xlsx",
    "ZZ-Test-formula_seeded.json",
    "ZZ-Test-reconcile.xlsx",
]
LANE_CHECKS = [
    ("evidence", "tests/checks_evidence.py"),
    ("formula_audit", "tests/checks_formula_audit.py"),
    ("readtrio", "tests/checks_readtrio.py"),
    ("sqlite", "tests/checks_sqlite.py"),
    ("copy", "tests/checks_copy.py"),
    ("mutation_gate", "tests/checks_mutation_gate.py"),
    ("dupes", "tests/checks_dupes.py"),
    ("rowdiff", "tests/checks_rowdiff.py"),
    ("qa", "tests/checks_qa.py"),
    ("qa_readonly", "tests/checks_qa_readonly.py"),
    ("reconcile", "tests/checks_reconcile.py"),
    ("index", "tests/checks_index.py"),
    ("ergonomics", "tests/checks_ergonomics.py"),
    ("doctor", "tests/checks_doctor.py"),
]

ROWS = []


def row(script, check, result, detail=""):
    ROWS.append((script, check, result, detail))
    print("%s -> %s -> %s" % (script, check, result))
    if detail:
        for line in detail.strip().splitlines():
            print("    " + line)


def run_cmd(argv, cwd):
    proc = subprocess.run(argv, cwd=str(cwd), capture_output=True, text=True)
    return proc.returncode, proc.stdout + proc.stderr


def check_fixtures_generation():
    code, out = run_cmd([sys.executable, str(ROOT / "tests" / "make_fixtures.py")], ROOT)
    if code == 0:
        row("make_fixtures", "generate_fixtures", "PASS")
        return True
    row("make_fixtures", "generate_fixtures", "FAIL", out[-2000:])
    return False


def check_zz_test_sweep():
    if not FIXTURES.is_dir():
        row("state/fixtures", "zz_test_prefix_sweep", "FAIL", "missing fixtures directory")
        return False
    bad = [p.name for p in sorted(FIXTURES.rglob("*"))
           if p.is_file() and not p.name.startswith("ZZ-Test")]
    if bad:
        row("state/fixtures", "zz_test_prefix_sweep", "FAIL",
            "non ZZ-Test fixtures: " + ", ".join(bad))
        return False
    row("state/fixtures", "zz_test_prefix_sweep", "PASS")
    return True


def check_fixture_inventory():
    missing = [name for name in EXPECTED_FIXTURES if not (FIXTURES / name).is_file()]
    if missing:
        row("make_fixtures", "fixture_inventory", "FAIL",
            "missing: " + ", ".join(missing))
        return False
    row("make_fixtures", "fixture_inventory", "PASS")
    return True


def check_pytest_xl():
    code, out = run_cmd([sys.executable, "-m", "pytest", "tests/test_xl.py", "-q"], ROOT)
    if code == 0:
        row("xl pilot", "pytest tests/test_xl.py", "PASS")
    else:
        row("xl pilot", "pytest tests/test_xl.py", "FAIL", out[-2000:])
    return code == 0


def check_pytest_common():
    code, out = run_cmd([sys.executable, "-m", "pytest", "tests/test_common.py", "-q"], ROOT)
    if code == 0:
        row("common core", "pytest tests/test_common.py", "PASS")
    else:
        row("common core", "pytest tests/test_common.py", "FAIL", out[-2000:])
    return code == 0


def check_lane(lane, relpath):
    path = ROOT / relpath
    if not path.is_file():
        row(lane + " lane", relpath, "SKIP", "lane not merged yet")
        return True
    code, out = run_cmd([sys.executable, str(path)], ROOT)
    if code == 0:
        row(lane + " lane", relpath, "PASS")
        if out.strip():
            print("    " + out.strip().replace("\n", "\n    "))
    else:
        row(lane + " lane", relpath, "FAIL", out[-3000:])
    return code == 0


def check_absorbed_sheets_day_one():
    path = ROOT / "absorbed-sheets.json"
    if not path.is_file():
        row("absorbed-sheets.json", "day_one_honest_empty", "SKIP", "index not merged yet")
        return True
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except ValueError as exc:
        row("absorbed-sheets.json", "day_one_honest_empty", "FAIL", "unparseable: %s" % exc)
        return False
    ok = (data.get("version") in (1, 2) and data.get("sheets") == [] and data.get("edges") == [])
    if ok:
        row("absorbed-sheets.json", "day_one_honest_empty", "PASS")
    else:
        row("absorbed-sheets.json", "day_one_honest_empty", "FAIL",
            "expected version 1 with empty sheets/edges until onboarding")
    return ok


def main(argv=None):
    fixtures_ok = check_fixtures_generation()
    if fixtures_ok:
        check_zz_test_sweep()
        check_fixture_inventory()
    else:
        row("state/fixtures", "zz_test_prefix_sweep", "SKIP", "fixtures generation failed")
        row("make_fixtures", "fixture_inventory", "SKIP", "fixtures generation failed")
    check_absorbed_sheets_day_one()
    check_pytest_xl()
    check_pytest_common()
    for lane, relpath in LANE_CHECKS:
        check_lane(lane, relpath)
    fails = [r for r in ROWS if r[2] == "FAIL"]
    passes = [r for r in ROWS if r[2] == "PASS"]
    skips = [r for r in ROWS if r[2] == "SKIP"]
    print("")
    print("matrix: %d pass, %d fail, %d skip" % (len(passes), len(fails), len(skips)))
    if fails:
        print("run_checks: FAIL")
        for script, check, _result, _detail in fails:
            print("  failed: %s -> %s" % (script, check))
        return 1
    print("run_checks: PASS")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
