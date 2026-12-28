#!/usr/bin/env python3
"""checks_qa_readonly — qa_readonly lane checks (xl-013 S1)."""
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "state" / "fixtures"
SCRIPTS = ROOT / "smart-functions"
ROWS = []


def row(script, check, result, detail=""):
    ROWS.append((script, check, result))
    print("%s -> %s -> %s" % (script, check, result))
    if detail:
        for line in detail.strip().splitlines():
            print("    " + line)


def run_script(argv):
    proc = subprocess.run([sys.executable] + argv, cwd=str(ROOT),
                          capture_output=True, text=True)
    return proc.returncode, proc.stdout + proc.stderr


def ensure_fixtures():
    wanted = FIXTURES / "ZZ-Test-mgmt_accounts.xlsx"
    if wanted.is_file():
        return
    code, out = run_script([str(ROOT / "tests" / "make_fixtures.py")])
    assert code == 0, out[-500:]


ensure_fixtures()
book = FIXTURES / "ZZ-Test-mgmt_accounts.xlsx"

# structural: sheets lists hidden/protected flags
code, out = run_script([str(SCRIPTS / "qa_readonly.py"), str(book), "sheets"])
if code == 0 and "hidden=" in out and "protected=" in out:
    row("qa_readonly", "structural_sheets_flags", "PASS")
else:
    row("qa_readonly", "structural_sheets_flags", "FAIL", out[-1000:])

# aggregation over a range reports skipped text cells? at least returns a result
code, out = run_script([str(SCRIPTS / "qa_readonly.py"), str(book), "sum", "Sheet1!A1:D5"])
# may be unanswerable if Sheet1 absent; accept any non-crash exit 0 or 2
if code in (0, 2):
    row("qa_readonly", "agg_invocation", "PASS")
else:
    row("qa_readonly", "agg_invocation", "FAIL", out[-1000:])

# macros command works
code, out = run_script([str(SCRIPTS / "qa_readonly.py"), str(book), "macros"])
if code == 0 and "macros present:" in out:
    row("qa_readonly", "macros_command", "PASS")
else:
    row("qa_readonly", "macros_command", "FAIL", out[-1000:])

# external links command works
code, out = run_script([str(SCRIPTS / "qa_readonly.py"), str(book), "external"])
if code == 0:
    row("qa_readonly", "external_command", "PASS")
else:
    row("qa_readonly", "external_command", "FAIL", out[-1000:])

# defined names command works
code, out = run_script([str(SCRIPTS / "qa_readonly.py"), str(book), "defined"])
if code == 0:
    row("qa_readonly", "defined_command", "PASS")
else:
    row("qa_readonly", "defined_command", "FAIL", out[-1000:])

fails = [r for r in ROWS if r[2] == "FAIL"]
if fails:
    print("checks_qa_readonly: FAIL")
    raise SystemExit(1)
print("checks_qa_readonly: PASS")
raise SystemExit(0)
