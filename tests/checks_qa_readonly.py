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

# aggregation: build a workbook with a text cell in the summed range
import openpyxl
agg_dir = ROOT / "state" / "agg_check"
agg_dir.mkdir(parents=True, exist_ok=True)
agg_book = agg_dir / "ZZ-Test-agg.xlsx"
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Sheet1"
ws.append(["A", "B", "C", "D"])
ws.append([1, 2, 3, 4])
ws.append([5, "text", 7, 8])
ws.append([9, 10, 11, 12])
wb.save(agg_book)

code, out = run_script([str(SCRIPTS / "qa_readonly.py"), str(agg_book), "sum Sheet1!A2:D4"])
if code != 0:
    row("qa_readonly", "agg_sum_exit", "FAIL", out[-1000:])
else:
    row("qa_readonly", "agg_sum_exit", "PASS")
# receipt must be present
if "Sheet1!A2:D4" in out:
    row("qa_readonly", "agg_receipt", "PASS")
else:
    row("qa_readonly", "agg_receipt", "FAIL", out[-1000:])
# numeric total: 1+2+3+4+5+7+8+9+10+11+12 = 72 (text skipped)
if "72" in out:
    row("qa_readonly", "agg_total", "PASS")
else:
    row("qa_readonly", "agg_total", "FAIL", out[-1000:])
# skipped text cell reported
if "skipped text cell" in out.lower() or "skipped" in out.lower():
    row("qa_readonly", "agg_skipped_text", "PASS")
else:
    row("qa_readonly", "agg_skipped_text", "FAIL", out[-1000:])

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
