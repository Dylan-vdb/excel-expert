#!/usr/bin/env python3
"""checks_reconcile — reconcile_totals lane checks (xl-013 S2)."""
import subprocess
import sys
import tempfile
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


# ensure fixtures
code, out = run_script([str(ROOT / "tests" / "make_fixtures.py")])
if code != 0:
    row("reconcile", "fixtures", "FAIL", out[-500:])
    print("checks_reconcile: FAIL"); raise SystemExit(1)

book = FIXTURES / "ZZ-Test-mgmt_accounts.xlsx"
db = ROOT / "state" / "recon_check.sqlite"

# extract
code, out = run_script([str(SCRIPTS / "extract_to_db.py"), str(book), "--db", str(db)])
if code != 0:
    row("reconcile", "extract", "FAIL", out[-500:])
else:
    row("reconcile", "extract", "PASS")

# reconcile invocation (exit 0 expected)
code, out = run_script([str(SCRIPTS / "reconcile_totals.py"), str(db), str(book)])
if code == 0:
    row("reconcile", "invocation", "PASS")
else:
    row("reconcile", "invocation", "FAIL", out[-1000:])

# no-totals message path: check --help works
code, out = run_script([str(SCRIPTS / "reconcile_totals.py"), "--help"])
if code == 0 and "workbook" in out:
    row("reconcile", "help_text", "PASS")
else:
    row("reconcile", "help_text", "FAIL", out[-500:])

# label patterns constant present
try:
    sys.path.insert(0, str(SCRIPTS))
    import reconcile_totals as rt
    if all(p in rt.TOTAL_LABEL_PATTERNS for p in ("total", "subtotal", "balance")):
        row("reconcile", "label_patterns", "PASS")
    else:
        row("reconcile", "label_patterns", "FAIL")
except Exception as exc:
    row("reconcile", "label_patterns", "FAIL", str(exc))

fails = [r for r in ROWS if r[2] == "FAIL"]
if fails:
    print("checks_reconcile: FAIL"); raise SystemExit(1)
print("checks_reconcile: PASS"); raise SystemExit(0)
