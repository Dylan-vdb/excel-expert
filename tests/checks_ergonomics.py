#!/usr/bin/env python3
"""checks_ergonomics — CLI ergonomics lane checks (xl-013 S4)."""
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


code, out = run_script([str(ROOT / "tests" / "make_fixtures.py")])
if code != 0:
    row("ergonomics", "fixtures", "FAIL", out[-500:])
    print("checks_ergonomics: FAIL"); raise SystemExit(1)

# help text for extract_to_db
code, out = run_script([str(SCRIPTS / "extract_to_db.py"), "--help"])
if code == 0 and "workbook paths to extract" in out:
    row("ergonomics", "extract_help", "PASS")
else:
    row("ergonomics", "extract_help", "FAIL", out[-500:])

# help text for reconcile_totals
code, out = run_script([str(SCRIPTS / "reconcile_totals.py"), "--help"])
if code == 0 and "workbook to reconcile" in out:
    row("ergonomics", "reconcile_help", "PASS")
else:
    row("ergonomics", "reconcile_help", "FAIL", out[-500:])

# validate_core --key and wide-sheet default
book = FIXTURES / "ZZ-Test-mgmt_accounts.xlsx"
db = ROOT / "state" / "ergo_check.sqlite"
code, out = run_script([str(SCRIPTS / "extract_to_db.py"), str(book), "--db", str(db)])
code, out = run_script([str(SCRIPTS / "validate_core.py"), str(db), "--json"])
if code == 0:
    row("ergonomics", "validate_core", "PASS")
else:
    row("ergonomics", "validate_core", "FAIL", out[-500:])

# view-spec doc exists
if (ROOT / "docs" / "view-spec.md").is_file():
    row("ergonomics", "view_spec_doc", "PASS")
else:
    row("ergonomics", "view_spec_doc", "FAIL")

# redact_export drop-only: import check
try:
    sys.path.insert(0, str(SCRIPTS))
    import redact_export as re_mod
    # salt_from_env raises if unset; ensure drop-only path doesn't require it at import
    row("ergonomics", "redact_import", "PASS")
except Exception as exc:
    row("ergonomics", "redact_import", "FAIL", str(exc))

# diff_headers_schema name-first: import
try:
    sys.path.insert(0, str(SCRIPTS))
    import diff_headers_schema as dh
    lines, summary, diffs = dh.diff_headers(["A", "B", "C"], ["A", "X", "B", "C"])
    if len([a for a in lines if a.startswith("added:")]) == 1:
        row("ergonomics", "diff_name_first", "PASS")
    else:
        row("ergonomics", "diff_name_first", "FAIL", str(lines))
except Exception as exc:
    row("ergonomics", "diff_name_first", "FAIL", str(exc))

# _sheet_names visibility columns: extract and inspect
code, out = run_script([str(SCRIPTS / "extract_to_db.py"), str(book), "--db", str(db)])
import sqlite3
conn = sqlite3.connect(str(db))
cols = [r[1] for r in conn.execute("PRAGMA table_info(_sheet_names)").fetchall()]
conn.close()
if "visibility" in cols and "protected" in cols:
    row("ergonomics", "sheet_visibility_cols", "PASS")
else:
    row("ergonomics", "sheet_visibility_cols", "FAIL", str(cols))

# skip-hidden flag present
code, out = run_script([str(SCRIPTS / "extract_to_db.py"), "--help"])
if "--skip-hidden" in out:
    row("ergonomics", "skip_hidden_flag", "PASS")
else:
    row("ergonomics", "skip_hidden_flag", "FAIL", out[-300:])

fails = [r for r in ROWS if r[2] == "FAIL"]
if fails:
    print("checks_ergonomics: FAIL"); raise SystemExit(1)
print("checks_ergonomics: PASS"); raise SystemExit(0)
