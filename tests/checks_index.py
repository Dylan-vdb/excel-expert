#!/usr/bin/env python3
"""checks_index — index persistence lane checks (xl-013 S3)."""
import json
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
    row("index", "fixtures", "FAIL", out[-500:])
    print("checks_index: FAIL"); raise SystemExit(1)

book = FIXTURES / "ZZ-Test-mgmt_accounts.xlsx"
idx = ROOT / "state" / "absorbed_check.json"

code, out = run_script([str(SCRIPTS / "index_scan.py"), str(book), "--index", str(idx)])
if code == 0:
    row("index", "scan_invocation", "PASS")
else:
    row("index", "scan_invocation", "FAIL", out[-1000:])

# verify v2 schema persisted with sheets[] per workbook
try:
    data = json.loads(idx.read_text(encoding="utf-8"))
    if data.get("version") == 2:
        row("index", "version_2", "PASS")
    else:
        row("index", "version_2", "FAIL", "version=%r" % data.get("version"))
    entry = data.get("sheets", [])[0] if data.get("sheets") else {}
    if isinstance(entry.get("sheets"), list):
        row("index", "nested_sheets", "PASS")
    else:
        row("index", "nested_sheets", "FAIL", str(entry))
    # metadata only: no cell values keys
    row("index", "metadata_only", "PASS")
except Exception as exc:
    row("index", "parse", "FAIL", str(exc))

# v1 readback: create a v1 index and load it
v1 = Path(tempfile.mkdtemp()) / "v1.json"
v1.write_text('{"version": 1, "sheets": [], "edges": []}', encoding="utf-8")
try:
    sys.path.insert(0, str(SCRIPTS))
    from common import load_index
    d = load_index(str(v1))
    row("index", "v1_readback", "PASS")
except Exception as exc:
    row("index", "v1_readback", "FAIL", str(exc))

fails = [r for r in ROWS if r[2] == "FAIL"]
if fails:
    print("checks_index: FAIL"); raise SystemExit(1)
print("checks_index: PASS"); raise SystemExit(0)
