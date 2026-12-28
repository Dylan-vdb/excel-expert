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
if idx.exists():
    idx.unlink()

code, out = run_script([str(SCRIPTS / "index_scan.py"), str(book), "--index", str(idx)])
if code == 0:
    row("index", "scan_invocation", "PASS")
else:
    row("index", "scan_invocation", "FAIL", out[-1000:])

ALLOWED_ENTRY_KEYS = {"id", "path", "role", "feeds", "fed_by", "owner", "touch_cadence",
                      "format", "macros", "client_data", "sha256", "last_seen",
                      "location_class", "lock_state", "formula_density", "staleness_status",
                      "signoff_state", "engagement_ref", "seasonality_tag",
                      "pii_classification", "last_verified_at", "sheets"}
ALLOWED_SHEET_KEYS = {"name", "visibility", "used_range", "header_row", "column_names",
                      "formula_count", "external_links", "scan_date", "sheet", "used"}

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
    bad_entry = [k for k in entry.keys() if k not in ALLOWED_ENTRY_KEYS]
    bad_sheets = []
    for sh in entry.get("sheets", []):
        bad_sheets += [k for k in sh.keys() if k not in ALLOWED_SHEET_KEYS]
    if not bad_entry and not bad_sheets:
        row("index", "metadata_only_whitelist", "PASS")
    else:
        row("index", "metadata_only_whitelist", "FAIL",
            "bad entry keys=%r bad sheet keys=%r" % (bad_entry, bad_sheets))
except Exception as exc:
    row("index", "parse", "FAIL", str(exc))

# hidden sheet assertion
import openpyxl
hidden_dir = ROOT / "state" / "hidden_check"
hidden_dir.mkdir(parents=True, exist_ok=True)
hidden_book = hidden_dir / "ZZ-Test-hidden.xlsx"
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Visible"
ws.append(["A", "B"])
ws2 = wb.create_sheet("HiddenSheet")
ws2.sheet_state = "hidden"
ws2.append(["X", "Y"])
wb.save(hidden_book)
hidden_idx = hidden_dir / "hidden_index.json"
if hidden_idx.exists():
    hidden_idx.unlink()
code, out = run_script([str(SCRIPTS / "index_scan.py"), str(hidden_book), "--index", str(hidden_idx)])
try:
    data = json.loads(hidden_idx.read_text(encoding="utf-8"))
    entry = data["sheets"][0]
    sheets = entry.get("sheets", [])
    hidden_vis = [sh for sh in sheets if sh.get("name") == "HiddenSheet"]
    if hidden_vis and hidden_vis[0].get("visibility") == "hidden":
        row("index", "hidden_sheet_visibility", "PASS")
    else:
        row("index", "hidden_sheet_visibility", "FAIL", str(sheets))
except Exception as exc:
    row("index", "hidden_sheet_visibility", "FAIL", str(exc))

# external links field is a list
try:
    data = json.loads(idx.read_text(encoding="utf-8"))
    entry = data["sheets"][0]
    sheets = entry.get("sheets", [])
    if all(isinstance(sh.get("external_links"), list) for sh in sheets):
        row("index", "external_links_list", "PASS")
    else:
        row("index", "external_links_list", "FAIL", str(sheets))
except Exception as exc:
    row("index", "external_links_list", "FAIL", str(exc))

# v1 readback
v1 = ROOT / "state" / "v1_check.json"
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
