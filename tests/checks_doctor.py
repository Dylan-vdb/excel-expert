#!/usr/bin/env python3
"""checks_doctor — doctor lane (xl-014)."""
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


# generate fixtures
code, out = run_script([str(ROOT / "tests" / "make_fixtures.py")])
if code != 0:
    row("doctor", "fixtures", "FAIL", out[-500:])
    print("checks_doctor: FAIL"); raise SystemExit(1)
row("doctor", "fixtures", "PASS")

TOP_KEYS = {"privacy", "environment", "workbooks"}
PRIVACY_KEYS = {"contains", "warning", "strips_sheet_names"}
ENV_KEYS = {"doctor_schema_version", "python_version", "openpyxl_version",
            "platform", "tool_commit", "generated_at_utc"}
ENTRY_KEYS = {"path", "status", "error", "metadata", "quarantine", "hints"}
META_KEYS = {"format", "macros", "date1904", "lock_state", "location_class",
             "formula_count", "non_empty_cells", "formula_density",
             "defined_names_count", "external_links", "unresolved_external_links",
             "sheets"}
SHEET_KEYS = {"name", "visibility", "used_range", "header_row", "column_names",
              "formula_count", "external_links"}
HINT_KEYS = {"code", "message", "evidence"}
EVIDENCE_KEYS = {"source_cell", "check_passed", "parse_ambiguous", "reason_code"}
QUARANTINE_DB_KEYS = {"db_path", "total_checked_cells", "counts",
                      "total_quarantined"}
QUARANTINE_ND_KEYS = {"not_extracted", "extract_command", "db_error", "db_path"}
COUNTS_KEYS = set(__import__("common", fromlist=["REASON_CODES"]).REASON_CODES) if False else {
    "unparseable_date", "error_literal", "ambiguous_date", "numeric_coercion",
    "unparseable_numeric"}

import re as _re

def walk_keys(obj, allowed, path=""):
    bad = []
    if isinstance(obj, dict):
        for k in obj:
            if k not in allowed:
                bad.append((path + "." + k, k))
        for k, v in obj.items():
            # determine allowed set for children
            if k == "environment":
                child_allowed = ENV_KEYS
            elif k == "privacy":
                child_allowed = PRIVACY_KEYS
            elif k in ("metadata",):
                child_allowed = META_KEYS
            elif k == "sheets":
                child_allowed = None  # list
            elif k in ("workbooks",):
                child_allowed = None
            elif k in ("hints",):
                child_allowed = None
            elif k == "evidence":
                child_allowed = EVIDENCE_KEYS
            elif k == "quarantine":
                child_allowed = None
            elif k == "counts":
                child_allowed = COUNTS_KEYS
            else:
                child_allowed = None
            if isinstance(v, dict):
                if child_allowed is not None:
                    bad += walk_keys(v, child_allowed, path + "." + k)
                elif k == "quarantine":
                    # decide db vs not-extracted
                    if "counts" in v:
                        bad += walk_keys(v, QUARANTINE_DB_KEYS, path + "." + k)
                    else:
                        bad += walk_keys(v, QUARANTINE_ND_KEYS, path + "." + k)
                elif k in ("metadata",):
                    bad += walk_keys(v, META_KEYS, path + "." + k)
                else:
                    # generic: check its keys against nothing (skip)
                    pass
            elif isinstance(v, list):
                for i, item in enumerate(v):
                    if isinstance(item, dict):
                        if k == "workbooks":
                            bad += walk_keys(item, ENTRY_KEYS, path + "." + k + "[%d]" % i)
                        elif k == "sheets":
                            bad += walk_keys(item, SHEET_KEYS, path + "." + k + "[%d]" % i)
                        elif k == "hints":
                            bad += walk_keys(item, HINT_KEYS, path + "." + k + "[%d]" % i)
            # numeric-string check
    # check numeric strings
    return bad


book = FIXTURES / "ZZ-Test-calibration.xlsx"
tmpdir = Path(tempfile.mkdtemp())
out = tmpdir / "out"
out.mkdir()

# 1. basic run
code, out_txt = run_script([str(SCRIPTS / "doctor.py"), str(book), "--out", str(out)])
if code != 0:
    row("doctor", "exits_zero", "FAIL", out_txt[-1000:])
    print("checks_doctor: FAIL"); raise SystemExit(1)
json_files = list(out.glob("xl-doctor-*.json"))
md_files = list(out.glob("xl-doctor-*.md"))
if not json_files or not md_files:
    row("doctor", "writes_pair", "FAIL", "files: %s %s" % (json_files, md_files))
    print("checks_doctor: FAIL"); raise SystemExit(1)
row("doctor", "exits_zero_writes_pair", "PASS")
doc = json.loads(json_files[0].read_text(encoding="utf-8"))
if "python_version" in doc["environment"] and "openpyxl_version" in doc["environment"]:
    row("doctor", "env_versions", "PASS")
else:
    row("doctor", "env_versions", "FAIL", str(doc["environment"]))
    print("checks_doctor: FAIL"); raise SystemExit(1)

# POPIA gate
bad_keys = walk_keys(doc, TOP_KEYS)
# numeric-string check
def numeric_strings(obj, hits):
    if isinstance(obj, dict):
        for k, v in obj.items():
            numeric_strings(v, hits)
            if isinstance(v, str) and _re.fullmatch(r"-?\d+(\.\d+)?", v):
                hits.append((k, v))
    elif isinstance(obj, list):
        for v in obj:
            numeric_strings(v, hits)
    elif isinstance(obj, str) and _re.fullmatch(r"-?\d+(\.\d+)?", obj):
        hits.append(("", obj))
num_hits = []
numeric_strings(doc, num_hits)
# allow none
if bad_keys:
    row("doctor", "popia_whitelist", "FAIL", "bad keys: %r" % bad_keys[:10])
    print("checks_doctor: FAIL"); raise SystemExit(1)
if num_hits:
    row("doctor", "popia_no_numeric_strings", "FAIL", "numeric strings: %r" % num_hits[:10])
    print("checks_doctor: FAIL"); raise SystemExit(1)
# planted value nowhere
planted = "R4 250,75"
blob = json_files[0].read_text(encoding="utf-8") + md_files[0].read_text(encoding="utf-8")
if planted in blob:
    row("doctor", "popia_no_planted_value", "FAIL", "planted value leaked")
    print("checks_doctor: FAIL"); raise SystemExit(1)
row("doctor", "popia_gate", "PASS")

# md twin privacy warning
md_text = md_files[0].read_text(encoding="utf-8")
privacy_warning_text = "Sheet names may contain client or personal names. Review this bundle before sending it to Dylan."
if privacy_warning_text in md_text:
    row("doctor", "md_privacy_warning", "PASS")
else:
    row("doctor", "md_privacy_warning", "FAIL", "warning missing")
    print("checks_doctor: FAIL"); raise SystemExit(1)

# missing workbook
missing_path = str(tmpdir / "nope.xlsx")
code, out_txt = run_script([str(SCRIPTS / "doctor.py"), missing_path, "--out", str(tmpdir / "out2")])
if code != 0:
    row("doctor", "missing_workbook_exit", "FAIL", out_txt[-500:])
    print("checks_doctor: FAIL"); raise SystemExit(1)
out2 = tmpdir / "out2"
jf = list(out2.glob("xl-doctor-*.json"))
if not jf:
    row("doctor", "missing_workbook_pair", "FAIL", "no json")
    print("checks_doctor: FAIL"); raise SystemExit(1)
d2 = json.loads(jf[0].read_text(encoding="utf-8"))
errs = [w for w in d2["workbooks"] if w.get("status") == "error"]
if not errs:
    row("doctor", "missing_workbook_error_entry", "FAIL", str(d2["workbooks"]))
    print("checks_doctor: FAIL"); raise SystemExit(1)
row("doctor", "missing_workbook_error_entry", "PASS")

# hints: hidden sheet + external link
entry = doc["workbooks"][0]
codes = [h["code"] for h in entry.get("hints", [])]
if "hidden_or_protected_sheet" in codes and "external_links_present" in codes:
    row("doctor", "hints_hidden_external", "PASS")
else:
    row("doctor", "hints_hidden_external", "FAIL", "codes=%r" % codes)
    print("checks_doctor: FAIL"); raise SystemExit(1)

# With db
db_path = ROOT / "state" / "checks_doctor_cal.sqlite"
if db_path.exists():
    db_path.unlink()
code, out_txt = run_script([str(SCRIPTS / "extract_to_db.py"), str(book), "--db", str(db_path)])
if code != 0:
    row("doctor", "extract_db", "FAIL", out_txt[-1000:])
    print("checks_doctor: FAIL"); raise SystemExit(1)
row("doctor", "extract_db", "PASS")

out3 = tmpdir / "out3"
out3.mkdir()
code, out_txt = run_script([str(SCRIPTS / "doctor.py"), str(book), "--out", str(out3), "--db", str(db_path)])
if code != 0:
    row("doctor", "db_run_exit", "FAIL", out_txt[-1000:])
    print("checks_doctor: FAIL"); raise SystemExit(1)
jf3 = list(out3.glob("xl-doctor-*.json"))
d3 = json.loads(jf3[0].read_text(encoding="utf-8"))
q = d3["workbooks"][0]["quarantine"]
expected_counts = {"ambiguous_date": 2, "unparseable_date": 2,
                   "unparseable_numeric": 1, "numeric_coercion": 1,
                   "error_literal": 3}
if q.get("counts") == expected_counts:
    row("doctor", "quarantine_counts", "PASS")
else:
    row("doctor", "quarantine_counts", "FAIL", "got %r" % q.get("counts"))
    print("checks_doctor: FAIL"); raise SystemExit(1)
if isinstance(q.get("total_checked_cells"), int) and q.get("total_checked_cells") == 36:
    row("doctor", "total_checked_cells_value", "PASS")
else:
    row("doctor", "total_checked_cells_value", "FAIL", str(q.get("total_checked_cells")))
    print("checks_doctor: FAIL"); raise SystemExit(1)

# Without db (no adjacent db): use a copy in a fresh dir with no db
import shutil
nodir = tmpdir / "nowhere"
nodir.mkdir()
nobook = nodir / "ZZ-Test-calibration.xlsx"
shutil.copy2(book, nobook)
out4 = tmpdir / "out4"
out4.mkdir()
code, out_txt = run_script([str(SCRIPTS / "doctor.py"), str(nobook), "--out", str(out4)])
if code != 0:
    row("doctor", "no_db_exit", "FAIL", out_txt[-500:])
    print("checks_doctor: FAIL"); raise SystemExit(1)
jf4 = list(out4.glob("xl-doctor-*.json"))
d4 = json.loads(jf4[0].read_text(encoding="utf-8"))
q4 = d4["workbooks"][0]["quarantine"]
if q4.get("not_extracted") is True and "extract_command" in q4:
    row("doctor", "not_extracted_note", "PASS")
else:
    row("doctor", "not_extracted_note", "FAIL", str(q4))
    print("checks_doctor: FAIL"); raise SystemExit(1)

# Unreadable/mismatched-format workbook: exit 0, error entry
bad = tmpdir / "bad.xlsx"
bad.write_text("not a workbook", encoding="utf-8")
out5 = tmpdir / "out5"
out5.mkdir()
code, out_txt = run_script([str(SCRIPTS / "doctor.py"), str(bad), "--out", str(out5)])
if code != 0:
    row("doctor", "bad_format_exit_zero", "FAIL", out_txt[-500:])
    print("checks_doctor: FAIL"); raise SystemExit(1)
jf5 = list(out5.glob("xl-doctor-*.json"))
d5 = json.loads(jf5[0].read_text(encoding="utf-8"))
if any(w.get("status") == "error" for w in d5["workbooks"]):
    row("doctor", "bad_format_error_entry", "PASS")
else:
    row("doctor", "bad_format_error_entry", "FAIL", str(d5["workbooks"]))
    print("checks_doctor: FAIL"); raise SystemExit(1)


# macro + date1904 hints
for fixture_name, expected_code in [("ZZ-Test-price_list.xlsm", "macro_enabled_workbook"),
                                    ("ZZ-Test-mgmt_accounts_1904.xlsx", "date1904_epoch")]:
    od = tmpdir / ("out_hint_" + expected_code)
    od.mkdir(exist_ok=True)
    code, out_txt = run_script([str(SCRIPTS / "doctor.py"), str(FIXTURES / fixture_name), "--out", str(od)])
    if code != 0:
        row("doctor", "hint_" + expected_code, "FAIL", out_txt[-500:])
        print("checks_doctor: FAIL"); raise SystemExit(1)
    jf = list(od.glob("xl-doctor-*.json"))
    d = json.loads(jf[0].read_text(encoding="utf-8"))
    codes = [h["code"] for h in d["workbooks"][0].get("hints", [])]
    if expected_code not in codes:
        row("doctor", "hint_" + expected_code, "FAIL", "codes=%r" % codes)
        print("checks_doctor: FAIL"); raise SystemExit(1)
    row("doctor", "hint_" + expected_code, "PASS")

# cleanup db
try:
    db_path.unlink()
except Exception:
    pass

print("checks_doctor: PASS"); raise SystemExit(0)
