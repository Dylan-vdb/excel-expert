#!/usr/bin/env python3
"""checks_dupes — dupes_deep lane checks for the excel smart-tool directory.

Slice s3-dupes rows: planted re-capture pair flagging demo on the paired
register (version B plants same substantive fields under a different key),
same-key duplicate rows, no-key full-row duplicates, --window behavior in
both modes (row-window v1; date-window when a declared column holds dates).
Ground truth asserted exactly from the fixtures; scratch workbooks are
ZZ-Test prefixed and live outside the repo. Standalone: exit 0 green.
"""
import csv
import json
import subprocess
import sys
import tempfile
from pathlib import Path

import xlsxwriter

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "state" / "fixtures"
SCRIPTS = ROOT / "smart-functions"
REGISTER_B = FIXTURES / "ZZ-Test-register_vB.xlsx"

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


def dupes_json(argv):
    code, out = run_script([str(SCRIPTS / "dupes_deep.py")] + argv + ["--json"])
    assert code == 0, "dupes_deep refused: %s" % out
    return json.loads(out)


def ensure_fixtures():
    wanted = [REGISTER_B]
    if all(p.is_file() for p in wanted):
        return
    code, out = run_script([str(ROOT / "tests" / "make_fixtures.py")])
    assert code == 0, "fixtures generation failed: %s" % out[-500:]


def scratch_workbook(name, rows, headers):
    tmp = tempfile.mkdtemp(prefix="ZZ-Test-dupes-")
    path = Path(tmp) / name
    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    for col, text in enumerate(headers):
        ws.write(0, col, text)
    for r, row in enumerate(rows, start=1):
        ws.write_row(r, 0, row)
    wb.close()
    return path


# --------------------------------------------------------------------------
# rows
# --------------------------------------------------------------------------

def check_recapture_pair():
    ensure_fixtures()
    result = dupes_json([str(REGISTER_B), "--key", "Ref",
                         "--fields", "Name,Amount,Status,Region"])
    twins = result["twins"]
    assert len(twins) == 1, "expected exactly the planted re-capture pair, got %r" % twins
    pair = twins[0]
    assert pair["row_a"] == "Register!A6", pair
    assert pair["row_b"] == "Register!A7", pair
    assert pair["key_a"] == "K-06" and pair["key_b"] == "K-07", pair
    assert pair["similarity"] == 1.0, pair
    assert pair["matched"] == 4 and pair["declared"] == 4, pair
    assert pair["matched_fields"] == {
        "Name": "ZZ-Test Foxtrot", "Amount": 900, "Status": "open", "Region": "South"}, pair
    assert result["same_key_duplicates"] == [], result
    assert result["full_row_duplicates"] == [], result
    row("dupes_deep", "recapture_pair_register_vB", "PASS")


def check_same_key_and_threshold():
    path = scratch_workbook(
        "ZZ-Test-dupes_samekey.xlsx",
        [("K-01", "dup a", 10.0, "open", "North"),
         ("K-01", "dup b", 20.0, "closed", "South"),
         ("K-02", "twin x", 30.0, "open", "East"),
         ("K-03", "twin x", 30.0, "closed", "East")],
        ["Ref", "Name", "Amount", "Status", "Region"])
    result = dupes_json([str(path), "--key", "Ref",
                         "--fields", "Name,Amount,Status,Region"])
    same = result["same_key_duplicates"]
    assert len(same) == 1 and same[0]["key"] == "K-01" and same[0]["count"] == 2, same
    assert same[0]["rows"] == ["Data!A2", "Data!A3"], same
    # 3/4 fields matched (Status differs) is below the default 0.9 threshold
    assert result["twins"] == [], result
    low = dupes_json([str(path), "--key", "Ref",
                      "--fields", "Name,Amount,Status,Region", "--threshold", "0.7"])
    assert len(low["twins"]) == 1, low
    near = low["twins"][0]
    assert near["similarity"] == 0.75 and near["matched"] == 3 and near["declared"] == 4, near
    row("dupes_deep", "same_key_and_threshold", "PASS")


def check_no_key_full_row():
    tmp = Path(tempfile.mkdtemp(prefix="ZZ-Test-dupes-"))
    path = tmp / "ZZ-Test-dupes_fullrow.csv"
    with path.open("w", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Ref", "Name", "Amount"])
        writer.writerow(["K-01", "dup", 10])
        writer.writerow(["K-01", "dup", 10])
        writer.writerow(["K-02", "other", 5])
    result = dupes_json([str(path)])
    full = result["full_row_duplicates"]
    assert len(full) == 1 and full[0]["count"] == 2, full
    assert full[0]["rows"] == ["%s!A2" % path.name, "%s!A3" % path.name], full
    assert result["twins"] == [] and result["same_key_duplicates"] == [], result
    row("dupes_deep", "no_key_full_row_csv", "PASS")


def check_window_row_mode():
    path = scratch_workbook(
        "ZZ-Test-dupes_windowrow.xlsx",
        [("K-02", "twin x", 30.0, "open", "East"),
         ("K-03", "twin x", 30.0, "open", "East"),
         ("K-01", "dup a", 10.0, "open", "North"),
         ("K-01", "dup b", 20.0, "closed", "South")],
        ["Ref", "Name", "Amount", "Status", "Region"])
    full = dupes_json([str(path), "--key", "Ref",
                       "--fields", "Name,Amount,Status,Region"])
    assert len(full["twins"]) == 1, full
    windowed = dupes_json([str(path), "--key", "Ref",
                           "--fields", "Name,Amount,Status,Region", "--window", "2"])
    assert windowed["twins"] == [], windowed  # pair outside the tail window
    info = windowed["window"]
    assert info["mode"] == "row" and info["n"] == 2 and info["participating_rows"] == 2, info
    # same-key scan stays full-sheet under --window: the dup rows are outside the tail
    same = windowed["same_key_duplicates"]
    assert len(same) == 1 and same[0]["rows"] == ["Data!A4", "Data!A5"], same
    row("dupes_deep", "window_row_mode", "PASS")


def check_window_date_mode():
    path = scratch_workbook(
        "ZZ-Test-dupes_windowdate.xlsx",
        [("K-01", "old twin", 30.0, "open", "East", "2026-01-05"),
         ("K-02", "old twin", 30.0, "open", "East", "2026-01-05"),
         ("K-03", "new twin", 30.0, "open", "East", "2026-03-10"),
         ("K-04", "new twin", 30.0, "open", "East", "2026-03-10")],
        ["Ref", "Name", "Amount", "Status", "Region", "When"])
    fields = "Name,Amount,Status,Region,When"
    full = dupes_json([str(path), "--key", "Ref", "--fields", fields])
    assert len(full["twins"]) == 2, full  # old pair + new tie pair, full sheet
    windowed = dupes_json([str(path), "--key", "Ref", "--fields", fields,
                           "--window", "1"])
    info = windowed["window"]
    assert info["mode"] == "date" and info["column"] == "When", info
    assert info["n"] == 1 and info["participating_rows"] == 2, info
    # N counts distinct dates: top distinct date 2026-03-10 with its tie rows
    # included -> the January pair is out of window and not searched
    flagged = sorted((p["row_a"], p["row_b"]) for p in windowed["twins"])
    assert flagged == [("Data!A4", "Data!A5")], windowed
    row("dupes_deep", "window_date_mode", "PASS")


def check_fail_closed():
    code, out = run_script([str(SCRIPTS / "dupes_deep.py"), str(REGISTER_B),
                            "--sheet", "NoSuchTab", "--json"])
    assert code == 2 and "refused" in out, (code, out)
    code, out = run_script([str(SCRIPTS / "dupes_deep.py"), str(REGISTER_B),
                             "--key", "NoSuchCol", "--json"])
    assert code == 2 and "refused" in out, (code, out)
    code, out = run_script([str(SCRIPTS / "dupes_deep.py"),
                            str(ROOT / "state" / "no_such_source.xlsx"), "--json"])
    assert code == 2, (code, out)
    row("dupes_deep", "fail_closed_exit2", "PASS")


def main():
    check_recapture_pair()
    check_same_key_and_threshold()
    check_no_key_full_row()
    check_window_row_mode()
    check_window_date_mode()
    check_fail_closed()
    fails = [r for r in ROWS if r[2] != "PASS"]
    print("checks_dupes: %d pass, %d fail" % (len(ROWS) - len(fails), len(fails)))
    return 1 if fails else 0


if __name__ == "__main__":
    raise SystemExit(main())
