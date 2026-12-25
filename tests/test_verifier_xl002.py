#!/usr/bin/env python3
"""test_verifier_xl002 — acceptance tests for story xl-002 (excel smart-tool v1).

Maps the story's acceptance criteria 1:1 where the merged lanes' coverage is
thin or missing (AGENTS.md:97-99 real-world header shapes are not embodied by
the shipped fixtures; S9 §1 OS-file-lock heuristic has no row anywhere).

Scratch workbooks are synthetic ZZ-Test only, built in a temp dir outside the
repo; the extract db is a scratch path under state/ (cleaned up). The tracked
absorbed-sheets.json is asserted day-one empty throughout. No client data.
"""
import json
import os
import shutil
import sqlite3
import subprocess
import sys
import tempfile
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SF = ROOT / "smart-functions"
FIXTURES = ROOT / "state" / "fixtures"
PY = sys.executable

HOLDER = r"""
import ctypes, sys, time
path = sys.argv[1]
GENERIC_WRITE = 0x40000000
FILE_SHARE_READ = 0x00000001
h = ctypes.windll.kernel32.CreateFileW(path, GENERIC_WRITE, FILE_SHARE_READ,
                                      None, 3, 0, None)
print("holder", h)
sys.stdout.flush()
time.sleep(float(sys.argv[2]))
"""


def run_script(script, argv, cwd=ROOT):
    proc = subprocess.run([PY, str(SF / script)] + [str(a) for a in argv],
                          capture_output=True, text=True, cwd=str(cwd))
    return proc.returncode, proc.stdout + proc.stderr


def sha256_of(path):
    import hashlib
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def tracked_index():
    return json.loads((ROOT / "absorbed-sheets.json").read_text(encoding="utf-8"))


@pytest.fixture
def scratch():
    d = Path(tempfile.mkdtemp(prefix="ZZ-Test-verifier-"))
    yield d
    shutil.rmtree(d, ignore_errors=True)


@pytest.fixture
def state_db():
    db = ROOT / "state" / "ZZ-Test-verifier-scratch.sqlite"
    if db.exists():
        db.unlink()
    yield db
    if db.exists():
        db.unlink()


# --------------------------------------------------------------------------
# AC5 — S9 §1 lock_state heuristic: OS file lock -> locked (no row anywhere)
# --------------------------------------------------------------------------

@pytest.mark.skipif(os.name != "nt", reason="OS file lock probe is Windows-only")
def test_ac_s9_s1_os_file_lock_reports_locked(scratch):
    src = FIXTURES / "ZZ-Test-mgmt_accounts.xlsx"
    locked = scratch / "locked.xlsx"
    shutil.copy(src, locked)
    before = sha256_of(locked)
    holder = subprocess.Popen([PY, "-c", HOLDER, str(locked), "60"],
                              stdout=subprocess.PIPE, text=True)
    try:
        line = holder.stdout.readline()
        assert "holder" in line, "lock holder did not start: %r" % line
        idx = scratch / "idx.json"
        idx.write_text(json.dumps({"version": 1, "sheets": [], "edges": []}),
                       encoding="utf-8")
        code, out = run_script("index_scan.py", [locked, "--index", idx])
        assert code == 0, "index_scan exit %d: %s" % (code, out[-400:])
        assert "lock_state locked" in out.replace("\r", ""), \
            "OS file lock not reported locked: %r" % out[-300:]
        data = json.loads(idx.read_text(encoding="utf-8"))
        states = [s.get("lock_state") for s in data["sheets"]]
        assert "locked" in states, "index entry lock_state wrong: %r" % states
        assert sha256_of(locked) == before, "locked workbook was modified"
    finally:
        holder.kill()
        holder.wait()
    assert tracked_index() == {"version": 1, "sheets": [], "edges": []}, \
        "tracked absorbed-sheets.json moved off day-one empty"


# --------------------------------------------------------------------------
# AC5/AC6 — AGENTS.md:97-99 real-world header shapes (fixtures do not embody
# merged header rows / Paste TB raw tabs; helper columns untested standalone)
# --------------------------------------------------------------------------

def _xlsxwriter():
    import xlsxwriter
    return xlsxwriter


def test_ac_agents_merged_header_rows_survive(scratch, state_db):
    """Merged header block above the field row: header detection must survive."""
    xw = _xlsxwriter()
    p = scratch / "merged.xlsx"
    wb = xw.Workbook(str(p))
    ws = wb.add_worksheet("Data")
    ws.merge_range(0, 0, 0, 3, "Merged Header Block")
    ws.write(1, 0, "Name"); ws.write(1, 1, "Qty")
    ws.write(1, 2, "Price"); ws.write(1, 3, "Total")
    for r in range(2, 7):
        ws.write(r, 0, "item%d" % r)
        ws.write(r, 1, r)
        ws.write(r, 2, 1.5)
        ws.write(r, 3, "=B%d*C%d" % (r + 1, r + 1))
    wb.close()
    code, out = run_script("extract_to_db.py", [p, "--db", state_db])
    assert code == 0, "extract exit %d: %s" % (code, out[-400:])
    conn = sqlite3.connect(str(state_db))
    try:
        cur = conn.execute("PRAGMA table_info(data)")
        cols = [row[1] for row in cur.fetchall()]
        assert cols[:4] == ["name", "qty", "price", "total"], \
            "merged-header sheet headers wrong: %r" % cols[:6]
        rows = conn.execute("SELECT name, qty FROM data ORDER BY qty").fetchall()
        assert len(rows) == 5, "merged-header data rows lost: %r" % rows
        assert rows[0] == ("item2", 2), "merged-header first row wrong: %r" % rows[0]
    finally:
        conn.close()


def test_ac_agents_paste_tb_raw_tab_survive(scratch, state_db):
    """'Paste TB' raw tab: junk rows above the real header must not swallow it."""
    xw = _xlsxwriter()
    p = scratch / "rawtab.xlsx"
    wb = xw.Workbook(str(p))
    ws = wb.add_worksheet("Paste TB")
    ws.write(0, 0, "Paste TB bank raw")
    ws.write(1, 0, "downloaded 2026-12-01 bank dump")
    ws.write(2, 0, "Account"); ws.write(2, 1, "Amount")
    for r in range(3, 8):
        ws.write(r, 0, "ZZ-%d" % r)
        ws.write(r, 1, 10 + r)
    wb.close()
    code, out = run_script("extract_to_db.py", [p, "--db", state_db])
    assert code == 0, "extract exit %d: %s" % (code, out[-400:])
    conn = sqlite3.connect(str(state_db))
    try:
        cur = conn.execute("PRAGMA table_info(paste_tb)")
        cols = [row[1] for row in cur.fetchall()]
        assert cols[:2] == ["account", "amount"], \
            "Paste TB raw tab headers wrong: %r" % cols[:4]
        rows = conn.execute("SELECT account FROM paste_tb ORDER BY rowid").fetchall()
        assert len(rows) == 5, "Paste TB data rows lost: %r" % rows
        assert rows[0] == ("ZZ-3",), "Paste TB first row wrong: %r" % rows[0]
    finally:
        conn.close()


def test_ac_agents_do_not_delete_helper_column_survive(scratch, state_db):
    """Helper column beside the data: main columns and rows must extract clean."""
    xw = _xlsxwriter()
    p = scratch / "helper.xlsx"
    wb = xw.Workbook(str(p))
    ws = wb.add_worksheet("Data")
    ws.write(0, 0, "Name"); ws.write(0, 1, "Qty")
    ws.write(0, 2, "Price"); ws.write(0, 3, "Total")
    for r in range(1, 6):
        ws.write(r, 0, "item%d" % r)
        ws.write(r, 1, r)
        ws.write(r, 2, 1.5)
        ws.write(r, 3, "=B%d*C%d" % (r + 1, r + 1))
        ws.write(r, 10, "x")
    ws.write(2, 9, "do not delete helper")
    wb.close()
    code, out = run_script("extract_to_db.py", [p, "--db", state_db])
    assert code == 0, "extract exit %d: %s" % (code, out[-400:])
    conn = sqlite3.connect(str(state_db))
    try:
        cur = conn.execute("PRAGMA table_info(data)")
        cols = [row[1] for row in cur.fetchall()]
        assert cols[:4] == ["name", "qty", "price", "total"], \
            "helper-column sheet main headers wrong: %r" % cols[:6]
        rows = conn.execute("SELECT name, qty FROM data ORDER BY qty").fetchall()
        assert len(rows) == 5, "helper-column data rows lost: %r" % rows
        assert rows[-1] == ("item5", 5), "helper-column last row wrong: %r" % rows[-1]
    finally:
        conn.close()


# --------------------------------------------------------------------------
# AC5 — trio header detection survives the same shapes (index_scan side)
# --------------------------------------------------------------------------

def test_ac_index_scan_header_detection_survives_shapes(scratch):
    xw = _xlsxwriter()
    p = scratch / "shapes.xlsx"
    wb = xw.Workbook(str(p))
    ws = wb.add_worksheet("Paste TB")
    ws.write(0, 0, "Paste TB bank raw")
    ws.write(2, 0, "Account"); ws.write(2, 1, "Amount")
    for r in range(3, 8):
        ws.write(r, 0, "ZZ-%d" % r)
        ws.write(r, 1, 10 + r)
    ws2 = wb.add_worksheet("Data")
    ws2.merge_range(0, 0, 0, 3, "Merged Header Block")
    ws2.write(1, 0, "Name"); ws2.write(1, 1, "Qty")
    ws2.write(1, 2, "Price"); ws2.write(1, 3, "Total")
    for r in range(2, 7):
        ws2.write(r, 0, "item%d" % r)
        ws2.write(r, 3, "=B%d*C%d" % (r + 1, r + 1))
    wb.close()
    idx = scratch / "idx.json"
    idx.write_text(json.dumps({"version": 1, "sheets": [], "edges": []}),
                   encoding="utf-8")
    code, out = run_script("index_scan.py", [p, "--index", idx])
    assert code == 0, "index_scan exit %d: %s" % (code, out[-400:])
    plain = out.replace("\r", "")
    assert "header_row 3" in plain, "Paste TB header row not detected: %r" % out[-300:]
    assert "header_row 2" in plain, "merged-header field row not detected: %r" % out[-300:]
