#!/usr/bin/env python3
"""checks_readtrio — read-trio lane checks: S9 §1 index_scan / §2 drift_watch / §3 qa_readonly.

Rows (gate-invoked as tests/checks_readtrio.py once merged; standalone too):
  check_index_scan_contract1
  check_drift_watch_contract2   (+ --strict exit-2 fixture assertion)
  check_qa_readonly_contract3   (+ source sha unchanged after run)

Every --index target here is a scratch path: the tracked absorbed-sheets.json
stays day-one honest empty (AC2) until onboarding absorbs sheets.
"""
import datetime as dt
import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SF = ROOT / "smart-functions"
FIXTURES = ROOT / "state" / "fixtures"
PY = sys.executable

FAILURES = []


def row(name, ok, detail=""):
    print("%s -> %s" % (name, "PASS" if ok else "FAIL"))
    if detail:
        for line in detail.strip().splitlines():
            print("    " + line)
    if not ok:
        FAILURES.append(name)


def run_script(script, argv, cwd):
    proc = subprocess.run([PY, str(SF / script)] + [str(a) for a in argv],
                          capture_output=True, text=True, cwd=str(cwd))
    return proc.returncode, proc.stdout, proc.stderr


def sha256_of(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def ensure_fixtures():
    expected = ["ZZ-Test-mgmt_accounts.xlsx", "ZZ-Test-mgmt_accounts_1904.xlsx",
                "ZZ-Test-price_list.xlsm", "ZZ-Test-csv_export.csv"]
    if FIXTURES.is_dir() and all((FIXTURES / name).is_file() for name in expected):
        return
    proc = subprocess.run([PY, str(ROOT / "tests" / "make_fixtures.py")],
                          capture_output=True, text=True, cwd=str(ROOT))
    if proc.returncode != 0:
        raise RuntimeError("fixtures generation failed: %s" % proc.stdout + proc.stderr)


def fixture(name):
    return FIXTURES / name


def scratch_dir():
    return Path(tempfile.mkdtemp(prefix="readtrio-"))


def check_index_scan_contract1():
    ensure_fixtures()
    work = scratch_dir()
    index_path = work / "scratch-index.json"
    index_path.write_text(json.dumps({"version": 1, "sheets": [], "edges": []}))
    before = {p.name: sha256_of(p) for p in sorted(FIXTURES.iterdir()) if p.is_file()}
    code, out, err = run_script("index_scan.py",
                                [fixture("ZZ-Test-mgmt_accounts.xlsx"), "--index", index_path],
                                ROOT)
    ok = code == 0
    detail = []
    if "from common import" not in (SF / "index_scan.py").read_text():
        ok = False
        detail.append("index_scan bypasses the common safety core")
    if not ok:
        detail.append("exit %d" % code)
    for needle in ["Income Statement", "TB", "Mapping"]:
        if needle not in out:
            ok = False
            detail.append("missing sheet %s in report" % needle)
    if "formula_density" not in out and "density" not in out:
        ok = False
        detail.append("formula density missing")
    if "14 / non-empty 93 density" not in out.replace("\r", ""):
        ok = False
        detail.append("formula count/density row wrong: %r" % out[out.find("formulas"):out.find("formulas") + 60] if "formulas" in out else "no formulas row")
    if "ZZTest_Accounts" not in out:
        ok = False
        detail.append("defined name missing")
    if "macros false" not in out:
        ok = False
        detail.append("macros false missing")
    if "date1904 false" not in out:
        ok = False
        detail.append("date1904 false missing")
    if "lock_state clean" not in out:
        ok = False
        detail.append("lock_state clean missing")
    if "unresolved external link" not in out or "ZZ-Test-missing-budget.xlsx" not in out:
        ok = False
        detail.append("unresolved external link not logged")
    if "external links 1 unresolved 2" not in out.replace("\r", ""):
        ok = False
        detail.append("external link counts wrong (never silently substitute 0)")
    data = json.loads(index_path.read_text())
    sheets = data["sheets"]
    if not sheets or sheets[0].get("id") != "zz_test_mgmt_accounts":
        ok = False
        detail.append("slug minted wrong: %r" % [s.get("id") for s in sheets])
    entry = sheets[0]
    if entry.get("sha256") != sha256_of(fixture("ZZ-Test-mgmt_accounts.xlsx")):
        ok = False
        detail.append("sha256 not stamped")
    if entry.get("last_seen") != dt.date.today().isoformat():
        ok = False
        detail.append("last_seen not stamped today")
    if entry.get("formula_density") <= 0:
        ok = False
        detail.append("formula_density not recorded")
    # match by path -> keeps id on rerun
    code2, out2, _ = run_script("index_scan.py",
                                [fixture("ZZ-Test-mgmt_accounts.xlsx"), "--index", index_path],
                                ROOT)
    data2 = json.loads(index_path.read_text())
    ids = [s.get("id") for s in data2["sheets"]]
    if code2 != 0 or ids.count("zz_test_mgmt_accounts") != 1 or "keeps id" not in out2:
        ok = False
        detail.append("match-by-path keeps id failed")
    # 1904 flag
    code3, out3, _ = run_script("index_scan.py",
                                [fixture("ZZ-Test-mgmt_accounts_1904.xlsx"), "--index", index_path],
                                ROOT)
    if code3 != 0 or "date1904 true" not in out3:
        ok = False
        detail.append("date1904 flag missing on 1904 workbook")
    # xlsm inventoried metadata-only: macros true, never extracted
    code4, out4, _ = run_script("index_scan.py",
                                [fixture("ZZ-Test-price_list.xlsm"), "--index", index_path],
                                ROOT)
    if code4 != 0 or "macros true" not in out4 or "format: xlsm" not in out4:
        ok = False
        detail.append("xlsm metadata-only inventory wrong")
    # csv inventoried
    code5, out5, _ = run_script("index_scan.py",
                                [fixture("ZZ-Test-csv_export.csv"), "--index", index_path],
                                ROOT)
    if code5 != 0 or "format: csv" not in out5:
        ok = False
        detail.append("csv inventory wrong")
    # cloud-synced path -> cloud_sync lock heuristic
    cloud = work / "onedrive-customer"
    cloud.mkdir()
    shutil.copy(fixture("ZZ-Test-mgmt_accounts.xlsx"), cloud / "sheet.xlsx")
    code6, out6, _ = run_script("index_scan.py", [cloud / "sheet.xlsx", "--index", index_path], ROOT)
    if code6 != 0 or "lock_state cloud_sync" not in out6:
        ok = False
        detail.append("cloud_sync lock heuristic wrong")
    # originals sacred: every fixture sha unchanged after all scans
    after = {p.name: sha256_of(p) for p in sorted(FIXTURES.iterdir()) if p.is_file()}
    if before != after:
        ok = False
        detail.append("fixture sha changed across index_scan runs")
    tracked = json.loads((ROOT / "absorbed-sheets.json").read_text())
    if tracked != {"version": 1, "sheets": [], "edges": []}:
        ok = False
        detail.append("tracked absorbed-sheets.json no longer day-one empty")
    row("check_index_scan_contract1", ok, "; ".join(detail) if detail else "")


def _entry(sheet_id, path, sha, feeds):
    return {"id": sheet_id, "path": str(path), "role": "test sheet", "feeds": feeds,
            "fed_by": [], "owner": "tester", "touch_cadence": "weekly",
            "format": "xlsx", "macros": False, "client_data": False,
            "sha256": sha, "last_seen": "2026-12-01", "location_class": "local",
            "lock_state": "clean", "formula_density": 0.0,
            "staleness_status": "fresh", "signoff_state": "draft",
            "engagement_ref": None, "seasonality_tag": None,
            "pii_classification": "none", "last_verified_at": None}


def check_drift_watch_contract2():
    ensure_fixtures()
    work = scratch_dir()
    shutil.copy(fixture("ZZ-Test-mgmt_accounts.xlsx"), work / "a.xlsx")
    shutil.copy(fixture("ZZ-Test-price_list.xlsm"), work / "b.xlsm")
    shutil.copy(fixture("ZZ-Test-csv_export.csv"), work / "c.csv")
    sha_a = sha256_of(work / "a.xlsx")
    sha_b = sha256_of(work / "b.xlsm")
    sha_c = sha256_of(work / "c.csv")
    index_path = work / "absorbed-sheets.json"
    data = {"version": 1, "sheets": [
        _entry("a", work / "a.xlsx", sha_a, ["b"]),
        _entry("b", work / "b.xlsm", sha_b, ["c"]),
        _entry("c", work / "c.csv", sha_c, []),
    ], "edges": []}
    index_path.write_text(json.dumps(data))
    before = {p.name: sha256_of(p) for p in [work / "a.xlsx", work / "b.xlsm", work / "c.csv"]}
    script = "drift_watch.py"
    code, out, err = run_script(script, [], work)
    ok = code == 0
    detail = []
    if "from common import" not in (SF / "drift_watch.py").read_text():
        ok = False
        detail.append("drift_watch bypasses the common safety core")
    detail = []
    if code != 0:
        detail.append("clean index exit %d stderr %s" % (code, err[-300:]))
    for needle in ["a", "b", "c"]:
        if needle not in out:
            ok = False
            detail.append("entry %s missing from report" % needle)
    if out.count("unchanged") < 3:
        ok = False
        detail.append("expected 3 unchanged rows")
    data2 = json.loads(index_path.read_text())
    states = {s["id"]: s["staleness_status"] for s in data2["sheets"]}
    if any(states.get(k) != "fresh" for k in ("a", "b", "c")):
        ok = False
        detail.append("unchanged entries not fresh: %r" % states)
    # tamper upstream a -> changed; b and c stale_upstream via feeds[]
    with open(work / "a.xlsx", "ab") as handle:
        handle.write(b"tamper")
    code2, out2, err2 = run_script(script, [], work)
    if code2 != 0:
        ok = False
        detail.append("drift run exit %d" % code2)
    if "changed" not in out2:
        ok = False
        detail.append("changed status missing")
    if "staleness: marked 2 reachable stale_upstream via feeds[]" not in out2.replace("\r", ""):
        ok = False
        detail.append("staleness propagation line missing")
    data3 = json.loads(index_path.read_text())
    states3 = {s["id"]: s["staleness_status"] for s in data3["sheets"]}
    if states3.get("a") != "drifted":
        ok = False
        detail.append("changed node not drifted: %r" % states3)
    if states3.get("b") != "stale_upstream" or states3.get("c") != "stale_upstream":
        ok = False
        detail.append("feeds[] propagation wrong: %r" % states3)
    # --strict exits 2 on any drift (fixture assertion)
    code3, out3, err3 = run_script(script, ["--strict"], work)
    if code3 != 2:
        ok = False
        detail.append("--strict exit %d expected 2 (stderr %s)" % (code3, err3[-200:]))
    # moved: rename b inside same directory -> moved with twin path
    os.rename(work / "b.xlsm", work / "b2.xlsm")
    code4, out4, _ = run_script(script, [str(work / "b.xlsm")], work)
    if code4 != 0 or "moved" not in out4:
        ok = False
        detail.append("moved detection wrong")
    if "b2.xlsm" not in out4:
        ok = False
        detail.append("moved twin path missing")
    os.rename(work / "b2.xlsm", work / "b.xlsm")
    # missing: delete c
    os.remove(work / "c.csv")
    code5, out5, _ = run_script(script, [], work)
    if code5 != 0 or "missing" not in out5:
        ok = False
        detail.append("missing detection wrong")
    data5 = json.loads(index_path.read_text())
    states5 = {s["id"]: s["staleness_status"] for s in data5["sheets"]}
    if states5.get("c") != "missing":
        ok = False
        detail.append("missing node staleness wrong: %r" % states5)
    # empty index -> empty report exit 0
    empty = scratch_dir()
    (empty / "absorbed-sheets.json").write_text(json.dumps({"version": 1, "sheets": [], "edges": []}))
    code6, out6, err6 = run_script(script, [], empty)
    if code6 != 0:
        ok = False
        detail.append("empty index exit %d stderr %s" % (code6, err6[-200:]))
    if "empty index" not in out6:
        ok = False
        detail.append("empty index report missing")
    sha_a_tampered = sha256_of(work / "a.xlsx")
    after = {"b.xlsm": sha256_of(work / "b.xlsm")}
    if before["b.xlsm"] != after["b.xlsm"] or sha256_of(work / "a.xlsx") != sha_a_tampered:
        ok = False
        detail.append("source sha changed across drift_watch runs")
    row("check_drift_watch_contract2", ok, "; ".join(detail) if detail else "")


def check_qa_readonly_contract3():
    ensure_fixtures()
    wb = fixture("ZZ-Test-mgmt_accounts.xlsx")
    before = sha256_of(wb)
    script = "qa_readonly.py"
    code, out, err = run_script(script, [wb, "sheets"], ROOT)
    ok = code == 0
    detail = []
    if "from common import" not in (SF / "qa_readonly.py").read_text():
        ok = False
        detail.append("qa_readonly bypasses the common safety core")
    detail = []
    if code != 0:
        detail.append("sheets exit %d stderr %s" % (code, err[-300:]))
    for needle in ["Income Statement", "TB", "Mapping"]:
        if needle not in out:
            ok = False
            detail.append("sheet %s missing" % needle)
    if "receipt Income Statement!A1:F11" not in out.replace("\r", ""):
        ok = False
        detail.append("sheet provenance receipt missing")
    # cell read with exact provenance
    code2, out2, _ = run_script(script, [wb, "Income Statement!C7"], ROOT)
    if code2 != 0 or not any(line.startswith("Income Statement!C7 =") for line in out2.splitlines()):
        ok = False
        detail.append("cell read provenance wrong: %r" % out2[:200])
    # range read provenance per cell
    code3, out3, _ = run_script(script, [wb, "TB!A1:D3"], ROOT)
    if code3 != 0 or "TB!A1 = Account" not in out3.replace("\r", ""):
        ok = False
        detail.append("range read provenance wrong")
    # formulas surfaced as formulas, never silent cached values
    code4, out4, _ = run_script(script, [wb, "Income Statement!E2"], ROOT)
    if code4 != 0 or "=SUM(B2:D2)" not in out4 or not any(line.startswith("Income Statement!E2") for line in out4.splitlines()):
        ok = False
        detail.append("formula not surfaced as formula: %r" % out4[:200])
    # simple aggregation over a region with region provenance
    code5, out5, _ = run_script(script, [wb, "sum Income Statement!B2:D4"], ROOT)
    if code5 != 0:
        ok = False
        detail.append("agg exit %d" % code5)
    if "sum Income Statement!B2:D4" not in out5.replace("\r", ""):
        ok = False
        detail.append("agg region provenance missing: %r" % out5[:200])
    if "64151.5" not in out5:
        ok = False
        detail.append("agg value missing")
    # structural: headers / formulas / defined names
    code6, out6, _ = run_script(script, [wb, "headers Mapping"], ROOT)
    if code6 != 0 or "Mapping!A1 = Code" not in out6.replace("\r", ""):
        ok = False
        detail.append("headers structural wrong")
    code7, out7, _ = run_script(script, [wb, "formulas TB"], ROOT)
    if code7 != 0 or "SUMIFS" not in out7:
        ok = False
        detail.append("formulas structural wrong")
    code8, out8, _ = run_script(script, [wb, "defined"], ROOT)
    if code8 != 0 or "ZZTest_Accounts" not in out8:
        ok = False
        detail.append("defined names wrong")
    # unanswerable structurally -> says so and points at extract_to_db
    code9, out9, _ = run_script(script, [wb, "what is the VAT total?"], ROOT)
    if code9 != 0:
        ok = False
        detail.append("unanswerable exit %d" % code9)
    if "unanswerable" not in out9 or "extract_to_db" not in out9:
        ok = False
        detail.append("unanswerable pointer missing: %r" % out9[:200])
    # xlsm opens read-only, macros never executed
    code10, out10, err10 = run_script(script, [fixture("ZZ-Test-price_list.xlsm"), "sheets"], ROOT)
    if code10 != 0:
        ok = False
        detail.append("xlsm read-only open exit %d stderr %s" % (code10, err10[-200:]))
    if "PriceList" not in out10:
        ok = False
        detail.append("xlsm sheets missing")
    # no write capability: source sha unchanged after every run above
    if sha256_of(wb) != before:
        ok = False
        detail.append("workbook sha changed across qa_readonly runs")
    row("check_qa_readonly_contract3", ok, "; ".join(detail) if detail else "")


def main(argv=None):
    ensure_fixtures()
    check_index_scan_contract1()
    check_drift_watch_contract2()
    check_qa_readonly_contract3()
    print("")
    if FAILURES:
        print("checks_readtrio: FAIL %s" % ", ".join(FAILURES))
        return 1
    print("checks_readtrio: PASS")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
