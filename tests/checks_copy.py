#!/usr/bin/env python3
"""checks_copy — copy-lane contract rows for the ten-script matrix (S9 §6/§7/§8/§10).

Rows (invoked by the merged gate once this lane merges; standalone exit 0):
check_derive_refresh_contract6, check_snapshot_workbook_contract7,
check_diff_headers_schema_contract8, check_redact_export_contract10, plus
check_copy_then_work_guards / check_copy_then_work_mechanism covering the
AGENTS.md:64 locked/cloud_sync class row per script.

Discipline: every scratch write lands in a temp directory (never the repo
root, never the tracked absorbed-sheets.json); the index is read read-only —
the populated-index row reads pii_classification from a scratch index beside
read-trio's scratch-index writes, and the tracked file is asserted unchanged.
Fixtures are synthetic ZZ-Test only; cell values are never printed.
"""
import hashlib
import json
import os
import re
import subprocess
import sys
import tempfile
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "state" / "fixtures"
SF = ROOT / "smart-functions"
PY = sys.executable

FAILURES = []


def row(name, ok, detail=""):
    print("%s -> %s -> %s" % ("copy-lane", name, "PASS" if ok else "FAIL"))
    if not ok:
        FAILURES.append(name)
        if detail:
            print("    " + detail.replace("\n", "\n    "))
    return ok


def run(argv, cwd=None, env=None, check=None):
    proc = subprocess.run([PY] + argv, cwd=str(cwd or ROOT), capture_output=True,
                          text=True, env=env)
    return proc


def fixture(name):
    path = FIXTURES / name
    if not path.is_file():
        raise SystemExit("missing fixture %s (run tests/make_fixtures.py)" % path)
    return path


def sha256_file(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def index_entry(path, lock_state="clean", pii="none", fmt="xlsx"):
    p = Path(path)
    return {
        "id": "fixture", "path": str(p.resolve()), "role": "fixture",
        "feeds": [], "fed_by": [], "owner": "fixture", "touch_cadence": "once",
        "format": fmt, "macros": False, "client_data": True,
        "sha256": sha256_file(p), "last_seen": "2026-12-25",
        "location_class": "local", "lock_state": lock_state,
        "formula_density": 0.0, "staleness_status": "fresh",
        "signoff_state": "draft", "engagement_ref": None,
        "seasonality_tag": None, "pii_classification": pii,
        "last_verified_at": None}


def write_index(path, entry):
    Path(path).write_text(json.dumps({"version": 1, "sheets": [entry], "edges": []}),
                          encoding="utf-8")


def read_cells(path, sheet=None):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
    try:
        out = {}
        for name in wb.sheetnames:
            if sheet is not None and name != sheet:
                continue
            ws = wb[name]
            out[name] = [[c.value for c in row] for row in ws.iter_rows()]
        return out
    finally:
        wb.close()


# --------------------------------------------------------------------------
# contract 6
# --------------------------------------------------------------------------

def check_derive_refresh_contract6():
    source = fixture("ZZ-Test-mgmt_accounts.xlsx")
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        spec = {"version": 1, "sheets": ["Income Statement"],
                "columns": {"Income Statement": [0, 1, 4]}}
        spec_path = tmp / "view.json"
        spec_path.write_text(json.dumps(spec), encoding="utf-8")
        out = tmp / "derived.xlsx"
        proc = run(["smart-functions/derive_refresh.py", str(source),
                    str(spec_path), str(out)])
        if proc.returncode != 0:
            return row("check_derive_refresh_contract6", False,
                       "exit %d: %s" % (proc.returncode, proc.stderr[-400:]))
        if not out.is_file():
            return row("check_derive_refresh_contract6", False, "out not written")
        cells = read_cells(out)
        if list(cells) != ["Income Statement"]:
            return row("check_derive_refresh_contract6", False,
                       "sheets %r" % list(cells))
        sheet = cells["Income Statement"]
        if sheet[0][:3] != ["Account", "Jan", "Total"]:
            return row("check_derive_refresh_contract6", False,
                       "header %r" % (sheet[0][:3],))
        if sheet[1][2] != "=SUM(B2:D2)":
            return row("check_derive_refresh_contract6", False,
                       "formula not recomputed into fresh copy: %r" % (sheet[1][2],))
        proc = run(["smart-functions/derive_refresh.py", str(source),
                    str(spec_path), str(source)])
        if proc.returncode == 0:
            return row("check_derive_refresh_contract6", False,
                       "out == source not refused")
        proc = run(["smart-functions/derive_refresh.py",
                    str(fixture("ZZ-Test-price_list.xlsm")), str(spec_path),
                    str(tmp / "m.xlsx")])
        if proc.returncode == 0:
            return row("check_derive_refresh_contract6", False,
                       ".xlsm source not refused")
        refusal = proc.stdout + proc.stderr
        if "macros stay inventory" not in refusal:
            return row("check_derive_refresh_contract6", False,
                       ".xlsm refusal does not name the macros gate: %r" % refusal[-200:])
        if (tmp / "m.xlsx").exists():
            return row("check_derive_refresh_contract6", False,
                       "refused run wrote output")
        bad = {"version": 1, "sheets": ["Income Statement"],
               "columns": {"Income Statement": [0, 999]}}
        bad_path = tmp / "bad.json"
        bad_path.write_text(json.dumps(bad), encoding="utf-8")
        out_bad = tmp / "derived_bad.xlsx"
        proc = run(["smart-functions/derive_refresh.py", str(source),
                    str(bad_path), str(out_bad)])
        if proc.returncode == 0:
            return row("check_derive_refresh_contract6", False,
                       "out-of-range columns accepted")
        if out_bad.exists():
            return row("check_derive_refresh_contract6", False,
                       "refused run left the fresh copy behind")
        before = sha256_file(source)
        for lock in ("locked", "cloud_sync"):
            entry = index_entry(source, lock)
            idx = tmp / ("index6_%s.json" % lock)
            idx.write_text(json.dumps({"version": 1, "sheets": [entry], "edges": []}),
                           encoding="utf-8")
            out_l = tmp / ("derived_%s.xlsx" % lock)
            proc = run(["smart-functions/derive_refresh.py", str(source),
                        str(spec_path), str(out_l), "--index", str(idx)])
            if proc.returncode != 0:
                return row("check_derive_refresh_contract6", False,
                           "%s source run exit %d: %s"
                           % (lock, proc.returncode, proc.stderr[-200:]))
            if not out_l.is_file():
                return row("check_derive_refresh_contract6", False,
                           "%s run wrote no copy" % lock)
            cells_l = read_cells(out_l)
            if cells_l["Income Statement"][0][:3] != ["Account", "Jan", "Total"]:
                return row("check_derive_refresh_contract6", False,
                           "%s derived view wrong" % lock)
        if sha256_file(source) != before:
            return row("check_derive_refresh_contract6", False,
                       "locked run touched the source")
    return row("check_derive_refresh_contract6", True)


# --------------------------------------------------------------------------
# contract 7
# --------------------------------------------------------------------------

def check_snapshot_workbook_contract7():
    source = fixture("ZZ-Test-mgmt_accounts.xlsx")
    digest = sha256_file(source)
    today = date.today().isoformat()
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        archive = tmp / "archive"
        proc = run(["smart-functions/snapshot_workbook.py", str(source),
                    "--archive", str(archive)])
        if proc.returncode != 0:
            return row("check_snapshot_workbook_contract7", False,
                       "exit %d: %s" % (proc.returncode, proc.stderr[-400:]))
        day = archive / today
        snaps = list(day.glob("ZZ-Test-mgmt_accounts__*.xlsx")) if day.is_dir() else []
        if len(snaps) != 1:
            return row("check_snapshot_workbook_contract7", False,
                       "snapshot files %r" % snaps)
        snap = snaps[0]
        if not re.match(r"^ZZ-Test-mgmt_accounts__[0-9a-f]{8}\.xlsx$", snap.name):
            return row("check_snapshot_workbook_contract7", False,
                       "snapshot name %r" % snap.name)
        if snap.read_bytes() != source.read_bytes():
            return row("check_snapshot_workbook_contract7", False,
                       "snapshot bytes differ from source")
        manifest = archive / "manifest.jsonl"
        if not manifest.is_file():
            return row("check_snapshot_workbook_contract7", False, "no manifest")
        lines = manifest.read_text(encoding="utf-8").strip().splitlines()
        if not lines:
            return row("check_snapshot_workbook_contract7", False, "manifest empty")
        entry = json.loads(lines[-1])
        for field in ("path", "sha256", "snapshot_date", "source_path"):
            if field not in entry:
                return row("check_snapshot_workbook_contract7", False,
                           "manifest missing %s" % field)
        if entry["sha256"] != digest:
            return row("check_snapshot_workbook_contract7", False, "sha256 mismatch")
        if entry["snapshot_date"] != today:
            return row("check_snapshot_workbook_contract7", False,
                       "snapshot date %r" % entry["snapshot_date"])
        if source.name not in entry["source_path"]:
            return row("check_snapshot_workbook_contract7", False,
                       "source path %r" % entry["source_path"])
        before = len(lines)
        proc = run(["smart-functions/snapshot_workbook.py", str(source),
                    "--archive", str(archive)])
        if proc.returncode == 0:
            return row("check_snapshot_workbook_contract7", False,
                       "overwrite existing snapshot not refused")
        after = len(manifest.read_text(encoding="utf-8").strip().splitlines())
        if after != before:
            return row("check_snapshot_workbook_contract7", False,
                       "refused run appended to manifest")
    return row("check_snapshot_workbook_contract7", True)


# --------------------------------------------------------------------------
# contract 8
# --------------------------------------------------------------------------

def check_diff_headers_schema_contract8():
    csv_fix = fixture("ZZ-Test-csv_export.csv")
    baseline = fixture("ZZ-Test-csv_export_baseline.json")
    proc = run(["smart-functions/diff_headers_schema.py", str(csv_fix), str(baseline)])
    if proc.returncode != 0:
        return row("check_diff_headers_schema_contract8", False,
                   "plain exit %d (contract: 0 always): %s" % (proc.returncode, proc.stderr[-300:]))
    out = proc.stdout
    if "qty" not in out or "region" not in out:
        return row("check_diff_headers_schema_contract8", False,
                   "drift report missing columns: %r" % out[-300:])
    for kind in ("renamed", "removed", "added", "shifted"):
        if kind not in out:
            return row("check_diff_headers_schema_contract8", False,
                       "report lacks %s category" % kind)
    proc = run(["smart-functions/diff_headers_schema.py", str(csv_fix), str(baseline),
                "--strict"])
    if proc.returncode != 2:
        return row("check_diff_headers_schema_contract8", False,
                   "--strict exit %d (want 2)" % proc.returncode)
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        same = {"version": 1, "source": "live export", "sheet": "csv_export",
                "headers": ["product", "id", "quantity", "unit_price", "total"]}
        same_path = tmp / "same.json"
        same_path.write_text(json.dumps(same), encoding="utf-8")
        proc = run(["smart-functions/diff_headers_schema.py", str(csv_fix), str(same_path)])
        if proc.returncode != 0:
            return row("check_diff_headers_schema_contract8", False,
                       "identical headers exit %d" % proc.returncode)
        proc = run(["smart-functions/diff_headers_schema.py", str(csv_fix), str(same_path),
                    "--strict"])
        if proc.returncode != 0:
            return row("check_diff_headers_schema_contract8", False,
                       "identical headers --strict exit %d (want 0)" % proc.returncode)
        bad = {"version": 2, "source": "x", "sheet": "csv_export", "headers": []}
        bad_path = tmp / "bad.json"
        bad_path.write_text(json.dumps(bad), encoding="utf-8")
        proc = run(["smart-functions/diff_headers_schema.py", str(csv_fix), str(bad_path)])
        if proc.returncode == 0:
            return row("check_diff_headers_schema_contract8", False,
                       "invalid baseline accepted")
    return row("check_diff_headers_schema_contract8", True)


# --------------------------------------------------------------------------
# contract 10
# --------------------------------------------------------------------------

def check_redact_export_contract10():
    source = fixture("ZZ-Test-mgmt_accounts.xlsx")
    clean_env = {k: v for k, v in os.environ.items() if k != "EXCEL_REDACT_SALT"}
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        out = tmp / "shareable.xlsx"
        # hashing map without salt must still refuse
        pii_hash = {"version": 1, "columns": {"TB!Account": "identifier"}}
        map_hash = tmp / "pii_hash.json"
        map_hash.write_text(json.dumps(pii_hash), encoding="utf-8")
        proc = run(["smart-functions/redact_export.py", str(source), "--out", str(out),
                    "--pii-map", str(map_hash)], env=clean_env)
        if proc.returncode == 0:
            return row("check_redact_export_contract10", False,
                       "salt-unset hashing run exited 0")
        if "EXCEL_REDACT_SALT" not in (proc.stdout + proc.stderr):
            return row("check_redact_export_contract10", False,
                       "refusal does not name EXCEL_REDACT_SALT")
        if out.exists():
            return row("check_redact_export_contract10", False,
                       "refused run wrote the shareable copy")
        # drop-only without salt must succeed
        pii_drop = {"version": 1, "columns": {"TB!Date": "popia_restricted"}}
        map_drop = tmp / "pii_drop.json"
        map_drop.write_text(json.dumps(pii_drop), encoding="utf-8")
        out_drop = tmp / "shareable_drop.xlsx"
        proc = run(["smart-functions/redact_export.py", str(source), "--out", str(out_drop),
                    "--pii-map", str(map_drop)], env=clean_env)
        if proc.returncode != 0:
            return row("check_redact_export_contract10", False,
                       "drop-only salt-unset run failed: %s" % (proc.stderr[-200:],))
        salted = dict(clean_env)
        salted["EXCEL_REDACT_SALT"] = "fixture-salt"
        pii = {"version": 1, "columns": {"TB!Account": "identifier",
                                         "TB!Date": "popia_restricted"}}
        map_path = tmp / "pii.json"
        map_path.write_text(json.dumps(pii), encoding="utf-8")
        out2 = tmp / "shareable2.xlsx"
        proc = run(["smart-functions/redact_export.py", str(source), "--out", str(out2),
                    "--pii-map", str(map_path)], env=salted)
        if proc.returncode != 0:
            return row("check_redact_export_contract10", False,
                       "map run exit %d: %s" % (proc.returncode, proc.stderr[-300:]))
        logged = proc.stdout + proc.stderr
        if "dropped column TB!Date" not in logged or "hashed column TB!Account" not in logged:
            return row("check_redact_export_contract10", False,
                       "log missing drop/hash lines: %r" % logged[-300:])
        if "ZZ-1001" in logged or "Sales Domestic" in logged:
            return row("check_redact_export_contract10", False,
                       "log leaked values")
        cells = read_cells(out2)
        tb = cells["TB"]
        if tb[0][:3] != ["Account", "Debit", "Credit"]:
            return row("check_redact_export_contract10", False,
                       "TB header %r" % (tb[0][:3],))
        hashed0 = tb[1][0]
        if not re.match(r"^[0-9a-f]{64}$", str(hashed0)):
            return row("check_redact_export_contract10", False,
                       "identifier not hashed: %r" % (hashed0,))
        if hashed0 == "ZZ-1001":
            return row("check_redact_export_contract10", False, "value not hashed")
        out3 = tmp / "shareable3.xlsx"
        proc = run(["smart-functions/redact_export.py", str(source), "--out", str(out3),
                    "--pii-map", str(map_path)], env=salted)
        cells3 = read_cells(out3)
        if cells3["TB"][1][0] != hashed0:
            return row("check_redact_export_contract10", False,
                       "hash not deterministic across runs")
        # populated index: pii_classification read read-only
        scratch = tmp / "scratch"
        scratch.mkdir()
        index = {"version": 1, "sheets": [{
            "id": "mgmt", "path": str(source), "role": "fixture", "feeds": [],
            "fed_by": [], "owner": "fixture", "touch_cadence": "once",
            "format": "xlsx", "macros": False, "client_data": True,
            "sha256": sha256_file(source), "last_seen": "2026-12-25",
            "location_class": "local", "lock_state": "clean",
            "formula_density": 0.0, "staleness_status": "fresh",
            "signoff_state": "draft", "engagement_ref": None,
            "seasonality_tag": None, "pii_classification": "popia_restricted",
            "last_verified_at": None}], "edges": []}
        index_path = scratch / "absorbed-sheets.json"
        index_path.write_text(json.dumps(index), encoding="utf-8")
        before_index = index_path.read_bytes()
        out4 = tmp / "shareable4.xlsx"
        proc = run(["smart-functions/redact_export.py", str(source), "--out", str(out4),
                    "--index", str(index_path)], env=salted)
        if proc.returncode != 0:
            return row("check_redact_export_contract10", False,
                       "populated-index run exit %d: %s" % (proc.returncode, proc.stderr[-300:]))
        if index_path.read_bytes() != before_index:
            return row("check_redact_export_contract10", False,
                       "index written (must stay read-only)")
        cells4 = read_cells(out4)
        for sheet_rows in cells4.values():
            for row_cells in sheet_rows:
                if any(c not in (None, "") for c in row_cells):
                    return row("check_redact_export_contract10", False,
                               "popia_restricted workbook kept columns")
        if "dropped column" not in (proc.stdout + proc.stderr):
            return row("check_redact_export_contract10", False, "no drop log")
        proc = run(["smart-functions/redact_export.py", str(source), "--out", str(source)],
                   env=salted)
        if proc.returncode == 0:
            return row("check_redact_export_contract10", False,
                       "out == source not refused")
    tracked = ROOT / "absorbed-sheets.json"
    if tracked.is_file():
        data = json.loads(tracked.read_text(encoding="utf-8"))
        if data.get("sheets") != [] or data.get("edges") != []:
            return row("check_redact_export_contract10", False,
                       "tracked index dirtied by the lane")
    return row("check_redact_export_contract10", True)


def check_copy_then_work_guards():
    """Per-script guard rows: locked/cloud_sync sources copy-then-work (class row)."""
    source = fixture("ZZ-Test-mgmt_accounts.xlsx")
    before = sha256_file(source)
    csv_fix = fixture("ZZ-Test-csv_export.csv")
    csv_before = sha256_file(csv_fix)
    salted = dict(os.environ)
    salted["EXCEL_REDACT_SALT"] = "guard-salt"
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        # snapshot guard: locked source snapshots through the scratch copy
        entry = index_entry(source, "locked")
        idx = tmp / "index_snap.json"
        write_index(idx, entry)
        archive = tmp / "archive"
        proc = run(["smart-functions/snapshot_workbook.py", str(source),
                    "--archive", str(archive), "--index", str(idx)])
        if proc.returncode != 0:
            return row("check_copy_then_work_guards", False,
                       "locked snapshot exit %d: %s" % (proc.returncode, proc.stderr[-200:]))
        day = archive / date.today().isoformat()
        snaps = list(day.glob("ZZ-Test-mgmt_accounts__*.xlsx")) if day.is_dir() else []
        if len(snaps) != 1:
            return row("check_copy_then_work_guards", False, "locked snapshot missing")
        if snaps[0].read_bytes() != source.read_bytes():
            return row("check_copy_then_work_guards", False, "locked snapshot bytes differ")
        manifest = archive / "manifest.jsonl"
        lines = manifest.read_text(encoding="utf-8").strip().splitlines()
        entry_manifest = json.loads(lines[-1])
        if source.name not in entry_manifest.get("source_path", ""):
            return row("check_copy_then_work_guards", False,
                       "manifest source path %r" % entry_manifest.get("source_path"))
        # diff guard: locked csv drifts through the scratch copy
        entry_csv = index_entry(csv_fix, "locked", fmt="csv")
        idx_csv = tmp / "index_diff.json"
        write_index(idx_csv, entry_csv)
        proc = run(["smart-functions/diff_headers_schema.py", str(csv_fix),
                    str(fixture("ZZ-Test-csv_export_baseline.json")), "--strict",
                    "--index", str(idx_csv)])
        if proc.returncode != 2:
            return row("check_copy_then_work_guards", False,
                       "locked csv --strict exit %d (want 2)" % proc.returncode)
        if "removed" not in proc.stdout:
            return row("check_copy_then_work_guards", False,
                       "locked csv report missing categories: %r" % proc.stdout[-200:])
        # redact guard: locked source redacts through the scratch copy
        entry_red = index_entry(source, "locked", pii="none")
        idx_red = tmp / "index_redact.json"
        write_index(idx_red, entry_red)
        out_r = tmp / "shareable_guard.xlsx"
        proc = run(["smart-functions/redact_export.py", str(source), "--out", str(out_r),
                    "--index", str(idx_red)], env=salted)
        if proc.returncode != 0:
            return row("check_copy_then_work_guards", False,
                       "locked redact exit %d: %s" % (proc.returncode, proc.stderr[-200:]))
        if not out_r.is_file():
            return row("check_copy_then_work_guards", False, "locked redact wrote no copy")
        cells_r = read_cells(out_r)
        if cells_r["TB"][0][:4] != ["Account", "Date", "Debit", "Credit"]:
            return row("check_copy_then_work_guards", False,
                       "locked redact copy wrong: %r" % (cells_r["TB"][0][:4],))
        if sha256_file(source) != before or sha256_file(csv_fix) != csv_before:
            return row("check_copy_then_work_guards", False,
                       "locked guard run touched a source")
        # fails closed: an unreadable index refuses cleanly (no traceback)
        missing = tmp / "absent.json"
        spec_missing = {"version": 1, "sheets": ["Income Statement"]}
        spec_path_m = tmp / "spec_m.json"
        spec_path_m.write_text(json.dumps(spec_missing), encoding="utf-8")
        probes = [
            ["smart-functions/derive_refresh.py", str(source), str(spec_path_m), str(tmp / "o.xlsx"), "--index", str(missing)],
            ["smart-functions/snapshot_workbook.py", str(source), "--archive", str(tmp / "a2"), "--index", str(missing)],
            ["smart-functions/diff_headers_schema.py", str(csv_fix), str(fixture("ZZ-Test-csv_export_baseline.json")), "--index", str(missing)],
            ["smart-functions/redact_export.py", str(source), "--out", str(tmp / "o2.xlsx"), "--index", str(missing)],
        ]
        for argv in probes:
            env = salted if argv[0].endswith("redact_export.py") else None
            proc = run(argv, env=env)
            if proc.returncode == 0:
                return row("check_copy_then_work_guards", False,
                           "unreadable index accepted by %s" % argv[0])
            if "Traceback" in proc.stdout + proc.stderr:
                return row("check_copy_then_work_guards", False,
                           "unreadable index traceback from %s" % argv[0])
    return row("check_copy_then_work_guards", True)


def check_copy_then_work_mechanism():
    """In-process probe: a locked/cloud_sync source routes through a scratch copy."""
    import importlib.util
    source = fixture("ZZ-Test-mgmt_accounts.xlsx")
    spec = {"version": 1, "sheets": ["Income Statement"],
            "columns": {"Income Statement": [0, 1, 4]}}
    mod_path = SF / "derive_refresh.py"
    mod_spec = importlib.util.spec_from_file_location("derive_refresh_mech", mod_path)
    mod = importlib.util.module_from_spec(mod_spec)
    mod_spec.loader.exec_module(mod)
    real_mkdtemp = mod.tempfile.mkdtemp
    calls = []

    def spy(*a, **k):
        made = real_mkdtemp(*a, **k)
        calls.append(made)
        return made

    mod.tempfile.mkdtemp = spy
    try:
        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            spec_path = tmp / "view.json"
            spec_path.write_text(json.dumps(spec), encoding="utf-8")
            for lock in ("locked", "cloud_sync"):
                entry = index_entry(source, lock)
                idx = tmp / ("index_mech_%s.json" % lock)
                write_index(idx, entry)
                calls.clear()
                out_m = tmp / ("mech_%s.xlsx" % lock)
                try:
                    mod.derive(str(source), str(spec_path), str(out_m), str(idx))
                except BaseException as exc:  # SafetyRefusal is exit-style
                    return row("check_copy_then_work_mechanism", False,
                               "%s derive raised %r" % (lock, exc))
                if not calls:
                    return row("check_copy_then_work_mechanism", False,
                               "%s source opened without a scratch copy" % lock)
                if not out_m.is_file():
                    return row("check_copy_then_work_mechanism", False,
                               "%s derive wrote no copy" % lock)
            entry = index_entry(source, "clean")
            idx = tmp / "index_mech_clean.json"
            write_index(idx, entry)
            calls.clear()
            out_c = tmp / "mech_clean.xlsx"
            try:
                mod.derive(str(source), str(spec_path), str(out_c), str(idx))
            except BaseException as exc:
                return row("check_copy_then_work_mechanism", False,
                           "clean derive raised %r" % exc)
            if calls:
                return row("check_copy_then_work_mechanism", False,
                           "clean source copied to scratch unnecessarily")
            # same probe for the other three copy-lane scripts
            csv_src = fixture("ZZ-Test-csv_export.csv")

            def snap_call(m, idx, clean):
                archive = tmp / ("arch_mech_clean" if clean else "arch_mech")
                return m.snapshot(str(source), str(archive), str(idx))

            def diff_call(m, idx, clean):
                return m.live_headers(str(csv_src), "csv_export", str(idx))

            def redact_call(m, idx, clean):
                out_r = tmp / ("mech_red_clean.xlsx" if clean else "mech_red.xlsx")
                return m.redact(str(source), str(out_r), None, str(idx))

            probes = [
                ("snapshot_workbook", snap_call, None),
                ("diff_headers_schema", diff_call, None),
                ("redact_export", redact_call, "guard-salt"),
            ]
            saved_salt = os.environ.get("EXCEL_REDACT_SALT")
            try:
                for stem, call, salt in probes:
                    mod_path = SF / ("%s.py" % stem)
                    mspec = importlib.util.spec_from_file_location("mech_" + stem, mod_path)
                    mmod = importlib.util.module_from_spec(mspec)
                    mspec.loader.exec_module(mmod)
                    target = csv_src if stem == "diff_headers_schema" else source
                    calls.clear()
                    entry = index_entry(target, "locked",
                                       fmt="csv" if stem == "diff_headers_schema" else "xlsx")
                    idx = tmp / ("index_mech_%s.json" % stem)
                    write_index(idx, entry)
                    if salt:
                        os.environ["EXCEL_REDACT_SALT"] = salt
                    try:
                        call(mmod, idx, False)
                    except BaseException as exc:
                        return row("check_copy_then_work_mechanism", False,
                                   "%s locked raised %r" % (stem, exc))
                    finally:
                        if salt:
                            os.environ.pop("EXCEL_REDACT_SALT", None)
                    if not calls:
                        return row("check_copy_then_work_mechanism", False,
                                   "%s locked source opened without a scratch copy" % stem)
                    calls.clear()
                    entry = index_entry(target, "clean",
                                       fmt="csv" if stem == "diff_headers_schema" else "xlsx")
                    idx = tmp / ("index_clean_%s.json" % stem)
                    write_index(idx, entry)
                    if salt:
                        os.environ["EXCEL_REDACT_SALT"] = salt
                    try:
                        call(mmod, idx, True)
                    except BaseException as exc:
                        return row("check_copy_then_work_mechanism", False,
                                   "%s clean raised %r" % (stem, exc))
                    finally:
                        if salt:
                            os.environ.pop("EXCEL_REDACT_SALT", None)
                    if calls:
                        return row("check_copy_then_work_mechanism", False,
                                   "%s clean source copied to scratch unnecessarily" % stem)
            finally:
                if saved_salt is None:
                    os.environ.pop("EXCEL_REDACT_SALT", None)
                else:
                    os.environ["EXCEL_REDACT_SALT"] = saved_salt
    finally:
        mod.tempfile.mkdtemp = real_mkdtemp
    return row("check_copy_then_work_mechanism", True)


CHECKS = [
    check_derive_refresh_contract6,
    check_copy_then_work_guards,
    check_copy_then_work_mechanism,
    check_snapshot_workbook_contract7,
    check_diff_headers_schema_contract8,
    check_redact_export_contract10,
]


def main():
    proc = subprocess.run([PY, str(ROOT / "tests" / "make_fixtures.py"),
                           "--dest", str(FIXTURES)], cwd=str(ROOT),
                          capture_output=True, text=True)
    if proc.returncode != 0:
        print("make_fixtures FAILED")
        print(proc.stdout[-500:] + proc.stderr[-500:])
        return 1
    for check in CHECKS:
        check()
    if FAILURES:
        print("checks_copy: FAIL (%s)" % ", ".join(FAILURES))
        return 1
    print("checks_copy: PASS")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
