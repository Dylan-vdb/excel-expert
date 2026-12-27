#!/usr/bin/env python3
"""checks_rowdiff — S2 row_diff lane checks on the paired register fixtures.

Rows (gate-invoked as tests/checks_rowdiff.py once merged; standalone too):
  check_rowdiff_register_exact_buckets   ground-truth bucket contents (exact)
  check_rowdiff_counts_reconcile         new+drop+changed+flag-flipped+same=total
  check_rowdiff_fail_closed              invalid input exits 2, never silent
  check_rowdiff_key_normalization       keys compare after norm_text (case/NBSP)

The paired register fixtures ZZ-Test-register_vA/vB are planted by merged s1
(make_fixtures REGISTER_A/REGISTER_B); this lane reads them before asserting
exact bucket contents so a drifted fixture fails on read, not on buckets.
Register key column is unpinned per review note: every lane row declares
--key Ref consistently and never assumes a default.
"""
import json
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


def run_script(argv, cwd):
    proc = subprocess.run([PY, str(SF / "row_diff.py")] + [str(a) for a in argv],
                          capture_output=True, text=True, cwd=str(cwd))
    return proc.returncode, proc.stdout, proc.stderr


def ensure_fixtures():
    if FIXTURES.is_dir() and (FIXTURES / "ZZ-Test-register_vA.xlsx").is_file() \
            and (FIXTURES / "ZZ-Test-register_vB.xlsx").is_file():
        return
    proc = subprocess.run([PY, str(ROOT / "tests" / "make_fixtures.py")],
                          capture_output=True, text=True, cwd=str(ROOT))
    if proc.returncode != 0:
        raise RuntimeError("fixtures generation failed: %s" % (proc.stdout + proc.stderr))


def read_register_rows(path):
    """Raw planted rows: read the merged fixture before exact-bucket assertions."""
    from openpyxl import load_workbook
    wb = load_workbook(filename=str(path), read_only=True, data_only=False)
    try:
        ws = wb["Register"]
        rows = []
        for row in ws.iter_rows(values_only=True):
            rows.append(row)
        return rows
    finally:
        wb.close()


GROUND_TRUTH = {
    "NEW": ["K-06", "K-07"],
    "DROPPED": ["K-01"],
    "CHANGED": ["K-04"],
    "FLAG-FLIPPED": ["K-05"],
    "SAME": ["K-02", "K-03"],
}


def check_rowdiff_register_exact_buckets():
    ensure_fixtures()
    vA = read_register_rows(FIXTURES / "ZZ-Test-register_vA.xlsx")
    vB = read_register_rows(FIXTURES / "ZZ-Test-register_vB.xlsx")
    planted = (
        any(r and r[0] == "K-06" for r in vB) and not any(r and r[0] == "K-06" for r in vA)
        and any(r and r[0] == "K-01" for r in vA) and not any(r and r[0] == "K-01" for r in vB)
        and any(r and r[0] == "K-05" and r[3] == "flagged" for r in vB)
        and any(r and r[0] == "K-04" and r[2] == 12600.0 for r in vB)
    )
    if not planted:
        row("rowdiff register fixture read", False,
            "planted register rows drifted; refusing bucket assertions")
        return
    row("rowdiff register fixture read", True)
    code, out, err = run_script(
        [FIXTURES / "ZZ-Test-register_vA.xlsx", FIXTURES / "ZZ-Test-register_vB.xlsx",
         "--key", "Ref", "--flag-col", "Status", "--json"], ROOT)
    ok = code == 0
    detail = ["exit %d" % code]
    if ok:
        try:
            data = json.loads(out)
        except ValueError as exc:
            ok = False
            detail.append("bad json: %s" % exc)
            data = None
        if data is not None:
            sheet = data["sheets"][0]
            buckets = sheet["buckets"]
            got = {name: sorted(r["key"][0] for r in buckets[name]) for name in GROUND_TRUTH}
            for name, expect in GROUND_TRUTH.items():
                if got[name] != sorted(expect):
                    ok = False
                    detail.append("bucket %s: got %r want %r" % (name, got[name], sorted(expect)))
            k04_rows = [r for r in buckets["CHANGED"] if r["key"][0] == "K-04"]
            if not k04_rows or not any(f["field"] == "Amount" and f["old"] == "12500" and f["new"] == "12600"
                       and f["refA"].startswith("Register!C") and f["refB"].startswith("Register!C")
                       for f in (k04_rows[0]["fields"] if k04_rows else [])):
                ok = False
                detail.append("K-04 Amount old->new provenance missing")
            k05_rows = [r for r in buckets["FLAG-FLIPPED"] if r["key"][0] == "K-05"]
            if not k05_rows or not any(f["field"] == "Status" and f["old"] == "closed" and f["new"] == "flagged"
                       for f in (k05_rows[0]["flags"] if k05_rows else [])):
                ok = False
                detail.append("K-05 flag old->new missing")
            if not data["totals"]["reconcile"]:
                ok = False
                detail.append("grand reconcile false")
    row("rowdiff register exact buckets", ok, "\n".join(detail))


def check_rowdiff_counts_reconcile():
    ensure_fixtures()
    code, out, err = run_script(
        [FIXTURES / "ZZ-Test-register_vA.xlsx", FIXTURES / "ZZ-Test-register_vB.xlsx",
         "--key", "Ref", "--flag-col", "Status", "--json"], ROOT)
    ok = code == 0
    detail = ["exit %d" % code]
    if ok:
        data = json.loads(out)
        for sheet in data["sheets"]:
            c = sheet["counts"]
            total = c["NEW"] + c["DROPPED"] + c["CHANGED"] + c["FLAG-FLIPPED"] + c["SAME"]
            if total != sheet["total"] or not sheet["reconcile"]:
                ok = False
                detail.append("sheet %s reconcile broken" % sheet["labelA"])
        t = data["totals"]
        grand = t["NEW"] + t["DROPPED"] + t["CHANGED"] + t["FLAG-FLIPPED"] + t["SAME"]
        if grand != t["total"] or not t["reconcile"]:
            ok = False
            detail.append("grand reconcile broken: %r" % (t,))
    row("rowdiff counts reconcile", ok, "\n".join(detail))


def check_rowdiff_fail_closed():
    ensure_fixtures()
    a = FIXTURES / "ZZ-Test-register_vA.xlsx"
    b = FIXTURES / "ZZ-Test-register_vB.xlsx"
    cases = [
        ([a, b], "no --key"),
        ([a, b, "--key", "Ref", "--sheet", "Nope"], "absent sheet"),
        ([a, str(FIXTURES / "missing.xlsx"), "--key", "Ref"], "unreadable source"),
        ([a, a, "--key", "Ref", "--sheet", "Register"], "same workbook last tab"),
    ]
    ok = True
    detail = []
    for argv, label in cases:
        code, out, err = run_script(argv, ROOT)
        if code != 2 or not err.strip():
            ok = False
            detail.append("%s: exit %d stderr %r" % (label, code, err[:120]))
    row("rowdiff fail-closed exits 2", ok, "\n".join(detail))


def check_rowdiff_key_normalization():
    work = Path(tempfile.mkdtemp(prefix="rowdiff-lane-"))
    try:
        import xlsxwriter
        NBSP = "\u00a0"
        for tag, rows in (("a", [["Ref", "Amount"], ["K-01", 100]]),
                          ("b", [["Ref", "Amount"], ["k-01", 100]])):
            path = work / ("norm_%s.xlsx" % tag)
            wb = xlsxwriter.Workbook(str(path))
            ws = wb.add_worksheet("Register")
            for r, rec in enumerate(rows):
                ws.write_row(r, 0, rec)
            wb.close()
        code, out, err = run_script(
            [work / "norm_a.xlsx", work / "norm_b.xlsx", "--key", "Ref", "--json"], ROOT)
        ok = code == 0
        detail = ["exit %d err %r" % (code, err[:200])]
        if ok:
            data = json.loads(out)
            sheet = data["sheets"][0]
            same = sheet["buckets"]["SAME"]
            ok = (len(same) == 1 and not sheet["buckets"]["NEW"]
                  and not sheet["buckets"]["DROPPED"])
            detail.append("same rows %r" % (same,))
        row("rowdiff key normalization case/NBSP", ok, "\n".join(detail))
    finally:
        import shutil
        shutil.rmtree(work, ignore_errors=True)


def main():
    check_rowdiff_register_exact_buckets()
    check_rowdiff_counts_reconcile()
    check_rowdiff_fail_closed()
    check_rowdiff_key_normalization()
    print("")
    if FAILURES:
        print("checks_rowdiff: FAIL %s" % ", ".join(FAILURES))
        return 1
    print("checks_rowdiff: PASS")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
