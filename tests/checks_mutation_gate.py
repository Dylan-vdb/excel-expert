#!/usr/bin/env python3
"""checks_mutation_gate — xl-012 S3 mutation-gate lane checks.

Rows (gate-invoked as tests/checks_mutation_gate.py; standalone exit 0 green):
  check_mutation_guard_and_hash_assertion
  check_dry_run_artifacts
  check_idempotency_and_write_guard_report
  check_hash_assertion_after_work

Every output lives in a scratch temp directory; fixtures are read-only.
"""
import io
import json
import os
import subprocess
import sys
import tempfile
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
FIXTURES = ROOT / "state" / "fixtures"
SCRIPTS = ROOT / "smart-functions"
sys.path.insert(0, str(SCRIPTS))
from common import (SafetyRefusal, assert_source_hash_unchanged,  # noqa: E402
                    atomic_write_bytes, mutation_guard, sha256_file)
from snapshot_workbook import snapshot_name  # noqa: E402

FAILURES = []
SOURCE = FIXTURES / "ZZ-Test-mgmt_accounts.xlsx"


def row(name, ok, detail=""):
    print("%s -> %s" % (name, "PASS" if ok else "FAIL"))
    if detail:
        for line in detail.strip().splitlines():
            print("    " + line)
    if not ok:
        FAILURES.append(name)


def run(args, env=None):
    proc = subprocess.run([sys.executable] + args, cwd=str(ROOT),
                          capture_output=True, text=True, env=env)
    return proc.returncode, proc.stdout, proc.stderr


def write_spec(tmp):
    spec = tmp / "ZZ-Test-view.json"
    spec.write_text(json.dumps({"version": 1, "sheets": ["Income Statement"],
                                "columns": {"Income Statement": [0, 1, 4]}}),
                    encoding="utf-8")
    pii = tmp / "ZZ-Test-pii.json"
    pii.write_text(json.dumps({"version": 1, "columns": {
        "Income Statement!Account": "identifier"}}), encoding="utf-8")
    return spec, pii


def guard_blocks(out):
    return [ln for ln in out.splitlines() if ln.startswith("write-guard ")]


def guard_ok(block, source, target, operation, hash_before):
    return all(token in block for token in (
        "source=%s" % source, "target=%s" % target,
        "operation=%s" % operation, "hash-before=%s" % hash_before))


def check_guard_unit():
    problems = []
    with tempfile.TemporaryDirectory() as t:
        t = Path(t)
        src = t / "ZZ-Test-src.txt"
        src.write_bytes(b"ZZ-Test original")
        before = sha256_file(src)
        captured = []
        rec = mutation_guard(src, t / "ZZ-Test-out.txt",
                             "unit:atomic_write", hash_before=before,
                             log=captured.append)
        if len(captured) != 1 or not guard_ok(
                captured[0], src, rec["target"], "unit:atomic_write", before):
            problems.append("mutation_guard block incomplete: %r" % captured)
        try:
            mutation_guard(src, src, "unit:illegal", hash_before=before,
                           log=lambda _msg: None)
            problems.append("mutation_guard allowed target == source")
        except SafetyRefusal:
            pass
        assert_source_hash_unchanged(src, before)
        src.write_bytes(b"ZZ-Test mutated")
        try:
            assert_source_hash_unchanged(src, before)
            problems.append("hash assertion did not fail on mutated source")
        except SafetyRefusal as exc:
            if "source hash changed during work" not in str(exc):
                problems.append("hash assertion not loud: %r" % exc)
        # atomic_write_bytes leaves no temp file and writes exact bytes
        target = t / "ZZ-Test-plan.json"
        payload = b'{"dry_run": true}\n'
        plan = atomic_write_bytes(target, payload, source=src,
                                  operation="unit:plan", log=lambda _msg: None)
        if target.read_bytes() != payload or not plan["applied"]:
            problems.append("atomic_write_bytes output wrong")
        if list(t.glob("*.tmp")):
            problems.append("atomic_write_bytes left temp files")
    row("check_mutation_guard_and_hash_assertion", not problems,
        "\n".join(problems))


def check_dry_run():
    problems = []
    source_hash = sha256_file(SOURCE)
    with tempfile.TemporaryDirectory() as t:
        t = Path(t)
        spec, pii = write_spec(t)
        cases = [
            ("derive_refresh", [str(SCRIPTS / "derive_refresh.py"), str(SOURCE),
                                str(spec), str(t / "ZZ-Test-out.xlsx")],
             t / "ZZ-Test-out.xlsx", 1, ["sheets", "operations"]),
            ("snapshot_workbook", [str(SCRIPTS / "snapshot_workbook.py"),
                                   str(SOURCE), "--archive",
                                   str(t / "ZZ-Test-archive")],
             t / "ZZ-Test-archive", 2, ["would_append", "operations"]),
            ("redact_export", [str(SCRIPTS / "redact_export.py"), str(SOURCE),
                               "--out", str(t / "ZZ-Test-red.xlsx"),
                               "--pii-map", str(pii)],
             t / "ZZ-Test-red.xlsx", 1, ["actions_log", "operations"]),
        ]
        for name, argv, target, op_count, keys in cases:
            plan_file = t / ("ZZ-Test-%s-plan.json" % name)
            code, out, err = run(argv + ["--dry-run", "--plan", str(plan_file)],
                                 env=dict(os.environ, EXCEL_REDACT_SALT="ZZ-Test-salt"))
            if code != 0:
                problems.append("%s dry-run exit %d: %s" % (name, code, err[-300:]))
                continue
            try:
                plan = json.loads(out)
            except ValueError as exc:
                problems.append("%s dry-run stdout not JSON: %s" % (name, exc))
                continue
            if plan.get("dry_run") is not True or plan.get("script") != name:
                problems.append("%s dry-run marker missing" % name)
            if plan.get("source_sha256") != source_hash:
                problems.append("%s source_sha256 wrong" % name)
            if guard_blocks(out):
                problems.append("%s dry-run emitted live mutation" % name)
            for key in keys:
                if key not in plan:
                    problems.append("%s plan missing %s" % (name, key))
            ops = plan.get("operations") or []
            if len(ops) != op_count:
                problems.append("%s operation count %d != %d"
                                % (name, len(ops), op_count))
            for op in ops:
                for field in ("source", "target", "operation", "hash_before",
                              "output_sha256", "output_bytes"):
                    if not op.get(field):
                        problems.append("%s op missing %s" % (name, field))
                if op.get("hash_before") != source_hash or op.get("applied") is not False:
                    problems.append("%s op hash/applied wrong" % name)
            if target.exists():
                problems.append("%s dry-run wrote target" % name)
            artifact = plan.get("plan_artifact") or {}
            if not artifact.get("applied") or not Path(plan_file).is_file():
                problems.append("%s plan artifact not written" % name)
            else:
                saved = json.loads(plan_file.read_text(encoding="utf-8"))
                body = {k: v for k, v in plan.items() if k != "plan_artifact"}
                if saved != body:
                    problems.append("%s saved plan artifact disagrees" % name)
    row("check_dry_run_artifacts", not problems, "\n".join(problems))


def check_idempotency():
    problems = []
    source_hash = sha256_file(SOURCE)
    with tempfile.TemporaryDirectory() as t:
        t = Path(t)
        spec, pii = write_spec(t)
        env = dict(os.environ, EXCEL_REDACT_SALT="ZZ-Test-salt")
        # derive_refresh: identical inputs -> identical output bytes
        outs = []
        guard_lines = []
        for n in ("d1", "d2"):
            out = t / ("ZZ-Test-%s.xlsx" % n)
            code, stdout, err = run([str(SCRIPTS / "derive_refresh.py"),
                                     str(SOURCE), str(spec), str(out)], env=env)
            if code != 0:
                problems.append("derive %s exit %d: %s" % (n, code, err[-300:]))
                continue
            outs.append(sha256_file(out))
            blocks = guard_blocks(stdout)
            if len(blocks) != 1 or not guard_ok(
                    blocks[0], SOURCE, out,
                    "derive_refresh:atomic_xlsxwriter(temp+os.replace)", source_hash):
                problems.append("derive write-guard block wrong: %r" % blocks)
            guard_lines.extend(blocks)
        if len(outs) == 2 and outs[0] != outs[1]:
            problems.append("derive output not byte-identical")
        # redact_export
        red_outs = []
        for n in ("r1", "r2"):
            out = t / ("ZZ-Test-%s.xlsx" % n)
            code, stdout, err = run([str(SCRIPTS / "redact_export.py"),
                                     str(SOURCE), "--out", str(out),
                                     "--pii-map", str(pii)], env=env)
            if code != 0:
                problems.append("redact %s exit %d: %s" % (n, code, err[-300:]))
                continue
            red_outs.append(sha256_file(out))
            blocks = guard_blocks(stdout)
            if len(blocks) != 1 or not guard_ok(
                    blocks[0], SOURCE, out,
                    "redact_export:atomic_xlsxwriter(temp+os.replace)", source_hash):
                problems.append("redact write-guard block wrong: %r" % blocks)
        if len(red_outs) == 2 and red_outs[0] != red_outs[1]:
            problems.append("redact output not byte-identical")
        # snapshot_workbook: two fresh archives -> identical snapshot bytes + entry
        manifest_entries = []
        snaps = []
        for n in ("a1", "a2"):
            archive = t / ("ZZ-Test-arch-%s" % n)
            code, stdout, err = run([str(SCRIPTS / "snapshot_workbook.py"),
                                     str(SOURCE), "--archive", str(archive)], env=env)
            if code != 0:
                problems.append("snapshot %s exit %d: %s" % (n, code, err[-300:]))
                continue
            blocks = guard_blocks(stdout)
            if len(blocks) != 2:
                problems.append("snapshot guard count %d != 2" % len(blocks))
            else:
                manifest = archive / "manifest.jsonl"
                expected_snap = (t / ("ZZ-Test-arch-%s" % n)
                                 / date.today().isoformat()
                                 / snapshot_name(SOURCE, source_hash))
                if not guard_ok(blocks[0], SOURCE, expected_snap,
                                "snapshot_workbook:atomic_copy(temp+os.replace)",
                                source_hash):
                    problems.append("snapshot copy guard wrong: %r" % blocks[0])
                if "operation=snapshot_workbook:atomic_manifest_append(temp+os.replace)" not in blocks[1]:
                    problems.append("snapshot manifest guard wrong: %r" % blocks[1])
                entry = json.loads(manifest.read_text(encoding="utf-8").strip())
                manifest_entries.append({k: v for k, v in entry.items() if k != "path"})
                snap = Path(entry["path"])
                snaps.append(sha256_file(snap))
        if len(snaps) == 2 and (snaps[0] != snaps[1] or snaps[0] != source_hash):
            problems.append("snapshot bytes not identical / not source copy")
        if len(manifest_entries) == 2 and manifest_entries[0] != manifest_entries[1]:
            problems.append("snapshot manifest metadata not identical")
    row("check_idempotency_and_write_guard_report", not problems,
        "\n".join(problems))


def check_hash_assertion_integration():
    """Post-work hash assertion must fail loudly in all three writing scripts."""
    problems = []
    import common as _common
    import snapshot_workbook as _snapshot
    import derive_refresh
    import redact_export
    import snapshot_workbook

    real_sha = _common.sha256_file
    source_hash = real_sha(SOURCE)
    cases = [
        ("derive_refresh", derive_refresh.derive),
        ("redact_export", redact_export.redact),
        ("snapshot_workbook", snapshot_workbook.snapshot),
    ]
    with tempfile.TemporaryDirectory() as t:
        t = Path(t)
        spec, pii = write_spec(t)
        os.environ["EXCEL_REDACT_SALT"] = "ZZ-Test-salt"
        # Count sha256_file calls in a clean run, then poison the final call
        # (the post-work assertion) and confirm loud SafetyRefusal.
        for name, fn in cases:
            calls = [0]

            def counting_sha(path):
                calls[0] += 1
                return real_sha(path)

            out = t / ("ZZ-Test-%s.xlsx" % name)
            clean_args = {
                "derive_refresh": (SOURCE, spec, out),
                "redact_export": (SOURCE, out, pii, "absorbed-sheets.json"),
                "snapshot_workbook": (SOURCE, t / ("ZZ-Test-arch-%s" % name),
                                      "absorbed-sheets.json"),
            }[name]
            _common.sha256_file = counting_sha
            try:
                fn(*clean_args)
            finally:
                _common.sha256_file = real_sha
            total = calls[0]

            seen = [0]

            def poison_last_sha(path):
                seen[0] += 1
                if seen[0] >= total:
                    return "0" * 64  # simulate a changed source at the assertion
                return real_sha(path)

            out2 = t / ("ZZ-Test-%s-poison.xlsx" % name)
            poison_args = {
                "derive_refresh": (SOURCE, spec, out2),
                "redact_export": (SOURCE, out2, pii, "absorbed-sheets.json"),
                "snapshot_workbook": (SOURCE,
                                      t / ("ZZ-Test-arch-%s-poison" % name),
                                      "absorbed-sheets.json"),
            }[name]
            _common.sha256_file = poison_last_sha
            try:
                fn(*poison_args)
                problems.append("%s did not fail on source-hash mismatch" % name)
            except SafetyRefusal as exc:
                if "source hash changed during work" not in str(exc):
                    problems.append("%s hash assertion not loud: %s" % (name, exc))
            finally:
                _common.sha256_file = real_sha
            if real_sha(SOURCE) != source_hash:
                problems.append("%s touched the source" % name)
    row("check_hash_assertion_after_work", not problems, "\n".join(problems))


def main():
    check_guard_unit()
    check_dry_run()
    check_idempotency()
    check_hash_assertion_integration()
    print("")
    if FAILURES:
        print("checks_mutation_gate: FAIL %s" % ", ".join(FAILURES))
        return 1
    print("checks_mutation_gate: PASS")
    return 0


if __name__ == "__main__":
    sys.exit(main())
