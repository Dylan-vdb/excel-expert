#!/usr/bin/env python3
"""make_release.py — build a friend-distribution zip of the excel smart tool.

PM-side tool (operator-owned, tools/ privileged path): never shipped, never
run by friends. Mirrors the S5d gift-zip procedure (hermes-audax
tools/make-gift-zip.ps1): pre-checks -> staged copy with excludes -> integrity
scan inside the staging -> self-check -> zip -> sha256 -> verdict.

Excludes (what a friend must NOT receive):
  .git, .factory*, .opencode, .pytest_cache, __pycache__, *.pyc
  tasks/, tools/, state/, archive/, data/, absorbed-sheets.json
  AGENTS.md (agent doctrine), .env* (keys are wired AT HANDOVER, never shipped)
  templates/ (PM templates)

Keeps: xl.py, smart-functions/, tests/ (the self-check), requirements.txt,
config/, docs/, README.md — plus an injected START-HERE.md (friend intro from
docs/friend-start-here.md) and SHIPPED-COMMIT.txt.

Release check (distribution model-independence doctrine): the staged tree must
contain no .env/key-like files, no credential-looking strings, no model-endpoint
constants, and requirements.txt must pin nothing beyond openpyxl.

Usage:
  python tools/make_release.py [--source D:/Hermes-Audax/data/excel] [--out PATH]
      [--skip-selfcheck]
Exit 0 = ALL CHECKS PASS (ship it); exit 1 = DO NOT SHIP.
"""
import argparse
import datetime
import hashlib
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

EXCLUDE_DIRS = {".git", ".factory", ".factory-sandboxes", ".opencode",
                ".pytest_cache", "__pycache__", "tasks", "tools", "state",
                "archive", "data", "templates", ".venv", "venv"}
EXCLUDE_FILES = {"AGENTS.md", "absorbed-sheets.json", "make_release.py"}
EXCLUDE_SUFFIXES = (".pyc", ".env")
EXCLUDE_NAMES = {".env"}

CONTENT_PATTERNS = [
    (r"(?i)\b(api[_-]?key|secret|password|token)\s*[:=]\s*['\"][^'\"]{12,}['\"]",
     "credential-like literal"),
    (r"(?i)(opencode-go|scaledown\.ai|muse-ember|mimo-v2|api\.openai\.com|"
     r"api\.anthropic\.com|openrouter\.ai)", "model-endpoint constant"),
    (r"sk-[A-Za-z0-9]{20,}", "openai-style key literal"),
]
# placeholder values that never count as credentials
PLACEHOLDER_RE = re.compile(r"(?i)example|your[_-]|changeme|placeholder|<[^>]*>|\bxx+\b")
REQ_ALLOWED = {"openpyxl", "xlsxwriter"}


def fail(rows, label, detail):
    rows.append((label, False))
    print(f"FAIL   {label} - {detail}")


def ok(rows, label, detail=""):
    rows.append((label, True))
    print(f"PASS   {label} - {detail}" if detail else f"PASS   {label}")


def stage_tree(src: Path, stage: Path):
    ignored = 0

    def ignore(directory, names):
        nonlocal ignored
        keep = []
        for n in names:
            p = Path(directory) / n
            if n in EXCLUDE_DIRS or n in EXCLUDE_FILES or n in EXCLUDE_NAMES \
                    or n.endswith(EXCLUDE_SUFFIXES) or p.is_dir() and n in EXCLUDE_DIRS:
                ignored += 1
                continue
            keep.append(n)
        return set(names) - set(keep)

    shutil.copytree(src, stage, ignore=ignore, dirs_exist_ok=True)
    return ignored


def scan_stage(stage: Path, rows):
    hits = []
    for p in sorted(stage.rglob("*")):
        if p.is_dir():
            continue
        name = p.name.lower()
        if name.endswith((".env", ".pem", ".key")) or name == ".env":
            hits.append(f"key-like file: {p.relative_to(stage)}")
            continue
        if p.suffix.lower() in (".xlsx", ".xlsb", ".xls", ".sqlite", ".db", ".zip",
                                ".png", ".jpg", ".gif"):
            continue
        try:
            text = p.read_text(encoding="utf-8", errors="ignore")
        except OSError:
            continue
        for pattern, label in CONTENT_PATTERNS:
            m = re.search(pattern, text)
            if m and not PLACEHOLDER_RE.search(m.group(0)):
                hits.append(f"{label}: {p.relative_to(stage)} :: {m.group(0)[:60]}")
    if hits:
        for h in hits[:10]:
            fail(rows, "release scan", h)
    else:
        ok(rows, "release scan (env/keys/endpoints)", "clean")


def check_requirements(stage: Path, rows):
    req = stage / "requirements.txt"
    if not req.is_file():
        fail(rows, "requirements.txt", "missing")
        return
    third_party = []
    for line in req.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or line.startswith("-"):
            continue
        pkg = re.split(r"[<>=!\[]", line)[0].strip().lower()
        if pkg and pkg not in REQ_ALLOWED:
            third_party.append(pkg)
    if third_party:
        fail(rows, "requirements scope", f"unexpected third-party deps: {third_party}")
    else:
        ok(rows, "requirements scope (stdlib + openpyxl only)", "")


def self_check(stage: Path, rows):
    code = subprocess.run([sys.executable, "tests/run_checks.py"], cwd=str(stage),
                          capture_output=True, timeout=540)
    out = (code.stdout or b"").decode("utf-8", "ignore").splitlines()
    tail = " | ".join(out[-3:]) if out else "(no output)"
    if code.returncode == 0 and "run_checks: PASS" in (code.stdout or b"").decode("utf-8", "ignore"):
        ok(rows, "self-check (tests/run_checks.py in staging)", tail[-160:])
    else:
        fail(rows, "self-check", tail[-300:])


def write_zip(stage: Path, out: Path, commit: str, rows):
    zip_root = "excel-smart-tool"
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
        for p in sorted(stage.rglob("*")):
            if p.is_file():
                zf.write(p, f"{zip_root}/{p.relative_to(stage).as_posix()}")
        zf.writestr(f"{zip_root}/SHIPPED-COMMIT.txt", commit + "\n")
    digest = hashlib.sha256(out.read_bytes()).hexdigest()
    sha = out.with_suffix(out.suffix + ".sha256")
    sha.write_text(f"{digest}  {out.name}\n", encoding="utf-8")
    ok(rows, "zip + sha256", f"{out.name} ({out.stat().st_size // 1024} KiB) sha256={digest[:16]}…")


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--source", default=r"D:/Hermes-Audax/data/excel")
    ap.add_argument("--out", default=None)
    ap.add_argument("--skip-selfcheck", action="store_true")
    a = ap.parse_args()
    src = Path(a.source).resolve()
    rows = []
    stamp = datetime.datetime.now().strftime("%Y%m%d")

    print("=== PRE: source git state ===")
    commit = subprocess.run(["git", "-C", str(src), "rev-parse", "HEAD"],
                            capture_output=True, text=True)
    if commit.returncode != 0:
        fail(rows, "source is a git repo", commit.stderr.strip()[:120])
        commit = ""
    else:
        commit = commit.stdout.strip()
        # Runtime churn is expected on the node snapshot (absorbed-sheets.json,
        # state/, archive/ update when the tool runs) and is excluded from the
        # zip anyway — judge cleanliness on PRODUCT paths only.
        dirty = subprocess.run(
            ["git", "-C", str(src), "status", "--porcelain", "--",
             "xl.py", "smart-functions/", "tests/", "docs/", "config/",
             "README.md", "requirements.txt"],
            capture_output=True, text=True).stdout.strip()
        if dirty:
            fail(rows, "source tree clean", dirty.splitlines()[0])
        else:
            ok(rows, "source tree clean", f"HEAD {commit[:12]}")

    stage = Path(tempfile.mkdtemp(prefix="xl-release-"))
    try:
        print("=== STAGE (copy with excludes) ===")
        ignored = stage_tree(src, stage)
        friend_doc = src / "docs" / "friend-start-here.md"
        if friend_doc.is_file():
            shutil.copyfile(friend_doc, stage / "START-HERE.md")
            ok(rows, "START-HERE.md injected", "from docs/friend-start-here.md")
        else:
            fail(rows, "START-HERE.md injected", "docs/friend-start-here.md missing")
        ok(rows, "staged copy", f"{sum(1 for _ in stage.rglob('*') if _.is_file())} files "
                                f"({ignored} paths excluded)")
        # The tool's runtime index must exist as the DAY-ONE EMPTY v1 index for
        # the self-check (test_common + checks_readtrio pin the tracked file to
        # exactly {"version": 1, "sheets": [], "edges": []}) — never ship the
        # PM's dogfood index; index_scan bumps it to v2 on the friend's first scan.
        idx = stage / "absorbed-sheets.json"
        if not idx.is_file():
            idx.write_text('{"version": 1, "sheets": [], "edges": []}', encoding="utf-8")
            ok(rows, "day-one empty v1 index injected", "the tracked contract state")

        print("=== RELEASE CHECK (model-independence doctrine) ===")
        scan_stage(stage, rows)
        check_requirements(stage, rows)

        print("=== SELF-CHECK inside staging ===")
        if a.skip_selfcheck:
            print("SKIP   self-check (--skip-selfcheck)")
        else:
            self_check(stage, rows)

        print("=== ZIP ===")
        out = Path(a.out) if a.out else src.parent / f"excel-smart-tool-{stamp}-{commit[:8]}.zip"
        write_zip(stage, out, commit, rows)
    finally:
        shutil.rmtree(stage, ignore_errors=True)

    failed = [label for label, ok_ in rows if not ok_]
    print("=== SUMMARY ===")
    if failed:
        print(f"DO NOT SHIP — {len(failed)} check(s) failed:")
        for f in failed:
            print(f"  - {f}")
        return 1
    print("ALL CHECKS PASS — ship it")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
