#!/usr/bin/env python3
"""diff_headers_schema — header drift report against a prior scan/extract baseline.

Contract 8: `python smart-functions/diff_headers_schema.py <workbook>
<baseline.json> [--strict]`. The live workbook's header row for the baseline's
sheet is compared with the baseline headers; the report names added, removed,
renamed and shifted columns with position + name. Exit 0 always; `--strict`
exits 2 on any diff (pipeline use). Baseline JSON schema v1
{"version":1,"source","sheet","headers"} as documented in
tests/make_fixtures.py; an invalid baseline refuses non-zero (fails closed,
never a silent empty report).

Copy-then-work (AGENTS.md:64): a source whose index `lock_state` is locked or
cloud_sync is copied to scratch before the csv read or the read-only open; the
original is never the direct open target, and an unreadable index fails closed.
"""
import argparse
import csv as _csv
import json
import re
import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    IndexValidationError, SafetyRefusal, classify_format, load_index,
    open_csv, open_readonly,
)

BASELINE_VERSION = 1


def lock_states(source, index):
    wanted = str(Path(source).resolve())
    return [sheet.get("lock_state")
            for sheet in index.get("sheets") or []
            if sheet.get("path") == wanted]


def copy_then_work(source, index):
    source = Path(source)
    states = lock_states(source, index)
    if not any(state in ("locked", "cloud_sync") for state in states):
        return source, None
    scratch_dir = Path(tempfile.mkdtemp(prefix="copy-then-work-"))
    scratch = scratch_dir / source.name
    try:
        shutil.copyfile(str(source), str(scratch))
    except OSError as exc:
        shutil.rmtree(scratch_dir, ignore_errors=True)
        raise SafetyRefusal("copy-then-work failed for %s (%s)" % (source, exc))
    return scratch, scratch_dir


def load_index_or_refuse(path):
    try:
        return load_index(path)
    except IndexValidationError as exc:
        raise SafetyRefusal("index unreadable: %s (%s)" % (path, exc))


def load_baseline(path):
    path = Path(path)
    try:
        raw = path.read_text(encoding="utf-8")
    except OSError as exc:
        raise SafetyRefusal("baseline unreadable: %s (%s)" % (path, exc))
    try:
        data = json.loads(raw)
    except ValueError as exc:
        raise SafetyRefusal("baseline is not valid JSON: %s (%s)" % (path, exc))
    if not isinstance(data, dict):
        raise SafetyRefusal("baseline must be an object")
    if data.get("version") != BASELINE_VERSION:
        raise SafetyRefusal("baseline must be version %d" % BASELINE_VERSION)
    for field in ("source", "sheet"):
        if not isinstance(data.get(field), str) or not data[field].strip():
            raise SafetyRefusal("baseline %s must be a non-empty string" % field)
    headers = data.get("headers")
    if not isinstance(headers, list) or not all(
            isinstance(h, str) for h in headers):
        raise SafetyRefusal("baseline headers must be a list of strings")
    return data


def live_headers(path, sheet, index_path="absorbed-sheets.json"):
    path = Path(path)
    index = load_index_or_refuse(index_path)
    work, scratch = copy_then_work(path, index)
    try:
        try:
            token = classify_format(work)
        except SafetyRefusal as exc:
            raise SafetyRefusal(str(exc).replace(str(work), str(path)))
        if token == "csv":
            handle, reader = open_csv(work)
            try:
                for row in reader:
                    return [str(cell) if cell is not None else "" for cell in row]
            finally:
                handle.close()
            return []
        try:
            workbook = open_readonly(work)
        except SafetyRefusal as exc:
            raise SafetyRefusal(str(exc).replace(str(work), str(path)))
        try:
            if sheet not in workbook.sheetnames:
                raise SafetyRefusal("workbook has no sheet %r (have: %s)"
                                    % (sheet, ", ".join(workbook.sheetnames)))
            ws = workbook[sheet]
            for row in ws.iter_rows(min_row=1, max_row=1):
                return ["" if cell.value is None else str(cell.value) for cell in row]
            return []
        finally:
            workbook.close()
    finally:
        if scratch is not None:
            shutil.rmtree(scratch, ignore_errors=True)


def _rename_like(baseline_name, live_name):
    """Positional same-column rename heuristic: shared token or same first letter.

    A baseline name absent from the live headers replaced at its own position
    by a live name absent from the baseline reads as a rename when the names
    stay recognisably the same column (shared word token, or same first
    letter); otherwise the report keeps them as removed + added instead of
    guessing a rename.
    """
    b_tokens = {t for t in re.split(r"[^a-z0-9]+", baseline_name.lower()) if t}
    l_tokens = {t for t in re.split(r"[^a-z0-9]+", live_name.lower()) if t}
    if b_tokens & l_tokens:
        return True
    return baseline_name[:1].lower() == live_name[:1].lower()


def diff_headers(baseline_headers, live):
    baseline = list(baseline_headers)
    live = list(live)
    lines = []
    renamed = []
    # name-first matching: a column present in both is matched by name
    common = [n for n in baseline if n in live]
    removed = []
    for i, b in enumerate(baseline):
        if b in common:
            continue
        removed.append((b, i + 1))
    added = []
    for j, l in enumerate(live):
        if l in common:
            continue
        added.append((l, j + 1))

    shifted = []
    for name in common:
        bi = baseline.index(name)
        li = live.index(name)
        if bi != li:
            shifted.append((name, bi + 1, li + 1))

    # positional rename heuristic for columns that are genuinely added+removed
    # but recognisably the same column (kept as a secondary pass)
    removed_names = [r[0] for r in removed]
    added_names = [a[0] for a in added]
    paired_removed = set()
    paired_added = set()
    for i, b in enumerate(removed_names):
        for j, l in enumerate(added_names):
            if j in paired_added:
                continue
            # position proximity: try same index in removed/added order
            if _rename_like(b, l):
                # find original positions
                bpos = removed[i][1]
                lpos = added[j][1]
                renamed.append((b, l, bpos))
                paired_removed.add(i)
                paired_added.add(j)
                break
    # drop paired from removed/added
    removed = [r for idx, r in enumerate(removed) if idx not in paired_removed]
    added = [a for idx, a in enumerate(added) if idx not in paired_added]

    for b, l, pos in renamed:
        lines.append("renamed: col %d %r -> %r" % (pos, b, l))
    for b, pos in removed:
        lines.append("removed: col %d %r" % (pos, b))
    for l, pos in added:
        lines.append("added: col %d %r" % (pos, l))
    for name, bi, li in shifted:
        lines.append("shifted: %r col %d -> %d" % (name, bi, li))
    summary = ("headers: %d baseline, %d live; %d renamed, %d removed, %d added, %d shifted"
               % (len(baseline), len(live), len(renamed), len(removed), len(added), len(shifted)))
    diffs = renamed or removed or added or shifted
    return lines, summary, diffs


def run(args):
    try:
        baseline = load_baseline(args.baseline)
        live = live_headers(args.workbook, baseline["sheet"], args.index)
    except SafetyRefusal as exc:
        print("diff refused: %s" % exc, file=sys.stderr)
        return 1
    lines, summary, diffs = diff_headers(baseline["headers"], live)
    print("sheet %s baseline=%r" % (baseline["sheet"], baseline["source"]))
    for line in lines:
        print(line)
    print(summary)
    if diffs and args.strict:
        return 2
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(prog="diff_headers_schema")
    parser.add_argument("workbook", help="live workbook (.xlsx/.csv)")
    parser.add_argument("baseline", help="baseline.json (schema v1)")
    parser.add_argument("--strict", action="store_true",
                        help="exit 2 on any diff (pipeline use)")
    parser.add_argument("--index", default="absorbed-sheets.json",
                        help="index path for lock_state (default: absorbed-sheets.json)")
    parser.set_defaults(fn=run)
    args = parser.parse_args(argv)
    raise SystemExit(args.fn(args))


if __name__ == "__main__":
    main()
