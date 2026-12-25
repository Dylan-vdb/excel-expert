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
"""
import argparse
import csv as _csv
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import SafetyRefusal, classify_format, open_csv, open_readonly  # noqa: E402

BASELINE_VERSION = 1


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


def live_headers(path, sheet):
    path = Path(path)
    token = classify_format(path)
    if token == "csv":
        handle, reader = open_csv(path)
        try:
            for row in reader:
                return [str(cell) if cell is not None else "" for cell in row]
        finally:
            handle.close()
        return []
    workbook = open_readonly(path)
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
    lines = []
    renamed = []
    paired = set()

    for i in range(min(len(baseline), len(live))):
        b, l = baseline[i], live[i]
        if b == l:
            continue
        if l not in baseline and b not in live and _rename_like(b, l):
            renamed.append((b, l, i + 1))
            paired.add((b, i + 1))
            paired.add((l, i + 1))

    removed = []
    for i, b in enumerate(baseline):
        if b in live or (b, i + 1) in paired:
            continue
        removed.append((b, i + 1))
    added = []
    for j, l in enumerate(live):
        if l in baseline or (l, j + 1) in paired:
            continue
        added.append((l, j + 1))

    shifted = []
    for name in baseline:
        if name not in live:
            continue
        bi = baseline.index(name)
        li = live.index(name)
        if bi != li:
            shifted.append((name, bi + 1, li + 1))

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


def main(argv=None):
    parser = argparse.ArgumentParser(prog="diff_headers_schema")
    parser.add_argument("workbook", help="live workbook (.xslx/.csv)")
    parser.add_argument("baseline", help="baseline.json (schema v1)")
    parser.add_argument("--strict", action="store_true",
                        help="exit 2 on any diff (pipeline use)")
    args = parser.parse_args(argv)
    try:
        baseline = load_baseline(args.baseline)
        live = live_headers(args.workbook, baseline["sheet"])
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


if __name__ == "__main__":
    raise SystemExit(main())
