#!/usr/bin/env python3
"""feature-factory resolver: FACTORY_INPUT (task id) -> ISSUE_PAYLOAD JSON.

Reads tasks/<id>.md from the operator repo. Empty output + exit 0 = input not
recognized. The id regex mirrors the factory's run_id grammar; traversal-safe.
"""
import json
import os
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
RUN_ID_RE = re.compile(r"^[a-z0-9](?:[a-z0-9._-]*[a-z0-9])?$")


def main():
    request = (os.environ.get("FACTORY_INPUT") or "").strip()
    if not RUN_ID_RE.match(request) or ".." in request:
        return
    task_file = ROOT / "tasks" / f"{request}.md"
    if not task_file.is_file():
        return
    text = task_file.read_text(encoding="utf-8")
    lines = [ln for ln in text.splitlines() if ln.strip()]
    title = lines[0].lstrip("#").strip() if lines else request
    print(json.dumps({"run_id": request, "title": title, "body": text}))


if __name__ == "__main__":
    main()
