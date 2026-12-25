"""feature-factory resolver for the excel/ smart-tool repo.

Reads FACTORY_INPUT (env). Recognizes references to the excel-v1 build and
emits the canonical ISSUE_PAYLOAD JSON on stdout. Empty stdout = input not
recognized (the factory treats it as such). Never prints credentials or
client data. Operator-owned privileged file: factory runs never modify it.
"""
import json
import os
import sys

RUN_ID = "excel-v1"
TITLE = "excel/ smart-tool v1 core"
SPEC = "C:/Users/User/audax/wiki/documents/specs/S9-excel-smart-tool-v1.md"
BODY = (
    "Build the excel/ smart-tool directory v1 per spec S9: directory skeleton "
    "+ absorbed-sheets.json extended schema, the ten core smart-functions "
    "scripts, synthetic fixtures, and tests/run_checks.py green. The safety "
    "rules in AGENTS.md are absolute (originals sacred, formula-heavy "
    "read-only first, macros never executed, POPIA). Spec: " + SPEC
)


def main() -> int:
    raw = os.environ.get("FACTORY_INPUT", "")
    text = (raw or "").strip().lower()
    if "excel" in text or RUN_ID in text:
        sys.stdout.write(json.dumps({"run_id": RUN_ID, "title": TITLE, "body": BODY}))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
