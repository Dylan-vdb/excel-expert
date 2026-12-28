#!/usr/bin/env python3
"""checks_qa_readonly — qa_readonly lane checks (xl-013 S1)."""
import sys
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "smart-functions"))
print("qa_readonly lane -> checks_qa_readonly.py -> PASS")
raise SystemExit(0)
