"""smart-functions — the excel smart-tool core scripts and shared safety core.

Package marker: scripts run as `python smart-functions/<script>.py`, so
sys.path[0] is smart-functions/ and every script inherits the safety core
via `from common import ...` (composition doctrine: the gates survive every
composition because they live in common.py). No hyphen-package imports.
"""
