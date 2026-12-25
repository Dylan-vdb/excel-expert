# AGENTS.md — house rules for agents in this repo

**Repo:** `excel/` — the Excel smart-tool directory on the Audax portable
node (`D:\Hermes-Audax\data\excel`), its own nested git repo (the node repo
gitignores it). **Owner/gates:** Dylan. **PM:** Hermes default profile
(authors specs, reviews every PR, merges). **Workforce:** Prime Agent via
feature-factory. PRs target `main`.

## What a smart tool is (the keystone pattern)

Every tool a human uses gets a directory on the node, available to their
agent. Existing tool surfaces — Excel itself, CLIs, export files — stay
authoritative; this directory holds the **last mile of customization**
between those surfaces and this unique human: smart functions, templates,
config, state. The spreadsheet stays theirs; **you are the app that works
with their spreadsheet.** Chat is the interface. Uniqueness lives here as
editable files — if a customization can't be shown to the user as a file
they could read or edit, it's in the wrong place. A smart tool is born
attached to a skill that tells the agent how to work the directory.

## Smart functions (the code doctrine)

Scripts in `smart-functions/` are ordinary Python the agent runs and edits:

- **Deterministic code owns every write and every gate.** LLM reasoning sits
  ABOVE the functions (choosing, composing, interpreting) — never inside the
  write path. A function either runs deterministically or does not run.
- **Typed I/O, per-field confidence.** Where classification appears (later,
  in packs), every field carries its confidence; low confidence quarantines,
  never guesses.
- **Citation receipts.** Every answer names exact provenance — tab, cell,
  row range. "The total is 12 500,00" is not an answer;
  "Income Statement!C7 = 12 500,00" is.
- **Composition:** functions call functions; the safety gates survive every
  composition because they live in `common.py` and are inherited by import.

## The model spectrum (System 2 → System 1)

Work sits on a spectrum from high-reasoning to fast-mechanical. Push it as
far DOWN as it will go; escalate only on signal.

| Tier | Who | Use for |
|---|---|---|
| **System 2 — frontier reasoning** | frontier loop via the wiki (Gemini consults); PM session model (glm-5.3-flash) | design, ambiguity, schema decisions, PR-review judgment — anything with no routine answer |
| **Orchestration** | session model | planning slices, composing functions, interpreting results, writing specs |
| **System 1 — fast mechanical** | sub-agent tier (tencent/hy4-flash:floor), ScaleDown extraction | bulk extraction, formatting, mechanical multi-file work, first-pass votes |

Tier zero is deterministic Python — below every model. If a check can be
`tests/run_checks.py`, it must never be a model's opinion. Escalate UP only
on contradiction, ambiguity, repeated failure, or a gate the rules reserve
for the owner.

## Absolute safety rules

- **Originals are sacred.** Edit only what is asked, with openpyxl, after
  testing what survives a round-trip. New files: XlsxWriter. Derived views
  land in fresh copies, never the source. The `common.py` write guard is
  inherited by every script — never bypass it.
- **Formula-heavy = read-only first.** `formula_density > 0` gates to
  read-only by default (tunable later). openpyxl re-save silently drops
  sparklines, text boxes, Excel-2010 data-bar fills, and images.
- **Macros are never executed.** `.xlsm`/`.xlsb` are inventoried
  metadata-only; no code path runs user VBA.
- **Copy-then-work** on live-synced, shared or locked files (`lock_state`).
- **POPIA / no client data.** Client-identifiable content never enters git,
  chat, or logs. `state/` and `archive/` are gitignored by design. Fixtures
  are synthetic (`ZZ-Test` prefix, obviously fake). If a real name shows up
  in real data, it is in the wrong place — stop and say so.
- **ZA locale traps are quarantined, not guessed:** NBSP thousands
  (`12 500,00`), `R` prefixes, DD/MM-vs-MM/DD ambiguity → quarantine table.

## Repo contract

- Layout: `README.md` · `absorbed-sheets.json` (index — tracked, metadata
  only) · `config/` · `templates/` · `smart-functions/` (+ `manifest.json`
  pack seam, `packs/`) · `xl.py` (the CLI) · `tasks/` (factory task queue) ·
  `tools/resolve_task.py` (resolver) · `tests/` · `state/` (ignored) ·
  `archive/` (ignored). Origin: github.com/Dylan-vdb/excel-expert (public).
- Branches `agent/<slug>`; PRs target `main`; PR body = what changed +
  verification evidence (real output). No force-push or history rewrite on
  `main`.
- **Verify, then claim:** `python tests/run_checks.py` green before any PR;
  the PM re-runs it for real at review. Plus `git diff --check`.
- feature-factory: `.factory.json`, `tools/resolve_task.py` and `tasks/` are
  operator-owned privileged paths — a run never modifies them. Run state
  (`.factory/`, `.factory-sandboxes/`) stays gitignored.
- Protected writes elsewhere on the node (Dylan's explicit approval only):
  any profile's `SOUL.md`, node `data/config.yaml`, `data/.env`.

## Domain gotchas (bake these in — don't rediscover them)

- `date1904` epoch: legacy Mac sheets shift dates ~4 years — normalize to
  ISO on ingest.
- Stale pivot caches: flag pivot sheets `cache_only`; extract from source
  tables; warn on mismatch.
- Broken external links: log unresolved; never silently substitute 0.
- Expected real-world shapes: totals embedded mid-table, manual subtotals
  inside data ranges, merged header rows, "Paste TB / Paste Bank" raw tabs,
  "do not delete" helper columns — header detection must survive them.

## References

- Design: workspace wiki `concepts/excel-smart-tool.md` (§7 = the adopted
  Gemini round), `concepts/smart-tool-directories.md` (the keystone pattern),
  `concepts/excel-python-stack.md`, `comparisons/openpyxl-vs-xlsxwriter.md`.
- Build spec: `C:\Users\User\audax\wiki\documents\specs\S9-excel-smart-tool-v1.md`.
- PM workflow + PR review checklist: workspace `documents/specs/S6-prime-agent-pm-workflow.md`.
