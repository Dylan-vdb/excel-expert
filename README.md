# excel-expert — the Excel smart tool

Two faces, one repo:

- **The smart-tool directory** (lives as `excel/` on the Audax node): the
  absorbed-sheets index, ten core smart functions, templates and config that
  let the agent work **with** a human's existing spreadsheets — never
  replacing them. Vertical-neutral core; industry depth (accounting /
  logistics / e-commerce) arrives as plug-in packs under
  `smart-functions/packs/`.
- **`xl` — the progressively smarter Excel CLI** (v0: deterministic proxy
  over openpyxl/pandas). Factory runs add or upgrade one command at a time.

## Doctrine

- **Deterministic code owns every write and every gate.** v0 commands are
  pure wrappers over the Python Excel stack — they read real workbooks and
  never guess. Smart (scoped-LLM) commands arrive later behind the same
  verify gate: **LLM proposes, code verifies.**
- **Originals are sacred.** Formula-heavy workbooks are read-only first
  (`formula_density > 0` gates to read-only by default). Macros are never
  executed; `.xlsm`/`.xlsb` are inventoried metadata-only. Copy-then-work on
  synced/locked files.
- **POPIA:** client-identifiable content never enters git or chat. `state/`
  and `archive/` are gitignored by design; fixtures are synthetic
  (`ZZ-Test` prefix).
- Every answer carries **citation receipts** — exact `Sheet!A1` provenance.

## Layout

| Path | What |
|---|---|
| `xl.py` | the Excel expert CLI (v0) |
| `smart-functions/` | the ten core scripts + `common.py` (shared safety) + `manifest.json` (pack seam) + `packs/` |
| `absorbed-sheets.json` | the index — tracked, metadata-only (schema: S9) |
| `templates/` | onboarding question script (beat 6), report skeletons |
| `config/` | settings as variable NAMES, never values |
| `tests/` | pytest suite (xl) + the smart-function check matrix (`run_checks.py`) |
| `tasks/` | feature queue — one file per factory run id |
| `tools/` | `resolve_task.py` — factory resolver (task id → run payload) |
| `state/` (ignored) | sqlite extracts, caches, generated fixtures |
| `archive/` (ignored) | dated point-in-time snapshots |

## The index — `absorbed-sheets.json`

Tracked, **metadata-only** registry of the spreadsheets that matter: path,
role (the user's own words), `feeds`/`fed_by` (the workflow map), owner,
cadence, sha256 + `last_seen`, plus the extended fields adopted from the
Gemini round: `sheet_id` stable slugs, `lock_state`, `formula_density`,
`staleness_status`, `signoff_state`, `engagement_ref`, `seasonality_tag`,
`pii_classification`, `last_verified_at`. Field semantics: S9 + `AGENTS.md`.

## The ten core scripts

`index_scan` (structure → index) · `qa_readonly` (Q&A with provenance) ·
`drift_watch` (hash/mtime + staleness propagation) · `extract_to_db` (sheets
→ sqlite; ZA locale + 1904 handling; ambiguous values quarantined) ·
`validate_core` (dupes, dates, coercion) · `derive_refresh` (fresh copies
only) · `snapshot_workbook` (archive/) · `diff_headers_schema` (column
drift) · `reconcile_totals` (declared vs computed) · `redact_export`
(POPIA-safe shareable copies). Period/YoY slicing deferred to v1.1; no Neo4j
in the core (flat DAG via `edges[]`).

## Running a feature

Tasks enter via the queue: `tasks/<id>.md` (first heading = title). The
resolver turns a task id into the factory run payload.

Interactive: `/skill:feature --autonomous <task-id>` in a Prime session.

Unattended (starts its own Prime daemon on a fresh socket):

```sh
GH_TOKEN=... FACTORY_PUBLISHING_IDENTITY=Dylan-vdb \
  node <adapter>/bin/launch.js --cwd <this-repo> \
  --skill <adapter>/skills/feature/SKILL.md -- --autonomous <task-id>
```

Stop a run with the `stop` command the launcher prints.

PRs open as **drafts** against `main`; the PM reviews (full diff + verify
re-run), then marks ready and merges. House rules: `AGENTS.md`.

## The evolution loop (usage is the refinery)

This tool is not a finished artifact — it is **live agent tooling**. Our
agents (audrey, audax, the fleet) run these functions on real Excel work;
**the using is where the code gets refined, hardened and extended**:

1. **Reach for the smart functions first** — they are the safe, proven path.
2. **When a function falls short on real data** — a value quarantined too
   eagerly, a layout mis-detected, a command `xl.py` should have had —
   **file a task**: `tasks/xl-00N.md`, one file, one concrete behavior
   change. Any agent can draft one; the PM curates the queue.
3. **A feature-factory run builds it** behind the same verify gate; the PM
   reviews; the safety invariants are non-negotiable at merge.
4. **Real-world failure modes harden everyone's tool**: OneDrive
   `lock_state`, pivot caches, hostile layouts, ZA locale edges — every fix
   landed here protects every user of every workbook after.

No forking around the functions: if the tool is wrong, the task queue is the
fix. One hardened core beats N private workarounds.

## Verify

`python tests/run_checks.py` — generates synthetic fixtures, runs the
smart-function matrix, and runs the xl pytest suite. Green before any PR;
the PM re-runs it for real at review.

Stack: openpyxl (edit existing) + XlsxWriter (new files) + pandas
(transforms) + stdlib sqlite3 — see `requirements.txt`.
Design: workspace wiki `concepts/excel-smart-tool.md` (§7 Gemini round).
Build spec: `S9`. Owner: Dylan · PM: Hermes default profile · Workforce:
Prime Agent via feature-factory.
