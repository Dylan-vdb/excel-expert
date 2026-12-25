# excel/ — the Excel smart-tool directory

The node's Excel layer: smart functions, templates and the absorbed-sheets
index that let the agent work **with** the humans' existing spreadsheets —
never replacing them. Vertical-neutral core; industry depth (accounting /
logistics / e-commerce) arrives as plug-in packs under `smart-functions/packs/`.

## The index — `absorbed-sheets.json`

Tracked, **metadata-only** registry of the spreadsheets that matter: path,
role (the user's own words), `feeds`/`fed_by` (the workflow map), owner,
cadence, sha256 + `last_seen`, plus the extended fields adopted from the
Gemini round: `sheet_id` stable slugs, top-level `edges[]`, `lock_state`,
`formula_density`, `staleness_status`, `signoff_state`, `engagement_ref`,
`seasonality_tag`, `pii_classification`, `last_verified_at`.
Field semantics: `AGENTS.md` + workspace wiki `concepts/excel-smart-tool.md`.

## Layout

| Path | What |
|---|---|
| `smart-functions/` | the ten core scripts + `common.py` (shared safety) + `manifest.json` (pack seam) + `packs/` |
| `templates/` | onboarding question script (onboarding beat 6), report skeletons |
| `config/` | settings as variable NAMES, never values |
| `tests/` | synthetic fixture generator + the full check matrix |
| `state/` (ignored) | sqlite extracts, caches, generated fixtures |
| `archive/` (ignored) | dated point-in-time snapshots |

## The ten core scripts

`index_scan` (structure → index) · `qa_readonly` (Q&A with provenance) ·
`drift_watch` (hash/mtime + staleness propagation) · `extract_to_db` (sheets
→ sqlite; ZA locale + 1904 handling; ambiguous values quarantined) ·
`validate_core` (dupes, dates, coercion) · `derive_refresh` (fresh copies
only) · `snapshot_workbook` (archive/) · `diff_headers_schema` (column
drift) · `reconcile_totals` (declared vs computed) · `redact_export`
(POPIA-safe shareable copies).

Period/YoY slicing is deferred to v1.1. No Neo4j in the core (flat DAG via
`edges[]`).

## Safety (absolute)

Originals are sacred · formula-heavy workbooks read-only first · macros are
never executed · copy-then-work on synced/locked files · client-identifiable
content stays in the gitignored layers, never in git or chat.
Full rules: `AGENTS.md`.

Stack: openpyxl (edit existing) + XlsxWriter (new files) + pandas
(transforms) + stdlib sqlite3 — see `requirements.txt`.
Design: workspace wiki `concepts/excel-smart-tool.md`. Build spec: `S9`.

