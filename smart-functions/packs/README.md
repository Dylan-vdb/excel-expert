# packs/ — the vertical plug-in seam

No packs ship in v1. This directory is the **seam doc only**: the interface
industry depth (accounting / logistics / e-commerce) plugs into later, never
core code. `smart-functions/manifest.json` holds the locked pack seam fields
verbatim: `id`, `version`, `priority`, `header_hints`, `keyword_hints`,
`conflicts`, `core_min_version`.

## Coexistence rules (locked, adopted Gemini round)

- **Packs may never override core safety.** The originals-sacred write guard,
  the formula-density read-only gate and the POPIA rules live in
  `smart-functions/common.py` and are inherited by every script; a pack can
  add rules beside them, never bypass or weaken them.
- **Explicit activation** (`ACTIVE_PACKS=accounting,retail`), never silent.
- **Namespaced rule ids** (`acct.vat_math`, `retail.sku_dupe`) via
  `register_rules()`; additive-by-default.
- **Collisions surface as ambiguous-match warnings, never silent overwrites.**
  Auto-detection is driven by the manifest `header_hints` / `keyword_hints`;
  a collision warns instead of overwriting.

Vertical rules (VAT arithmetic and friends) are pack territory and never
belong in `validate_core.py`.
