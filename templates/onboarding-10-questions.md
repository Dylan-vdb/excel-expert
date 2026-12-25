# Onboarding — the ten questions (criticality-first)

Ask in this order. The first question decides priority; the per-sheet block
(Q2-Q5) repeats for every spreadsheet that survives Q1. Answers are the
user's own words; the index stores `role` verbatim.

## Q1 — Would-hurt-most (first, always)

> Which spreadsheets would hurt most if they vanished before Friday?

List them in that order. Everything below starts from that list.

## Q2-Q5 — Per sheet (repeat for each spreadsheet on the list)

**Q2 — What is it?** One line in your own words (`role`: stored verbatim).

**Q3 — Who touches it?** Who owns it, who else opens it (`owner`).

**Q4 — How often?** The cadence you actually work it — e.g. "monthly, first
week" (`touch_cadence`).

**Q5 — What depends on it?** The workflow map: what feeds this sheet, and
what this sheet feeds downstream (`fed_by` / `feeds`). In and out edges both
ways — renames never break edges because join keys are stable slugs.

## Q6 — Raw vs formulas calibration

Where are the real numbers typed raw, and where do formulas compute them?
A sheet whose cells are mostly formulas gates read-only by default
(`formula_density > 0`); say which sheets must stay editable anyway and
why — the gate is tunable later, not today.

## Q7 — Seasonality

Does this sheet swing with a cycle — bimonthly VAT, peak Q4, year-end close?
Name the tag in your own words (`seasonality_tag`).

## Q8 — PII mapping

Which sheets (and which columns) carry client-identifiable data? Classify
`none` / `low` / `popia_restricted` per sheet (`pii_classification`).
`popia_restricted` columns are dropped from shareable copies; identifiers are
hashed with `EXCEL_REDACT_SALT` — never names in logs.

## Q9 — Sign-off

Who confirms a finalized version, and what state protects it — draft,
reviewed, locked_period, filed (`signoff_state`)? A sighting is not a
sign-off: `last_seen` records when we saw the file; `last_verified_at` is
human-confirmed reconciliation, asked separately.

## Q10 — The don't-move-silently drift contract

Files move, get renamed, get re-platformed. Confirm: nothing moves silently.
Before you rename, relocate or re-export a sheet on this list, say so here
first — the drift watch re-hashes every index entry and reports
unchanged / changed / moved / missing instead of guessing. Changed or moved
upstream marks everything reachable downstream `stale_upstream` until you
confirm.
