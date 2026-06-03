---
name: audit-export
description: Generate a consolidated REPLICATE.md reproducibility document from a completed reserving-analysis project folder. Use after `/reserving-analysis` finishes when a single audit-trail document is needed (e.g., for compliance review or handoff to a non-AI reviewer). Reads only — does not modify analysis outputs.
---

# Audit Export

Synthesizes a single `REPLICATE.md` reproducibility document by scanning a completed reserving-analysis project folder. The TeamAnalyst workflow no longer maintains REPLICATE.md inline at every step (the project's `scripts/`, `selections/`, `processed-data/`, and `ultimates/` directories already are the audit trail). This skill produces a consolidated doc when one is needed.

## At session start

1. Ask the user for the path to the completed analysis project folder.
2. Confirm the folder contains at least: `REPORT.md`, `scripts/`, `selections/`, `processed-data/`, and `ultimates/`. If any are missing, tell the user the folder doesn't look like a completed TeamAnalyst run and stop.
3. Read `REPORT.md` to extract: analysis name, valuation date, analyst, scope (segment/LOB, AY range, basis), and version history.
4. Inspect each directory to inventory:
   - `raw-data/` — input file names, sizes, modified dates
   - `scripts/` — every numbered script present
   - `selections/` — every workbook, JSON file (rules-based, open-ended, prior), and context markdown
   - `processed-data/` — generated intermediates
   - `ultimates/` — projected-ultimates parquet and any other outputs

## Output

Write `REPLICATE.md` to the project folder root with this structure:

```markdown
# Reproducibility Log — [Analysis Name]

**Valuation Date:** [from REPORT.md]
**Analyst:** [from REPORT.md]
**Generated:** [today, by /audit-export]
**Scope:** [Segment/LOB, AY range, basis from REPORT.md §1.2]

## Overview

[1–2 sentences summarizing what the analysis covered, drawn from REPORT.md §0 and §1.1.]

## Inputs

| File | Source | As-of date | Notes |
|---|---|---|---|
[One row per file in raw-data/ — pull source/as-of from REPORT.md §3.1 where available.]

## Scripts Executed

[Numbered list of every script present in scripts/, in execution order (1a → 7), with one-line description of what it does. Note any scripts that were skipped — e.g., 3-ie-ultimates if IE wasn't applicable.]

## Selections Produced

| Stage | Workbook | Rules-Based JSON | Open-Ended JSON | User Overrides |
|---|---|---|---|---|
| LDFs | Chain Ladder Selections - LDFs.xlsx | [list per-measure files] | [list per-measure files] | [Yes/No — check User Selection row] |
| Tail | Chain Ladder Selections - Tail.xlsx | [list] | [list] | [Yes/No] |
| Ultimates | Ultimates.xlsx | ultimates-ai-rules-based-{loss,count}.json | ultimates-ai-open-ended-{loss,count}.json | [Yes/No] |

## Method Outcomes

- **Chain Ladder:** ran (output: ultimates/projected-ultimates.parquet)
- **Initial Expected:** [ran / skipped — reason from REPORT.md §4.1 or §5.2]
- **Bornhuetter-Ferguson:** [ran / skipped — reason]

## Manual Adjustments

[Any customizations to `1a-load-and-validate.py` for data format. Any User Selection rows in the workbooks. If none, state "All selections are from Rules-Based AI Selection. No manual overrides."]

## How to Reproduce Without AI

1. Place input files from `raw-data/` in the same location.
2. Run scripts in order (`1a` through `7`), skipping those noted above as not applicable.
3. For final selections, copy the Rules-Based AI Selection (or User Selection where present) values into the corresponding workbook rows.
4. Final outputs should match `Complete Analysis.xlsx` and `Tech Review.xlsx`.

## Key Outputs

- `REPORT.md` — actuarial deliverable
- `Complete Analysis.xlsx` — numerical deliverable
- `Tech Review.xlsx` — diagnostic checks
- `Analysis - Values Only.xlsx` — formulas pre-evaluated
```

Be terse. Quote from REPORT.md when filling the narrative fields rather than inventing content.

## Guardrails

- Read-only. Do not edit any file in the project folder except for writing `REPLICATE.md`.
- Do not invoke selector subagents or re-run scripts. This skill only describes what's already there.
- If the project folder is incomplete (workflow was interrupted), note the gap in the generated REPLICATE.md instead of fabricating content.
