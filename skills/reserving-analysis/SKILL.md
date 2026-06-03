---
name: reserving-analysis
description: Actuarial reserving analysis workflow for P&C loss data. Runs end-to-end from raw triangles to selected ultimates with AI-assisted LDF, tail-curve, and ultimate selections. Use when the user asks for a reserving analysis. Do NOT use for peer review — separate `/peer-review` skill exists.
---

# Reserving Analysis Workflow

A 10-step actuarial reserving analysis. Step instructions are loaded on demand from `references/step-N-*.md` — read only the step you're working on. The primary deliverable is `REPORT.md` in the project folder.

## At session start

1. Identify and mount this plugin's skill folder so you can `cp` templates and scripts into the project. (CoWork: mount before any `cp`.)
2. Create a TodoWrite todo list with one entry per step (Step 1 through Step 10). This replaces a separate PROGRESS.md file — the harness's todo UI is the live progress view.
3. For each step, mark its todo `in_progress`, read the corresponding reference file from this skill's `references/` directory, follow it, then mark `completed` before moving on.

Step 1 collects interaction mode, output profile, triangle file(s), and optional context from the user — do not pre-ask for any of these before starting Step 1. The analysis title is derived by the model from the data; the project folder defaults to a sibling of the triangle file. Other REPORT.md header fields (segment/LOB, basis, currency, valuation date, geography, purpose, prepared by, etc.) are inferred from the Excel and validated with the user in Step 2. The user can choose to relocate the project folder at Step 10.

## Step references

| # | Reference file | Topic |
|---|---|---|
| 1 | `references/step-1-setup.md` | Project setup, folder structure, REPORT.md header |
| 2 | `references/step-2-eda.md` | Exploratory data analysis |
| 3 | `references/step-3-data-intake.md` | Triangle loading, ELR decision, data confirmation |
| 4 | `references/step-4-ldf-selections.md` | Chain Ladder LDF selections via `ldf-selector-rules` / `ldf-selector-judgment` |
| 5 | `references/step-5-tail-selections.md` | Tail curve selections via `tail-selector-rules` / `tail-selector-judgment` |
| 6 | `references/step-6-projections.md` | Chain Ladder, Initial Expected, BF ultimates |
| 7 | `references/step-7-ultimates.md` | Ultimate selections via `ultimates-selector-rules` / `ultimates-selector-judgment` |
| 8 | `references/step-8-analysis-workbook.md` | Build final Analysis.xlsx |
| 9 | `references/step-9-tech-review.md` | Technical review and uncertainty |
| 10 | `references/step-10-closing.md` | Closing summary and handoff |

## Subagents

Selector subagents live in plugin-root `agents/`. Invoke each by name (do not read or path-include their files unless the user is asking about logic):

- `ldf-selector-rules`, `ldf-selector-judgment` — LDF selections (Step 4)
- `tail-selector-rules`, `tail-selector-judgment` — tail curve selections (Step 5)
- `ultimates-selector-rules`, `ultimates-selector-judgment` — ultimate selections (Step 7)

When invoking a selector: pass the context-file paths the script printed; do NOT read those files or the JSON responses yourself — verify only that the output JSON files were created.

## File-handling principles

- Copy templates and scripts with `cp` — never recreate via Write. If a copy fails, stop and debug.
- Fix bugs in copied files with targeted edits, not rewrites.
- Convert Windows paths to Unix when needed (CoWork): `C:\Users\...` → `/mnt/c/Users/...`.
- Never use unicode symbols in shell commands.
- For ad-hoc Python work that doesn't fit on a single line, **write a temp script** (e.g., `scripts/_inspect.py`) and run `python scripts/_inspect.py`. Do **not** use multi-line `python -c "<...newlines...>"` invocations — Claude Code's sandbox flags any quoted argument containing newline + `#` as a suspicious-argument pattern and interrupts with a permission prompt. Delete the temp file after use.
- Project folder naming: derive a short kebab-case slug from the analysis title (≤30 chars). Full title goes inside REPORT.md. If the resulting output path would exceed 200 chars on Windows, warn the user and suggest moving the project closer to the drive root.

## User communication

- Before each action, briefly state what and why.
- After each script run, show a small data sample or summary.
- Announce files created with their location.
- This applies in all interaction modes.

## Documentation

- **REPORT.md** is the actuarial deliverable. Each step's reference file specifies which sections to populate. Keep it current.
- **Reproducibility** is provided by the project's `scripts/`, `selections/`, `processed-data/`, and `ultimates/` directories. If a consolidated reproducibility document is wanted, the user can invoke `/audit-export` in a separate session at the end of the analysis.

## Supporting assets

- `assets/welcome-message.md`, `assets/project-setup-form.md`, `assets/data-validation.md`, `assets/closing-summary.md` — user-facing message templates referenced by the step files.
- `assets/method-selection-guide.md` — overview of the selection framework (read only on user request).
- `templates/REPORT.md` — the deliverable template copied into the project at Step 1.
- `scripts/` — numbered Python scripts (1a–7) and `modules/`.
