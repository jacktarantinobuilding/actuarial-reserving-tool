# Step 7 — Ultimate Selections

Actions:

1. Run `scripts/5a-ultimates-create-excel.py` to create the ultimates workbook (two sheets: **Losses** combining Incurred and Paid; **Counts** combining Reported and Closed) and export per-category context files. Capture the printed paths (e.g., `selections/ultimates-context-loss.md`, `selections/ultimates-context-count.md`).
2. **Invoke `ultimates-selector-rules` once** for both categories. Pass the captured context file paths. The subagent reads each context file, chooses ONE ultimate per accident year per category (Incurred vs. Paid for Loss; Reported vs. Closed for Count), and writes `selections/ultimates-ai-rules-based-loss.json` and `selections/ultimates-ai-rules-based-count.json`. Verify both JSON files. **Do NOT read them yourself.**
3. **Invoke `ultimates-selector-judgment` once** for both categories. Pass the same paths. The subagent applies holistic judgment and writes `selections/ultimates-ai-open-ended-loss.json` and `selections/ultimates-ai-open-ended-count.json`. Verify both files. **Do NOT read them yourself.**
4. Run `5b-ultimates-update-selections.py` to load the category JSON files and insert Rules-Based and Open-Ended AI Selection columns into `selections/Ultimates.xlsx`.
5. Tell the user where `selections/Ultimates.xlsx` is. Both AI selections are visible. Rules-Based is used by default; user can override manually. Open-Ended is an independent cross-check. The workbook has **Losses** and **Counts** sheets; one ultimate per category per accident year.

_(Pause for Selections only):_
6. Open the Ultimates workbook for the user. Wait for confirmation before continuing.

7. Run `scripts/5c-summary-indications.py` to compute headline indications. It reads `selections/Ultimates.xlsx` and outputs a markdown table with total unpaid reserve, case reserves, and IBNR.
8. Surface the headline indications to the user inline in the chat (TodoWrite progress + chat text — no need to write them to PROGRESS.md).

Update REPORT.md:

- Section 2 Summary of Indications: extract total unpaid, case reserves, IBNR from `selections/Ultimates.xlsx`, summed across accident years. One row per category (Loss, Count).
- Section 2 Comparison to prior estimate: if prior data is available, show prior ultimate, current ultimate, change ($), change (%). Otherwise: "Not applicable - no prior estimate available for comparison."
- Section 2 Key drivers of change: brief narrative if comparing; otherwise "Not applicable."
- Section 6 Results by Segment: one subsection (6.1, 6.2, …) per category. For each, state: selected ultimates → reference Ultimates.xlsx sheet; method weighting summary; notable judgment calls (overrides, low-confidence selections).
- Section 5.2 Expected Loss Ratios: if IE/BF ran, populate the a priori ELR table. Otherwise: "Not applicable - IE/BF not used."
- Section 5.5 Assumption Rationale: add the ELR source if applicable (company pricing / industry benchmark / historical average).
- Section 11 Open Questions: any accident years where method indications diverged materially (e.g., > 20% CL vs. BF) or where selections required significant judgment. Flag low-confidence years.

**Routing (after 5b and 5c have run):** Read `analysis-config.json`. If `output_profile` is not `full-audit-trail`, move the following to `.internal/selections/` using bash `mv`:
- `selections/ultimates-context-*.md`
- `selections/ultimates-ai-rules-based-*.json`
- `selections/ultimates-ai-open-ended-*.json`
- `selections/summary-indications.json`

When Step 7 is done, mark its TodoWrite item complete and read `step-8-analysis-workbook.md`.
