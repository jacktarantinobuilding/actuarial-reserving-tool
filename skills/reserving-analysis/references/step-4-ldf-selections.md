# Step 4 — Chain Ladder LDF Selections

Actions:

1. Tell the user: "I'm about to apply the base selection logic framework to make LDF selections. If you'd like to explore these in detail, use `/selection-logic` in a separate session or after this analysis completes — using it here would interrupt the current workflow."
2. Run `2a-chainladder-create-excel.py` to create the LDF selection workbook and export per-measure context files. Capture the list of context file paths printed by the script (e.g., `selections/chainladder-context-paid_loss.md`).
3. **Invoke `ldf-selector-rules` once** for all measures. Pass the captured context file paths. The subagent reads each context file, applies the rules-based framework per measure, and writes `selections/chainladder-ai-rules-based-<measure>.json` per measure. Verify one JSON per measure was created. **Do NOT read the context files or the JSON responses yourself.**
4. **Invoke `ldf-selector-judgment` once** for all measures. Pass the same paths. The subagent applies holistic judgment (no rigid framework) and writes `selections/chainladder-ai-open-ended-<measure>.json` per measure. Verify one JSON per measure was created. **Do NOT read the files yourself.**
5. Run `2b-chainladder-update-selections.py` to load all per-measure JSON files, populate the Rules-Based AI Selection and Open-Ended AI Selection rows, and write flagged anomalies to the Anomalies tab.
6. Tell the user where `selections/Chain Ladder Selections - LDFs.xlsx` is (full absolute path). Both AI rows are populated. Rules-Based is used for ultimates by default; the **Final Selections** row (orange) overrides it.

   **Pause for Selections mode — show this exact message:**

   ---
   The LDF workbook is ready at:
   `[full absolute path to selections/Chain Ladder Selections - LDFs.xlsx]`

   Suggested review order:
   1. Open the workbook at the path above.
   2. Start with the **Anomalies** tab — it lists every interval flagged for your attention (high CV, sub-1.0 factors, RB vs open-ended divergence, outlier years).
   3. Review the **Rules-Based AI Selection** row (green) and **Open-Ended AI Selection** row (blue) on each measure sheet.
   4. If you disagree with any selection, enter your value in the **Final Selections** row (orange) for that interval. Leave blank to accept the AI selection.
   5. Optionally add your rationale in the **Final Reasoning** row.
   6. **Save the file and close it completely** before replying here.

   Reply when you have finished reviewing and saved the file.
   ---

   **Fully Automatic mode — show this message instead:**

   The LDF workbook has been created at:
   `[full absolute path to selections/Chain Ladder Selections - LDFs.xlsx]`

   AI selections (Rules-Based) will be used as-is. If you want to override any selection before projections run, open the workbook, enter values in the **Final Selections** row (orange), save and close — then reply here before continuing. Otherwise just reply and the analysis will proceed with AI selections.

7. _(Pause for Selections mode only)_ Wait for the user's confirmation reply before proceeding to Step 5. Do not advance until they confirm.

Update REPORT.md:

- Section 4.1 Methods Applied: add rows for each method used. For each triangle measure (Paid Loss, Incurred Loss, Reported Count), add rows for "Paid LDF" / "Incurred LDF" / "Reported LDF". In "Why Selected" note "Selected via rule-based framework with AI cross-check — mature year primary method."
- Section 4.2 Method Weighting / Selection Logic: describe the 14-criteria rule-based framework; note AI selections provided a cross-check. Describe maturity-based weighting (e.g., "Chain Ladder 100% for 96+ months developed; BF/CL blend for immature years").
- Section 5.1 Development Patterns: note basis = "Volume-weighted averages with averaging windows from 3-year to all-year. Rule-based framework selected optimal window per age based on stability, volume, and fit diagnostics."
- Section 5.3 Trend Assumptions and Section 5.4 Other Assumptions: already filled "Not implemented" — leave unless the user performed manual trend adjustments.
- Section 4.3 LAE Treatment: already "Not applicable" — leave unless user indicates separate LAE handling.
- Section 11 Open Questions: add any LDF selections flagged low-confidence or where rule-based and AI selections diverged materially (check JSON reasoning files for "low" confidence flags).

**Routing (after 2b has run and JSONs are verified):** Read `analysis-config.json`. If `output_profile` is not `full-audit-trail`, move the following to `.internal/selections/` using bash `mv`:
- `selections/chainladder-context-*.md`
- `selections/chainladder-ai-rules-based-*.json`
- `selections/chainladder-ai-open-ended-*.json`

The three selection Excel workbooks always remain in `selections/`.

When Step 4 is done, mark its TodoWrite item complete and read `step-5-tail-selections.md`.
