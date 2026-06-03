# Step 10 — Summarize Final Outputs

Be explicit and clear. The user should leave knowing exactly what was produced, where it lives, and what each file is for. Adapt to what actually ran — skip items that did not run (e.g., BF if it was skipped).

Actions:

1. Read `analysis-config.json` from the project root to get `output_profile`. List every output file produced, grouped by folder, using the profile-appropriate section from `assets/closing-summary.md`.

2. State the primary takeaway: **REPORT.md is the primary narrative deliverable; Analysis.xlsx is the primary numerical deliverable.** Everything else is supporting evidence.

3. Profile-specific notes:
   - **Deliverables Only:** note that pipeline artifacts (processed data, selector JSONs, context files) are stored in `.internal/` and are accessible if needed but not primary deliverables.
   - **Working Papers:** same `.internal/` note, plus confirm scripts/ is present for reproducibility.
   - **Full Audit Trail:** note that all pipeline artifacts are visible in their original locations. Remind the user that `/audit-export` (run in a separate session) can synthesize a consolidated `REPLICATE.md` reproducibility document.

4. Ask whether anything is unclear about any of the outputs.
5. Ask whether they have questions about the analysis itself — methodology, selections, assumptions, data quality, results, or tech-review findings. Remind them they can run `/peer-review` in a separate session for an independent AI review.
6. **Offer to relocate the project folder.** Ask the user if they would like to move the project folder to a different location (e.g., Documents, Downloads, a shared drive, or a specific path they prefer). If yes, move it with bash `mv` (or `robocopy /move` on Windows if `mv` fails across drives) and confirm the new path. If no or no response, confirm the current location as the final output location and state it clearly.

When Step 10 is done, mark its TodoWrite item complete. The workflow is finished.
