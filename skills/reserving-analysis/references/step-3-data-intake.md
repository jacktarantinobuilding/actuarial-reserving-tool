# Step 3 — Data Intake

Actions:

1. **Working Papers and Full Audit Trail only:** `cp` all numbered scripts and the `modules/` folder from the reserving-analysis skill `scripts/` into the project's `scripts/`. **Deliverables Only:** skip this action — no scripts are copied in that profile. Do NOT regenerate scripts.
2. Decide which triangles will be used for Chain Ladder ultimates: Paid Losses, Incurred Losses, Reported Claims, Closed Claims, etc.
3. **Prior LDF selections.** If not already located, ask the user whether prior LDF selections exist and where (Excel, CSV, database). Modify `read_and_process_prior_selections()` in `1a-load-and-validate.py` to read from that source.
4. **Prior tail factor selections.** Ask the user whether prior tail selections exist. If yes, create `selections/tail-factor-prior.csv` with columns `measure, cutoff_age, tail_factor, method, reasoning`. Loaded by `2d-tail-create-excel.py`. If none, skip.
5. **ELR input.** Ask whether an Expected Loss Rates file (period, expected_loss_rate, expected_frequency) exists. Without it, IE/BF methods are unavailable.
6. **ELR fallback decision (CRITICAL).** If no ELR file but exposure is available, STOP and present the user this exact prompt:

   "**Expected Loss Rate (ELR) file not found.** Initial Expected and Bornhuetter-Ferguson methods require ELR data.

   **A fallback approximation is available:** For each accident year, I can compute the diagonal actual loss per dollar of exposure, smooth it with a 3-year rolling average, and use that as the expected rate. This is an empirical approximation based on historical loss emergence — it's less forward-looking than a pricing ELR but still provides a reasonable expected baseline for the BF method.

   **Your options:**
   1. **Use the fallback** (3-year rolling average of empirical loss rates) — this is what `3-ie-ultimates.py` defaults to
   2. **Use a different approach** — describe it and I'll adjust the script
   3. **Upload the ELR file** — provide expected loss rate/frequency data (columns: period, expected_loss_rate, expected_frequency)
   4. **Skip Initial Expected/BF entirely** — continue with Chain Ladder only

   Which option would you like to use?"

   Wait for the response. Record it in REPORT.md Section 5.2 (Expected Loss Ratios) and Section 5.5 (Assumption Rationale). If they pick option 1, also add to Section 3.4 (Data Limitations): "No ELR file provided - using 3-year rolling average of empirical loss rates as fallback for Initial Expected/BF methods."

6a. **Method selection.** After recording the ELR decision, present the user with this prompt:

   ---
   Before I begin LDF selections, I need to confirm which actuarial methods you'd like to run. Here is what is available based on your data:

   **Chain Ladder (CL)** — requires triangle data only. Status: AVAILABLE.

   **Initial Expected (IE)** — requires a priori Expected Loss Rates (ELR) per accident year. Status: [AVAILABLE if ELR found / NOT AVAILABLE — no ELR file or exposure data]. Note: IE relies entirely on ELR quality. Use with caution if the ELR is an empirical approximation (e.g., rolling average).

   **Bornhuetter-Ferguson (BF)** — requires ELR + earned exposure by accident year. Status: [AVAILABLE / NOT AVAILABLE]. Note: BF blends the ELR prior with actual emergence. Best for immature accident years where development data alone is thin.

   Which methods would you like to run? (Say "all available", or list them.)
   ---

   Wait for response. Then:
   - If user picks IE with an empirical ELR, acknowledge the limitation and proceed.
   - If user picks BF but no exposure is present, tell them BF cannot run and remove it.
   - Record selected methods immediately in REPORT.md Section 4.1 with status "Selected — pending execution in Step 6" and a brief Why Selected note.
   - Remember the selection: use it in Step 6 to skip scripts for methods the user excluded, even when data is present.

   Do not proceed to step 7 until user confirms method selection.

7. Set DATA_FILE_PATH, OUTPUT_PATH, TEMPLATE_PATH variables at the top of each script.
8. **Run `1a-load-and-validate.py` directly — do not pre-edit it.** The default implementation auto-detects standard triangle layouts in every `.xlsx` under `raw-data/` and prints a detection summary at the top of the run (sheet → measure mapping, header row, AY range, age range, sheets skipped). It also runs `validate_combined_data` before saving. Only edit the script if:
   - A sheet you expect was missing or skipped (check the "Sheets skipped" line)
   - A sheet was classified as the wrong measure (rename the sheet, or override `read_triangle_data` in the script)
   - The validator rejected the result (re-read the error and adjust)

   **When auto-detect won't work** (multiple triangles in one sheet; age units in years not months; AY column past col 1; non-cumulative triangles needing aggregation): override `read_and_process_triangles()` in the script. The required output schema is documented in `modules/triangle_reader.py` and enforced by `modules/validators.py::validate_combined_data`. If applicable, also customize `read_and_process_prior_selections()` to pull from the user's prior-selections source.
9. **Confirm data format and analysis setup with the user.** Always runs regardless of interaction mode. This is the single review point for both the triangle structure and the analysis metadata inferred in Step 2.

   **Part 1 — Triangle format:** use `assets/data-validation.md` exactly — do not improvise format or omit sections. Include the auto-detect summary from the 1a run as Section 0 / "Detected sheets" so the user can spot any misclassification before approving. The spot-check triangle defaults to Paid Loss; if not present, use the first available loss measure (Incurred → Reported).

   **Part 2 — Analysis setup:** immediately after the triangle format block, append a single "here is what I found — does this look right?" summary using the inferences formed in Step 2. Show each field with the evidence you used:

   > **Analysis Setup — please confirm or correct:**
   > - **Analysis Title:** [title] *(signal used — e.g., "derived from sheet names + filename")*
   > - **Project Folder:** `[path]` *(temporary — you can move it to a preferred location at the end)*
   > - **Segment / LOB:** [value] *(signal)*
   > - **Basis:** [value] *(signal)*
   > - **Valuation Date:** [value] *(signal)*
   > - **Currency:** [value] *(signal)*
   > - **Geography:** [value] *(signal)*
   > - **Prepared by:** [value or blank] *(signal)*
   > - **Purpose:** [one-sentence statement]*
   > - **Submitted to:** [value or blank]*
   > - **Intended Internal Users:** [value]*

   Present both parts together in a single message and wait for one reply covering both. Do not ask for triangle confirmation and metadata confirmation separately. Acceptable responses: "looks good", per-field corrections, or a mix.

   After the user confirms: populate REPORT.md header fields (Analysis, Valuation Date, Prepared by, Submitted to, Draft Date), Section 1.1 Purpose, Section 1.2 Scope (Segment/LOB, Basis, Currency, Geography — leave Coverages and AY range for after scripts run), Section 1.3 Intended Internal Users, and update the Section 14 v0.1 row's author from `[analyst pending Step 2]` to the confirmed Prepared by value. Also update `analysis_title` in `analysis-config.json` if the title was refined.
10. Report which LDF averages and metrics will be calculated (review `1d-ldf-averages.py`). _Pause for Selections only:_ also ask whether to add others.
11. Run the remaining Step 1 scripts to produce output in `processed-data/`.

Update REPORT.md:

- Section 3.1 Data Used: add rows for triangle types used (paid loss, incurred loss, reported count, closed count, exposure), source file names, as-of dates; note ELR file present/absent.
- Section 3.3 Data Quality Observations: any adjustments made to `1a-load-and-validate.py` (outlier exclusions, coding changes, negative development) and any data limitations.
- Section 3.4 Data Limitations: missing data types (e.g., "No closed count data", "No ELR file", "No prior selections") and impact.
- Section 1.2 Scope: accident/underwriting years range, coverages, basis confirmed from processed data.
- Section 4.1 Methods Applied: add one row per user-selected method (CL / IE / BF) with status "Selected — pending execution in Step 6" and Why Selected from the user's stated reason. Leave unselected methods out.

**Routing (after all Step 3 scripts have run):** Read `analysis-config.json` from the project root. If `output_profile` is `deliverables-only` or `working-papers`, move all files in `processed-data/` to `.internal/processed-data/` using bash `mv`. This keeps pipeline data accessible but out of the visible deliverables folder. Skip this move for `full-audit-trail`.

When Step 3 is done, mark its TodoWrite item complete and read `step-4-ldf-selections.md`.
