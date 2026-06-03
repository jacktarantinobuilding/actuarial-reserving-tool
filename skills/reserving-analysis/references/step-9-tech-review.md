# Step 9 — Technical Review

**Profile gate:** Read `analysis-config.json` from the project root. If `output_profile` is `deliverables-only`, skip this step entirely — Tech Review is not included in that profile. Tell the user "Skipping Tech Review (Deliverables Only profile selected).", mark the Step 9 TodoWrite item complete, and read `step-10-closing.md`.

Actions:

1. Run `scripts/7-tech-review.py`. Tell the user the results and where the output was saved.

Update REPORT.md:

- Section 7 Diagnostics and Reasonableness Checks: check off each item and add notes:
  - **Loss ratios by AY** — "Reviewed - progression is reasonable" or note anomalies (e.g., "AY 2007 shows elevated loss ratio - large claim suspected").
  - **Frequency / severity trends** — "Consistent with historical patterns" or note flags from `7-tech-review.py` (e.g., "YoY severity spikes flagged in periods 3, 4, 6 - see tech review").
  - **Implied paid and reported development** — "Patterns consistent with triangle selections."
  - **Actual vs. expected emergence** — "Not applicable - no prior estimate" or brief comparison.
  - **Comparison to independent benchmark** — "Not performed" unless benchmark data was used.
  - **Hindsight test on prior ultimates** — "Not performed" or results.
  - **Ratio of IBNR to case reserves** — "Reviewed - ratios reasonable" or note concerns.
- Anomalies to investigate: list every FAIL and WARN from `7-tech-review.py`. Examples: "Tech review FAIL: 16 periods with IBNR < 0 (IE method mis-calibrated)"; "Tech review WARN: YoY severity spikes of 45%, 101%, 244%"; "Tech review WARN: 136 reported-to-ult cells > 1.0 due to sub-1.0 count CDFs".
- Section 8.2 Sources of Uncertainty:
  - Process risk: e.g., "Limited development history for recent years - thin data increases parameter uncertainty."
  - Parameter risk: e.g., "Tail factor uncertainty - curve fits show R² of [values], alternative tail factors could shift reserve by [estimate]"; "LDF selection uncertainty - mature years stable, recent years volatile."
  - Model risk: e.g., "Method selection for immature years - CL vs BF choice drives material reserve differences."
  - Systemic risk: anything flagged by tech review or judgment (e.g., "AY 2007 large loss not separately estimated - if re-opened could impact ultimate").
- Section 8.1 Sensitivity: marked "Not implemented" — leave unless user performed manual sensitivity testing.

2. Suggest a peer review. If the user wants TeamAnalyst to do it, instruct them to close the current workflow (to clear context for independence) and invoke `/peer-review`.

When Step 9 is done, mark its TodoWrite item complete and read `step-10-closing.md`.
