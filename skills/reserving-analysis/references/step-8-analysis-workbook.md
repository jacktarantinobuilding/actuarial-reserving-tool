# Step 8 — Build Analysis Workbook

Actions:

1. Run `scripts/6-analysis-create-excel.py`. Tell the user the location and one-line description of each final output file produced.

Update REPORT.md:

- Section 2 Summary of Indications: confirm total unpaid, case reserves, and IBNR match the final output from `6-analysis-create-excel.py` against the Analysis.xlsx totals.
- Section 0 Reviewer Quick-Start: 1–2 sentence summary of what the analysis covers (e.g., "Workers Compensation reserve analysis for AY 2001-2024 using Chain Ladder and Bornhuetter-Ferguson methods"). Two or three key judgment calls (e.g., "BF selected for AY 2023-2024 due to low maturity"). Where scrutiny is most needed.
- Section 9 Reliance on Others: data sources and information relied upon (e.g., "Claims Department - triangle data as of [date]"). If none beyond internal company systems, state so.
- Section 10 Information Date: valuation/as-of date. Subsequent events considered: "None known as of [draft date]" or describe.
- Section 14 Version History: add a row for the current version with summary of changes since v0.1 (e.g., "v0.2 - added ultimate selections and completed initial analysis").
- Final completeness check: review all sections, fill any remaining placeholders. For sections that genuinely don't apply (LAE, trending, sensitivity), confirm the "Not implemented" or "Not applicable" text is present. No bracketed placeholders should remain.

When Step 8 is done, mark its TodoWrite item complete and read `step-9-tech-review.md`.
