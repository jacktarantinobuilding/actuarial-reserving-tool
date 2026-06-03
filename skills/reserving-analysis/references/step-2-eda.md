# Step 2 — Exploratory Data Analysis

This step has two halves: **(A) infer the report metadata** silently from the workbook — confirmation is deferred to Step 3, then **(B) review the file contents** and record observations.

---

## A. Infer analysis metadata (internal — no user confirmation yet)

The triangle workbook carries signal that can populate REPORT.md's header and Section 1 fields. Do this inference work silently — the confirmation happens in Step 3 alongside the data-format check.

1. **Run the metadata extractor.** From the project folder:
   ```bash
   python scripts/extract_metadata.py raw-data/*.xlsx
   ```
   Parse the JSON it prints to stdout. Treat the JSON as authoritative for workbook author, sheet list, AY range, age range, latest diagonal age, valuation date, LOB, basis, currency, available measures, and exposure availability. The `inferred` block is your starting point; the `warnings` array tells you which fields were derived from real signal vs. not.

   **Retry cap.** If `extract_metadata.py` exits non-zero or its stdout is not valid JSON, attempt **at most one** ad-hoc `python -c` fallback (e.g., reading only `wb.sheetnames` + `wb.properties.creator`). If that also fails, carry forward null inferences and surface them explicitly in the Step 3 confirmation so the user can correct them. Do not write a second fallback script.

2. **Form your best-judgement inferences.** Reason from the actual data — sheet names, file name, AY range, loss magnitude, cell formats, workbook author, and any additional context the user provided in Step 1. Do not invent generic placeholder values; make the most informed call you can from the available evidence and note what signal you used.

   | REPORT.md field | Primary evidence to examine |
   |---|---|
   | **Valuation Date** | Latest column/row date parsed directly from the triangle — do not estimate |
   | **Segment / LOB** | Sheet names, file name, additional context from Step 1 — use the most specific LOB term the data supports |
   | **Basis** (Gross / Ceded / Net) | Sheet name keywords ("Gross Paid", "Net Incurred", "Ceded") — if ambiguous, note the ambiguity |
   | **Currency** | Cell format strings, column headers, loss amount scale |
   | **Geography** | File name, sheet names, additional context — if no geographic signal, reason from business context (e.g., US regulatory WC structure) |
   | **Prepared by** | `core_properties.creator` if it looks like a real personal name |
   | **Purpose** | Compose from analysis title + additional context |
   | **Submitted to** | Additional context only — leave blank if absent |
   | **Intended Internal Users** | Infer from stated purpose and context |

   Also refine the **analysis title** if the loaded data reveals a better segment name or valuation date than the filename provided.

   Store these inferences in your working context. Do **not** present them to the user here — that happens in Step 3.

---

## B. File review

For each input file in `raw-data/`, add a file-summary subsection to REPORT.md's data section. Use `python scripts/preview_data_file.py <file> --sheet <name-or-index>` (the script is a CLI; pass the path as a positional arg) to inspect column types, row counts, and a small sample per sheet.

Update REPORT.md:

- **Section 3.1 Data Used:** one row per input file (source name, as-of date, format / coverage notes). Include triangle files and any other inputs.
- **Section 3.2 Data Reconciliation:** note whether the data was reconciled to a prior valuation or financial system. If none, state `"Not reconciled - data accepted as provided by [source]."`
- **Section 3.3 Data Quality Observations:** any outliers, gaps, negative development, coding anomalies, or unusual patterns. If none, state `"No material data quality issues observed during initial review."`

---

When Step 2 is done, mark its TodoWrite item complete and read `step-3-data-intake.md`.
