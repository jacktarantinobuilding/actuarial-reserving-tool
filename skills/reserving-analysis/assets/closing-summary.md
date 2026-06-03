
Use the section that matches the project's `output_profile` from `analysis-config.json`.

---

## Deliverables Only

**Primary deliverables (project root):**
- `REPORT.md` — The primary narrative deliverable. Structured actuarial report covering purpose, scope, data, methodology, assumptions, results by segment, diagnostics, uncertainty, open questions, and ASOP self-check. Share this with reviewers or stakeholders.
- `Analysis.xlsx` — The primary numerical deliverable. Master workbook with all selected ultimates, method indications, and diagnostic sheets.

**Working papers:**
- `raw-data/` — The original input files supplied by the user.
- `selections/Chain Ladder Selections - LDFs.xlsx` — LDF selection workbook with age-to-age factors, averages, AI selection rows, and Final Selections row.
- `selections/Chain Ladder Selections - Tail.xlsx` — Tail curve selection workbook with curve fits, diagnostics, AI selection rows, and Final Selections row.
- `selections/Ultimates.xlsx` — Ultimate selection workbook with method indications and AI selection columns for Losses and Counts.

**Pipeline artifacts** are stored in `.internal/` and are accessible if needed:
- `.internal/processed-data/` — Cleaned triangles, LDF calculations, diagnostics, and tail scenarios.
- `.internal/selections/` — Selector context files and AI selection JSON outputs.
- `.internal/ultimates/` — Projected ultimates by method.

---

## Working Papers

**Primary deliverables (project root):**
- `REPORT.md` — The primary narrative deliverable. Structured actuarial report covering purpose, scope, data, methodology, assumptions, results by segment, diagnostics, uncertainty, open questions, and ASOP self-check. Share this with reviewers or stakeholders.
- `Analysis.xlsx` — The primary numerical deliverable. Master workbook with all selected ultimates, method indications, and diagnostic sheets.
- `Tech Review.xlsx` — Technical reasonableness review. Color-coded PASS/WARN/FAIL flags for loss ratios, frequency/severity trends, development patterns, and internal consistency checks.

**Working papers and reproducibility:**
- `raw-data/` — The original input files supplied by the user.
- `selections/Chain Ladder Selections - LDFs.xlsx` — LDF selection workbook with age-to-age factors, averages, AI selection rows, and Final Selections row.
- `selections/Chain Ladder Selections - Tail.xlsx` — Tail curve selection workbook with curve fits, diagnostics, AI selection rows, and Final Selections row.
- `selections/Ultimates.xlsx` — Ultimate selection workbook with method indications and AI selection columns for Losses and Counts.
- `scripts/` — All numbered Python scripts (1a through 7) and `scripts/modules/`, exactly as run for this analysis. Re-running them against `raw-data/` reproduces the selection workbooks and Analysis.xlsx.

**Pipeline artifacts** are stored in `.internal/` and are accessible if needed:
- `.internal/processed-data/` — Cleaned triangles, LDF calculations, diagnostics, and tail scenarios.
- `.internal/selections/` — Selector context files and AI selection JSON outputs.
- `.internal/ultimates/` — Projected ultimates by method.

---

## Full Audit Trail

**Primary deliverables (project root):**
- `REPORT.md` — The primary narrative deliverable. Structured actuarial report covering purpose, scope, data, methodology, assumptions, results by segment, diagnostics, uncertainty, open questions, and ASOP self-check. Share this with reviewers or stakeholders.
- `Analysis.xlsx` — The primary numerical deliverable. Master workbook with all selected ultimates, method indications, and diagnostic sheets.
- `Tech Review.xlsx` — Technical reasonableness review. Color-coded PASS/WARN/FAIL flags for loss ratios, frequency/severity trends, development patterns, and internal consistency checks.
- `analysis-config.json` — Project configuration (profile, title, interaction mode).

**Working papers:**
- `raw-data/` — The original input files supplied by the user.
- `selections/Chain Ladder Selections - LDFs.xlsx` — LDF selection workbook with age-to-age factors, averages, AI selection rows, and Final Selections row.
- `selections/Chain Ladder Selections - Tail.xlsx` — Tail curve selection workbook with curve fits, diagnostics, AI selection rows, and Final Selections row.
- `selections/Ultimates.xlsx` — Ultimate selection workbook with method indications and AI selection columns for Losses and Counts.
- `scripts/` — All numbered Python scripts (1a through 7) and `scripts/modules/`, exactly as run for this analysis.

**Pipeline data:**
- `processed-data/1_triangles.parquet` — Standardized triangle data.
- `processed-data/2_enhanced.parquet` — Triangle with calculated LDFs and weights.
- `processed-data/3_diagnostics.parquet` — Development diagnostics (severities, ratios, closure rates).
- `processed-data/4_ldf_averages.parquet` — LDF averages by interval and window.
- `processed-data/tail-scenarios.parquet` — Tail curve method fits and diagnostics.
- `processed-data/ldf-cdf-detail.parquet` — Per-age LDF and CDF detail with source tracking.
- `ultimates/projected-ultimates.parquet` — Combined ultimates by method (CL, IE, BF).

**Selector artifacts:**
- `selections/chainladder-context-<measure>.md` — Per-measure context exported for LDF selector agents.
- `selections/chainladder-ai-rules-based-<measure>.json` — Rules-based LDF selections with per-selection reasoning.
- `selections/chainladder-ai-open-ended-<measure>.json` — Open-ended LDF selections with per-selection reasoning.
- `selections/tail-context-<measure>.md` — Per-measure context exported for tail selector agents.
- `selections/tail-curve-ai-rules-based-<measure>.json` — Rules-based tail curve method selections.
- `selections/tail-curve-ai-open-ended-<measure>.json` — Open-ended tail curve method selections.
- `selections/ultimates-context-loss.md`, `selections/ultimates-context-count.md` — Context for ultimate selector agents.
- `selections/ultimates-ai-rules-based-loss.json`, `selections/ultimates-ai-rules-based-count.json` — Rules-based ultimate selections.
- `selections/ultimates-ai-open-ended-loss.json`, `selections/ultimates-ai-open-ended-count.json` — Open-ended ultimate selections.
- `selections/summary-indications.json` — Headline reserve indications (total unpaid, case, IBNR).

**Reproducibility:** Run `/audit-export` in a separate session against this project folder to synthesize a consolidated `REPLICATE.md` document.
