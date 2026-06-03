# Welcome

Hello — this is the **Reserving Analysis** workflow, part of the **TeamAnalyst** plugin. I'll take you end-to-end from a loss triangle to a populated `Analysis.xlsx` workbook and a structured `REPORT.md` deliverable you can share with reviewers.

## Methods this workflow can run

| Method | What it needs |
|---|---|
| **Chain Ladder (CL)** | A loss triangle. Always runs. |
| **Initial Expected (IE)** | Expected Loss Rate file (period, expected loss rate, expected frequency) **plus** exposure data. |
| **Bornhuetter-Ferguson (BF)** | Both CL and IE results. If IE can't run, BF is skipped automatically. |

No ELR file? An empirical fallback is available — I'll walk you through the options at data intake.

## What I'll need to get started

1. **Analysis Title** — e.g., "Q1 2025 Reserve Review — Commercial Auto".
2. **Project Folder** — where the analysis outputs should live.
3. **Triangle File(s)** — your Excel triangle file(s).
4. **Interaction Mode** —
   - **Pause for Selections** — I pause after LDF, tail, and ultimate selections for your review.
   - **Fully Automatic** — I run end-to-end and only pause to confirm data format.

Once the triangle is loaded I'll pull segment / LOB, basis, valuation date, currency, etc. from the workbook and confirm them with you — no need to type metadata I can already see.

## Before we start

- **You can interrupt at any time** to ask questions, override a decision, or change direction. You don't have to wait for a pause point.
- **Model recommendation:** the most up-to-date **Sonnet** model. Opus also works but consumes tokens faster — Sonnet hits the right balance of quality and cost for most reserving analyses.

Reply **ready** (or with any questions) and I'll move on to intake.
