# Step 5 — Chain Ladder Tail Curve Method Selections

Actions:

1. Tell the user: "I'm about to apply the tail curve selection framework. This uses curve fitting diagnostics (Bondy, Exponential Decay, McClenahan, Skurnick, etc.) and leave-one-out testing to select the best curve method for extrapolating development beyond the empirical cutoff age. The LDF agents already selected the cutoff age (where empirical selections end). The tail curve method will be used by the Chain Ladder script to generate fitted LDFs for ages after the cutoff."
2. Run `2c-tail-methods-diagnostics.py` to fit tail curves and generate diagnostics. Debug any errors.
3. Run `2d-tail-create-excel.py` to create `selections/Chain Ladder Selections - Tail.xlsx` with curve fit results and diagnostics. If `selections/tail-factor-prior.csv` exists, prior selections appear in a "Prior Selection" row for reference. Capture the printed context file paths (e.g., `selections/tail-context-paid_loss.md`).
4. **Invoke `tail-selector-rules` once** for all measures. Pass the captured context file paths. The subagent reads each context file, applies the tail curve decision framework per measure, selects the best curve METHOD (not tail factor), and writes `selections/tail-curve-ai-rules-based-<measure>.json`. Verify one JSON per measure. **Do NOT read the files yourself.**
5. **Invoke `tail-selector-judgment` once** for all measures. Pass the same paths. The subagent applies holistic judgment and writes `selections/tail-curve-ai-open-ended-<measure>.json`. Verify one per measure. **Do NOT read the files yourself.**
6. Run `2e-tail-update-selections.py` to populate Rules-Based and Open-Ended AI Selection rows in the workbook.
7. Tell the user where the Tail workbook is. **Rules-Based Selection** shows the selected curve METHOD (e.g., `bondy`, `exp_dev_quick`) — used to generate fitted LDFs. User can override manually. Blank Rules-Based → Open-Ended is the fallback.

_(Pause for Selections only):_
8. Open the Tail workbook for the user. Wait for confirmation before continuing.

Update REPORT.md:

- Section 5.1 Development Patterns: append tail curve details: "Tail curve method selected from curve fitting diagnostics. [method per measure — Bondy, Exponential Decay, etc.] with R² values of [X.XX]. Leave-one-out testing showed [results]. Fitted LDFs for ages beyond the cutoff are generated using the selected curve method's formula." Reference the Tail workbook for full diagnostics.
- Section 11 Open Questions: add any tail curve selections flagged low-confidence, or where curve fit diagnostics were poor (R² < 0.85), or where rule-based and AI selections diverged materially.

**Routing (after 2e has run and JSONs are verified):** Read `analysis-config.json`. If `output_profile` is not `full-audit-trail`, move the following using bash `mv`:
- `selections/tail-context-*.md` → `.internal/selections/`
- `selections/tail-ai-rules-based-*.json` → `.internal/selections/`
- `selections/tail-ai-open-ended-*.json` → `.internal/selections/`
- `selections/tail-curve-ai-rules-based-*.json` → `.internal/selections/`
- `selections/tail-curve-ai-open-ended-*.json` → `.internal/selections/`
- `processed-data/tail-scenarios.parquet` → `.internal/processed-data/`

When Step 5 is done, mark its TodoWrite item complete and read `step-6-projections.md`.
