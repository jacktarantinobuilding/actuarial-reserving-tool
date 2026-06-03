# Step 6 — Calculate Method Projections

Actions:

1. Run `2f-chainladder-ultimates.py`, `3-ie-ultimates.py`, and `4-bf-ultimates.py`. Debug any errors. It is normal for IE and BF to be skipped if exposure or ELR data is missing. `2f-chainladder-ultimates.py` will:
   1. Read empirical LDF selections from `selections/Chain Ladder Selections - LDFs.xlsx` (up to the cutoff age).
   2. Read the selected tail curve METHOD from `selections/Chain Ladder Selections - Tail.xlsx` (priority: User → Rules-Based → Open-Ended).
   3. Load curve parameters from `processed-data/tail-scenarios.parquet`.
   4. Generate fitted LDFs for ages beyond the cutoff using the selected curve method's formula.
   5. Build complete CDFs by chaining empirical + fitted LDFs.
   6. Calculate Chain Ladder ultimates and save to `ultimates/projected-ultimates.parquet`.

Update REPORT.md:

- Section 4.1 Methods Applied: confirm which methods actually ran vs. skipped. If IE/BF were skipped, note why (e.g., "Initial Expected skipped - no expected loss rate file provided"). Update "Segments Applied" and "Why Selected" columns based on actual execution.
- Section 5.2 Expected Loss Ratios: if IE/BF ran, fill in the ELR table with the a priori loss ratios per accident year. If skipped, state "Not applicable - IE/BF methods not used in this analysis."
- Section 4.3 LAE Treatment: already "Not applicable" unless user specified separate LAE handling — confirm or update.

**Routing (after all projection scripts have run):** Read `analysis-config.json`. If `output_profile` is not `full-audit-trail`, move the following using bash `mv`:
- `ultimates/projected-ultimates.parquet` → `.internal/ultimates/`
- `processed-data/ldf-cdf-detail.parquet` → `.internal/processed-data/`

When Step 6 is done, mark its TodoWrite item complete and read `step-7-ultimates.md`.
