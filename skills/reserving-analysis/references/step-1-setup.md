# Step 1 — Project Setup

Actions:

1. **Collect intake.** Use the `AskUserQuestion` tool to ask the following four fields in a single bundled prompt. Include a brief welcoming intro in the prompt itself (one or two sentences) — do not show a separate welcome message first.
   - **Interaction Mode** (multiple choice: "Pause for Selections" / "Fully Automatic")
   - **Output Profile** (multiple choice):
     - **Deliverables Only** — REPORT.md, Analysis.xlsx, and the three selection workbooks. No scripts copy, no Tech Review. Best for quick turnaround.
     - **Working Papers** *(default)* — adds Tech Review.xlsx and a scripts/ copy for reproducibility.
     - **Full Audit Trail** — all pipeline artifacts visible in their original locations. Best for regulatory submissions.
   - **Triangle File(s)** (file picker or absolute path(s))
   - **Additional Context** (optional free text — company name, line of business, known data issues, or anything else that should inform the analysis)

   If `AskUserQuestion` is unavailable, fall back to displaying `assets/project-setup-form.md` exactly as written and wait for the user's reply. If the user omits Output Profile, default to Working Papers.

   Do **not** ask the user for Analysis Title, Project Folder, Purpose, Segment/LOB, Basis, Currency, Geography, Intended Users, Prepared By, or any other REPORT.md header field at this step.

2. **Derive the analysis title.** Do NOT ask the user for it. From the triangle filename and any additional context provided, compose a concise, professionally formatted title following actuarial naming conventions — e.g. `"[Segment/LOB] Reserve Review — [Valuation Period]"` or `"[Company] [LOB] Loss Reserve Analysis — [Year]"`. You may refine the title in Step 3 once the triangle is loaded and segment/date details are confirmed. The full title goes inside REPORT.md only.

3. **Set the project folder.** Default to a new folder in the same directory as the first triangle file, named with a short kebab-case slug derived from the analysis title (≤30 chars). Create the folder immediately with `mkdir -p`. Then announce the path to the user: *"Project folder created at `[path]`. This is a temporary working location — at the end of the analysis I'll ask if you'd like to move it to Documents, Downloads, or anywhere else."* If the triangle file's parent directory cannot be determined, fall back to the user's home directory. If the resolved output path (base + slug + `selections/Chain Ladder Selections - LDFs.xlsx`) would exceed 200 characters, warn the user and suggest a shorter path.

4. Write `analysis-config.json` to the project root immediately after intake. Use these exact internal key values:

   ```json
   {
     "output_profile": "<deliverables-only | working-papers | full-audit-trail>",
     "analysis_title": "<derived title>",
     "interaction_mode": "<pause-for-selections | fully-automatic>"
   }
   ```

   This file is read at each subsequent step to decide where to route pipeline artifacts.

5. Copy `templates/REPORT.md` from the skill folder into the project folder using bash `cp`. Do NOT read and write — use copy.
6. Create folders inside the project:
   - Always: `raw-data/`, `processed-data/`, `selections/`, `ultimates/`
   - **Working Papers and Full Audit Trail only:** also create `scripts/`
   - **Deliverables Only and Working Papers:** also create `.internal/processed-data/`, `.internal/selections/`, `.internal/ultimates/`

   Copy the triangle file(s) into `raw-data/` with bash `cp`. Do not ask the user to copy files manually.
7. **Dependency check.** Run `python -c "import polars, openpyxl"`. If either import fails, run `pip install polars openpyxl --quiet` and re-check with the same one-liner. If install still fails (e.g., no network, restricted environment), stop and ask the user to install the Python dependencies manually before continuing — Steps 2 and 3 will fail without them.

Update REPORT.md (Step 1 fills only what we know now — leave the rest as `[ ]` placeholders for Step 2):

- Header line 1 / title: leave as `# Reserving Analysis — Working Draft` (the derived analysis title is written into the **Analysis** field in Step 2 when segment is confirmed; the working slug is the folder name).
- **Draft Version:** `v0.1 — Working Draft`.
- **Draft Date:** today's date.
- All other header fields (Analysis, Valuation Date, Prepared by, Submitted to) and Section 1.1 / 1.2 / 1.3 stay as bracketed placeholders. Step 2 will populate them after inspecting the Excel.
- Section 14 Version History: add a row `v0.1, today's date, [analyst pending Step 2], "Initial draft"`.

When Step 1 is done, mark the corresponding TodoWrite item complete and read `step-2-eda.md`.
