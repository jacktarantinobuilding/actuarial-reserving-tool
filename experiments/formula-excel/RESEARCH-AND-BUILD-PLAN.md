# Formula-Driven Excel — Research Findings & Build Plan

**Branch:** `feature/formula-driven-excel`
**Date:** 2026-06-04
**Status:** Feasibility **PROVEN**. Recommend proceeding with the staged build below.

---

## TL;DR

The April-2026 attempt to make `Analysis.xlsx` formula-driven was archived because it used
**separate workbooks linked by absolute cross-workbook paths** (broke whenever files moved),
ballooned to **1,826 lines**, and shipped a **Windows-only win32com verifier**.

Every one of those was an *architecture choice*, not a limitation of formulas. This research
proves a different architecture that delivers the North-Star live cascade
(LDF → CDF → Ultimate → IBNR, plus live selection override) while fixing all four failure modes:

> **One self-contained workbook · intra-sheet references only · every formula carries a cached
> value · formulas scoped to just the cascade columns · portable recalc-based verification.**

Validated end-to-end with **three independent recalculation engines that all agree** (native
Excel via COM, the pure-Python `formulas` library, and our own Python math).

---

## Background

### The North Star (dev/todo.md, item #2)
> Currently, changing an LDF after ultimates are calculated requires re-running Python scripts to
> propagate the change. In a properly formula-linked workbook, an LDF change cascades live:
> LDF → CDF → Ultimate → IBNR. This is how Excel-native actuarial models work and is what allows a
> reviewer to make a manual override and immediately see the impact.

### Why the prior attempt was archived (from `ARCHIVE_README.md`, 2026-04-29)
1. **Maintenance complexity** — manual row/col reference tracking, 0- vs 1-based indexing, cross-workbook path management.
2. **Script size** — script 6 reached ~1,826 lines, largely formula-generation logic.
3. **Compatibility** — cross-workbook formulas with **absolute paths broke when files were moved**. ← the real killer for a *distributable* tool.
4. **Perceived low value** — "actuaries review but don't recalculate." (This directly conflicts with the North Star, which is exactly *about* recalculation.)

The prior code (recovered from git history) confirms the architecture:
`='C:\...\selections\[Ultimates.xlsx]Losses'!D5` — absolute-path external references across
four separate workbooks (`Ultimates.xlsx`, `Chain Ladder Selections - LDFs.xlsx`,
`… - Tail.xlsx`, `Complete Analysis.xlsx`).

---

## The new approach — four pillars, mapped to the failure they fix

| Pillar | What it means | Fixes |
|---|---|---|
| **1. One self-contained workbook** | All inputs (LDFs, tail, ELR), all derived cells (CDF, Ultimate, IBNR) live in `Analysis.xlsx`. References are **same-file** sheet refs (`='Paid CL'!D5`) or defined names — **never** `[file.xlsx]` external refs, never absolute paths. | #1, #3 (portability) — the file works anywhere, on any machine, moved anywhere. |
| **2. Cached values on every formula** | xlsxwriter `write_formula(r, c, formula, fmt, value=python_value)` stores the computed result *in the cell*. The workbook is correct **on open** (no recalc needed) **and** recalculates live on edit. | Hard requirement: **script 7 reads the workbook with `openpyxl load_workbook(data_only=True)`** — a formula with no cached value reads back as `None` and breaks tech-review. Cached values make formulas transparent to every downstream Python reader. |
| **3. Scope formulas to the cascade only** | Only the columns that participate in the live cascade become formulas: triangle CDF row, method `Ultimate / IBNR / Unpaid`, BF `%unrep / unrep / Ultimate`, selection `Selected Ultimate / IBNR`. Everything else stays a static value. | #2 (complexity) — keeps the diff small and the formula surface auditable, instead of formularizing all 1,826 lines. |
| **4. Portable, recalc-based verification** | A test step independently recalculates the formulas and compares to our cached values. Primary engine = pure-Python `formulas` library (cross-platform, no Excel). Optional stronger oracle = Excel COM on Windows. | #4 + the Windows-only verifier problem — CI/regression works on any OS; correctness is provable, not assumed. |

**Why a recalc verifier is non-negotiable for safety:** the cached value equals the Python value
*by construction*, so comparing cache-to-Python proves nothing. The bug class that actually
bites is "the formula *string* I generated references the wrong cell / has wrong math." Only an
**independent recalculation** of the formula text catches that. That is exactly what the
`formulas` library (or Excel) provides.

---

## Evidence — POCs run on this branch

All scripts live in `experiments/formula-excel/`. All passing.

| POC | What it proves | Engine(s) | Result |
|---|---|---|---|
| `poc1_build.py` + `poc1_verify.py` | Single-workbook CL cascade: selected LDF → CDF (cumprod×tail) → Ultimate=Actual×CDF → IBNR; defined-name tail; `=IF(User<>"",User,AI)` override lane. Three tests: (1) openpyxl reads cache, (2) Excel recalc == cache, (3) **live LDF edit cascades to IBNR** (total 7,062 → 8,153). | Excel COM + openpyxl + Python | **PASS ×3** |
| `poc2_portable_verify.py` | The `formulas` library recalculates poc1 **without Excel**, matching Python — covers `IF`, `SUM`, defined names. | `formulas` lib | **PASS** |
| `poc3_crosssheet_edge.py` / `poc3c_roundtrip_temp.py` | Cross-**sheet** refs (Paid IBNR = Ult − `'Incurred CL'!Actual`; Summary pulls selected ultimate across sheets); **blank/immature AY → blank, never `#VALUE`** via `ISNUMBER` guards; round-trip edit→**save**→reopen durability. | Excel COM + openpyxl + Python | **PASS** (in non-OneDrive path — see caveat) |
| `poc3b_roundtrip_isolate.py` | Isolation of the OneDrive sync behavior (below). | Excel COM | diagnostic |
| BF inline POC | BF chain with division: `%unrep = 1−1/CDF` → `unrep = IE×%unrep` → `Ult = unrep+Actual` → IBNR. | `formulas` lib | **PASS** |

---

## Caveats & operational findings (important — these are the real-world gotchas)

1. **Cached values are mandatory, not optional.** Confirmed script 7 (`7-tech-review.py:1528`)
   reads `Analysis.xlsx` with `data_only=True, read_only=True`. Any formula written without a
   cached value would read as `None` and break tech-review and any other openpyxl consumer.
   xlsxwriter's `write_formula(..., value=)` is the mechanism; this must be enforced everywhere.

2. **`formulas` library pulls numpy 2.x by default → conflicts with the project's pandas 2.0.3.**
   On install it upgraded numpy to 2.4.6 and broke `import pandas`. Fix: **pin `numpy<2`**; the
   `formulas` lib (1.3.4) works fine under numpy 1.26.4. It also drags in `scipy`, `schedula`,
   `numpy-financial` — a non-trivial dependency tree. **Recommendation:** make `formulas` a
   *dev/test-only* dependency (it's only needed by the verification step, never at runtime,
   because cached values mean the shipped workbook never needs our code to recalc it).

3. **OneDrive + Excel COM save = bidirectional-sync conflict.** When Excel (via COM) opens a file
   under an actively-syncing OneDrive folder, `bk.FullName` becomes the cloud URL
   (`https://d.docs.live.net/...`) and `Save()` writes to the **cloud**, while our local
   `xlsxwriter` build sits in the **local** copy — OneDrive cannot reconcile fast enough and the
   COM-saved override never lands in the local file (confirmed: never appeared after 30s of
   polling). The identical round-trip **passes in `%TEMP%`** (non-OneDrive). Implications:
   - **The automated COM-based verify step must operate on a non-OneDrive path** — copy the
     workbook to `%TEMP%`, recalc/verify there, discard. (The `formulas`-lib verifier doesn't
     save, so it's immune.)
   - The **interactive** human case is unaffected: an actuary opening `Analysis.xlsx` in Excel,
     editing, and saving works normally — Excel owns the file and its own sync. Only the
     *programmatic write-then-COM-save-same-path* pattern is fragile.

---

## Recommended architecture (concrete)

Target the **existing single `Analysis.xlsx`** produced by `6-analysis-create-excel.py`
(it is already one workbook built with xlsxwriter — the prior attempt's multi-workbook mess is
already gone). Inject formulas into the cascade columns only:

**Triangle sheet (per measure)** — the CDF row (currently a value row at ~line 897):
- `Selected LDF` row stays input (yellow). Add an **Effective LDF** row = `=IF(User<>"",User,AI)`.
- `CDF` cell per age = reverse cumulative product of the Effective-LDF row × `Tail` (a defined name).

**CL method sheet** — `[Accident Period, Current Age, Actual, CDF, Ultimate, IBNR, Unpaid]`:
- `CDF` = cross-sheet link to the triangle CDF for that age (`='Incurred'!<cdf_cell>`).
- `Ultimate` = `=IF(AND(ISNUMBER(Actual),ISNUMBER(CDF)),Actual*CDF,"")`.
- `IBNR` = `=IF(ISNUMBER(Ultimate),Ultimate-Actual,"")` — **Paid Loss special case**: subtract
  `'Incurred'!Actual` instead (cross-sheet, proven in POC-3).
- `Unpaid` = IBNR (or Selected − paid proxy).

**BF method sheet** — `[…, Initial Expected, CDF, %unrep, unrep, Actual, Ultimate, IBNR, Unpaid]`:
- `%unrep` = `=IF(CDF<>0,1-1/CDF,"")`; `unrep` = `=IE*%unrep`; `Ultimate` = `=unrep+Actual`; IBNR/Unpaid as above.

**Selection sheet** — the override point:
- `Selected Ultimate` = `=IF(UserSel<>"",UserSel, <chosen-method-ultimate cross-sheet ref>)`.
- `IBNR` = `=Selected - Actual` (Paid special case as above); `Unpaid`, ratio columns follow.

**Anchors as defined names:** `Tail`, and per-category `ELR`/loss-rate. Defined names are readable
in formulas and survive row insertion far better than hard `A1` refs (one of the prior attempt's
maintenance pains).

---

## Build plan (staged — each stage independently shippable & verified)

### Stage 0 — Scaffolding (no behavior change)
- New module `modules/xl_formulas.py`: thin helpers — `formula_cell(ws,r,c,formula,fmt,cached)`,
  `cdf_product(effective_ldf_cells, tail_name)`, `ult_formula(actual_ref,cdf_ref)`,
  `ibnr_formula(ult_ref,actual_ref)`, `override(user_ref,ai_ref)`. Each takes A1 refs and a cached
  value; each **requires** a cached value (assert) so pillar #2 can't be violated.
- New test `tests/test_formula_cascade.py`: builds a fixture workbook, recalcs with the `formulas`
  library (dev dep, numpy<2), asserts recalc == cached. Wire into CI.
- **Verify gate:** test passes; `Analysis.xlsx` output byte-identical to today (no formulas yet).

### Stage 1 — Method & selection Ultimate/IBNR/Unpaid as formulas (contained, high value)
- In `write_method_sheet` (CL/BF) and `write_selection_grouped`, replace the hard-coded
  `Ultimate`, `IBNR`, `Unpaid`, BF `%unrep/unrep`, and `Selected Ultimate` cells with
  `xl_formulas` calls — CDF and Actual remain values for now.
- Delivers immediately: edit a CDF or an Actual → Ultimate, IBNR, Selected, totals recalc live;
  the selection-override lane is live.
- **Verify gate:** golden-file test — recalc the generated `Analysis.xlsx` (in `%TEMP%`) with the
  `formulas` lib AND assert openpyxl `data_only` still returns the same numbers script 7 expects.
  Run the real `sample-data/` end-to-end and diff totals against the current values-only output.

### Stage 2 — CDF off the selected-LDF row (the full North-Star cascade)
- Add the Effective-LDF row + cumulative-product CDF formula to the triangle sheets; link method
  CDF cells to the triangle CDF (cross-sheet). Tail/ELR become defined names.
- Now **editing an LDF cascades LDF → CDF → Ultimate → IBNR live**, end to end.
- **Verify gate:** scripted live-edit test (COM, in `%TEMP%`): perturb one LDF, recalc, assert the
  downstream IBNR matches an independent Python re-projection (pattern from `poc1_verify.py` TEST 3).

### Stage 3 — Polish & guardrails
- `ISNUMBER`-guard every cascade formula (blank/immature AYs → blank, no `#VALUE`).
- Optional: lock/protect value cells and visually mark the editable input cells (LDF, tail, user
  override, ELR) so reviewers know exactly what is safe to change.
- Update `step-8-analysis-workbook.md` to describe the live workbook and the override workflow.
- Retire/replace the archived Windows-only `verify-formulas.py` with the portable harness.

### Non-goals (explicitly, to avoid the 1,826-line trap)
- Do **not** formularize diagnostics, triangles' historical cells, exposure, or notes — they are
  presentation, not cascade. Keep them values.
- Do **not** reintroduce separate selection workbooks or any cross-**workbook** reference.

---

## Verification harness design

- **Primary (portable, CI):** `formulas` library recalculates the generated workbook and asserts
  every formula cell == its cached value (tolerance 1e-5 rel / $1 abs). Runs on any OS, no Excel.
  `formulas` is a **test-only** dependency, pinned alongside `numpy<2`.
- **Oracle (optional, Windows):** Excel COM full recalc for belt-and-suspenders, **operating on a
  `%TEMP%` copy** to avoid the OneDrive sync conflict.
- **Golden file:** check in a recalculated reference workbook for `sample-data/`; CI diffs key
  columns (CDF, Ultimate, IBNR, Selected) on every change.

---

## Open decisions (for Jack / Esther)

1. **Scope of v1** — ship Stage 1 alone (live IBNR off CDF/actual + override) first, or go straight
   through Stage 2 (live off LDF edits)? Recommendation: **Stage 1 first** — contained, demoable,
   de-risks the integration before touching triangle/CDF wiring.
2. **`formulas` dev-dependency** — acceptable to add `formulas` + `numpy<2` pin as a *test-only*
   dep, or prefer Excel-COM-only verification (Windows-only CI)? Recommendation: **add `formulas`**
   for portable CI; keep COM as optional oracle.
3. **Cell protection** — lock value cells and leave only inputs editable? Esther's call on whether
   reviewers want a protected sheet or full freedom.
