# Refreshes only the selections section of the Excel workbook based on saved selections from a
# JSON file. Allows you to update the displayed selections without rebuilding the entire workbook,
# which is useful when you need to revert changes or apply selections from another source.

"""
goal: Update ONLY the selections section of Chain Ladder Selections.xlsx from chainladder.json.
      Re-run this script any time selections change without needing to rebuild the full Excel.

run-note: When copied to a project, run from the scripts/ directory. Close the Excel file before running.
    cd scripts/
    python 2b-chainladder-update-selections.py
"""

import json
import os
import re
import glob
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from modules import config
from modules.xl_styles import SELECTION_FILL, AI_FILL, DATA_FONT, THIN_BORDER


def _truncate_reasoning(text: str, max_chars: int = 400) -> str:
    """Return text up to max_chars, breaking at the last sentence boundary.

    Avoids false splits on decimal points (e.g. 1.920) by requiring the period
    to not be surrounded by digits on both sides.
    Full reasoning always stays in JSON; this is the cell preview only.
    """
    if not text:
        return ""
    if len(text) <= max_chars:
        return text
    # Find the last sentence-ending punctuation within max_chars.
    # (?<!\d)[.!?](?!\d) skips decimal points like 1.920 or 1.031.
    best_pos = -1
    for m in re.finditer(r'(?<!\d)[.!?](?!\d)', text[:max_chars]):
        best_pos = m.start()
    if best_pos > 0:
        return text[:best_pos + 1]
    return text[:max_chars].rstrip() + "…"

# Paths from modules/config.py — override here if needed:
METHOD_ID = "chainladder"
SELECTIONS_PATTERN    = config.SELECTIONS + f"{METHOD_ID}-ai-rules-based-*.json"
AI_SELECTIONS_PATTERN = config.SELECTIONS + f"{METHOD_ID}-ai-open-ended-*.json"
EXCEL_FILE            = config.SELECTIONS + "Chain Ladder Selections - LDFs.xlsx"


def find_selections_section(ws):
    """Find the row where interval headers and selection rows are located."""
    for row in ws.iter_rows():
        for cell in row:
            if cell.value == "Rules-Based AI Selection":
                selection_row = cell.row
                reasoning_row = selection_row + 1
                # Header row is the row just before the Rules-Based AI Selection row
                # (or before Prior Selection if it exists)
                header_row = selection_row - 1
                # Check if there are Prior Selection rows above
                check_label = ws.cell(row=header_row, column=1).value
                while check_label and check_label.startswith("Prior"):
                    header_row -= 1
                    check_label = ws.cell(row=header_row, column=1).value
                return header_row, selection_row, reasoning_row
    return None, None, None


def get_interval_columns(ws, header_row):
    """Build a dict mapping interval string -> column index from the header row."""
    interval_to_col = {}
    for cell in ws[header_row]:
        if cell.value:
            interval_to_col[str(cell.value).strip()] = cell.column
    return interval_to_col


def find_ai_section(ws):
    """Find the row numbers for the Open-Ended AI Selection and Open-Ended AI Reasoning rows."""
    for row in ws.iter_rows():
        for cell in row:
            if cell.value == "Open-Ended AI Selection":
                ai_selection_row = cell.row
                ai_reasoning_row = ai_selection_row + 1
                return ai_selection_row, ai_reasoning_row
    return None, None


def find_final_section(ws):
    """Find the row numbers for the Final Selections and Final Reasoning rows."""
    for row in ws.iter_rows():
        for cell in row:
            if cell.value == "Final Selections":
                final_selection_row = cell.row
                final_reasoning_row = final_selection_row + 1
                return final_selection_row, final_reasoning_row
    return None, None


def has_existing_selections(ws):
    """Return True if the Rules-Based AI Selection row already has values."""
    _, selection_row, _ = find_selections_section(ws)
    if selection_row is None:
        return False
    for cell in ws[selection_row]:
        if cell.column > 1 and cell.value not in (None, ""):
            return True
    return False


def has_existing_ai_selections(ws):
    """Return True if the Open-Ended AI Selection row already has values."""
    ai_row, _ = find_ai_section(ws)
    if ai_row is None:
        return False
    for cell in ws[ai_row]:
        if cell.column > 1 and cell.value not in (None, ""):
            return True
    return False


def has_existing_final_selections(ws):
    """Return True if the Final Selections row already has values."""
    final_row, _ = find_final_section(ws)
    if final_row is None:
        return False
    for cell in ws[final_row]:
        if cell.column > 1 and cell.value not in (None, ""):
            return True
    return False


def update_sheet(ws, measure_selections):
    """Update the selections section of a single sheet."""
    header_row, selection_row, reasoning_row = find_selections_section(ws)
    if header_row is None:
        print(f"  WARNING: Could not find selections section in sheet '{ws.title}'")
        return

    interval_to_col = get_interval_columns(ws, header_row)

    for sel in measure_selections:
        interval = sel["interval"]
        if interval not in interval_to_col:
            print(f"  WARNING: Interval '{interval}' not found in sheet '{ws.title}'")
            continue

        col = interval_to_col[interval]

        # Cutoff markers have reasoning but no selection value — write reasoning only
        if "selection" not in sel:
            reason_cell = ws.cell(row=reasoning_row, column=col)
            reason_cell.value = "[CUTOFF] " + _truncate_reasoning(sel.get("reasoning", ""))
            reason_cell.fill = SELECTION_FILL
            reason_cell.font = Font(size=8, italic=True)
            reason_cell.alignment = Alignment(horizontal="left", wrap_text=True)
            reason_cell.border = THIN_BORDER
            continue

        # Write selection value (this is rules-based now)
        sel_cell = ws.cell(row=selection_row, column=col)
        sel_cell.value = sel["selection"]
        sel_cell.fill = SELECTION_FILL
        sel_cell.font = DATA_FONT
        sel_cell.alignment = Alignment(horizontal="right")
        sel_cell.border = THIN_BORDER
        sel_cell.number_format = "0.0000"

        # Write concise reasoning (first sentence, ≤150 chars; full text stays in JSON)
        reason_cell = ws.cell(row=reasoning_row, column=col)
        reason_cell.value = _truncate_reasoning(sel.get("reasoning", ""))
        reason_cell.fill = SELECTION_FILL
        reason_cell.font = Font(size=8, italic=True)
        reason_cell.alignment = Alignment(horizontal="left", wrap_text=True)
        reason_cell.border = THIN_BORDER

    ws.row_dimensions[reasoning_row].height = 100

    print(f"  Updated {len(measure_selections)} rules-based selections in '{ws.title}'")


def update_ai_sheet(ws, measure_selections, interval_to_col):
    """Write AI selections and reasoning into the AI Selection / AI Reasoning rows."""
    ai_selection_row, ai_reasoning_row = find_ai_section(ws)
    if ai_selection_row is None:
        print(f"  WARNING: Could not find 'AI Selection' row in sheet '{ws.title}'")
        return

    for sel in measure_selections:
        interval = sel["interval"]
        if interval not in interval_to_col:
            print(f"  WARNING: Interval '{interval}' not found in sheet '{ws.title}'")
            continue

        col = interval_to_col[interval]

        # Cutoff markers have reasoning but no selection value — write reasoning only
        if "selection" not in sel:
            reason_cell = ws.cell(row=ai_reasoning_row, column=col)
            reason_cell.value = "[CUTOFF] " + _truncate_reasoning(sel.get("reasoning", ""))
            reason_cell.fill = AI_FILL
            reason_cell.font = Font(size=8, italic=True)
            reason_cell.alignment = Alignment(horizontal="left", wrap_text=True)
            reason_cell.border = THIN_BORDER
            continue

        sel_cell = ws.cell(row=ai_selection_row, column=col)
        sel_cell.value = sel["selection"]
        sel_cell.fill = AI_FILL
        sel_cell.font = DATA_FONT
        sel_cell.alignment = Alignment(horizontal="right")
        sel_cell.border = THIN_BORDER
        sel_cell.number_format = "0.0000"

        reason_cell = ws.cell(row=ai_reasoning_row, column=col)
        reason_cell.value = _truncate_reasoning(sel.get("reasoning", ""))
        reason_cell.fill = AI_FILL
        reason_cell.font = Font(size=8, italic=True)
        reason_cell.alignment = Alignment(horizontal="left", wrap_text=True)
        reason_cell.border = THIN_BORDER

    ws.row_dimensions[ai_reasoning_row].height = 100
    print(f"  Updated {len(measure_selections)} open-ended AI selections in '{ws.title}'")


def load_per_measure_json_files(pattern, selection_type):
    """Load and combine all per-measure JSON files matching the pattern.
    
    Extracts measure name from filename (e.g., 'chainladder-ai-rules-based-paid_loss.json' -> 'Paid Loss')
    and adds it to each selection object.
    """
    combined = []
    files = glob.glob(pattern)
    
    if not files:
        return []
    
    for filepath in sorted(files):
        try:
            # Extract measure from filename: chainladder-ai-rules-based-paid_loss.json -> paid_loss
            filename = os.path.basename(filepath)
            # Remove extension
            name_no_ext = os.path.splitext(filename)[0]
            # Extract measure part (after last hyphen)
            parts = name_no_ext.split('-')
            measure_slug = parts[-1] if parts else ""
            # Convert slug to display name: paid_loss -> Paid Loss
            measure = measure_slug.replace('_', ' ').title()
            
            with open(filepath, 'r') as f:
                data = json.load(f)
                # If it's a single object, wrap it in a list
                if isinstance(data, dict):
                    data = [data]
                # Add measure field to each selection
                for sel in data:
                    sel['measure'] = measure
                combined.extend(data)
        except Exception as e:
            print(f"  WARNING: Failed to load {filepath}: {e}")
            continue
    
    print(f"Loaded {len(combined)} {selection_type} selections from {len(files)} file(s)")
    return combined


_OUTLIER_KEYWORDS = ("covid", "outlier", "anomal", "catastroph", "structural")

def populate_anomalies_sheet(wb, by_measure, by_measure_ai, averages_path):
    """Populate the Anomalies sheet with flagged intervals after AI selections are loaded.

    Flags: Sub-1.0 Factor, High CV, Sparse Data, RB vs OE Divergence >5%,
           Outlier/Structural Event (keyword scan of full JSON reasoning).
    """
    import os

    # Load averages for CV and sparse-data checks (optional — skip if file absent)
    df_avg = None
    if os.path.exists(averages_path):
        try:
            import pandas as pd
            df_avg = pd.read_parquet(averages_path)
        except Exception as e:
            print(f"  Warning: Could not load averages for anomaly checks: {e}")

    flags = []

    for measure, selections in by_measure.items():
        oe_selections = {s["interval"]: s for s in by_measure_ai.get(measure, [])}

        for sel in selections:
            interval = sel.get("interval", "")
            rb_val = sel.get("selection")
            full_reasoning = sel.get("reasoning", "")
            oe_sel = oe_selections.get(interval, {})
            oe_val = oe_sel.get("selection")

            # Sub-1.0 factor
            if rb_val is not None and rb_val < 1.0:
                flags.append((measure, interval, "Sub-1.0 Factor",
                               f"LDF = {rb_val:.4f}", rb_val, oe_val))

            # High CV and Sparse Data (from averages parquet)
            if df_avg is not None and rb_val is not None:
                row = df_avg[(df_avg["measure"] == measure) & (df_avg["interval"] == interval)]
                if not row.empty:
                    cv_5yr = row.iloc[0].get("cv_5yr") if "cv_5yr" in row.columns else None
                    w5yr   = row.iloc[0].get("weighted_5yr") if "weighted_5yr" in row.columns else None
                    import math
                    if cv_5yr is not None and not (isinstance(cv_5yr, float) and math.isnan(cv_5yr)):
                        if float(cv_5yr) > 0.15:
                            flags.append((measure, interval, "High CV (5yr > 0.15)",
                                           f"CV_5yr = {float(cv_5yr):.4f}", rb_val, oe_val))
                    if w5yr is None or (isinstance(w5yr, float) and math.isnan(w5yr)):
                        flags.append((measure, interval, "Sparse Data (<5 obs)",
                                       "<5 observations for 5yr weighted average", rb_val, oe_val))

            # RB vs OE divergence > 5%
            if rb_val is not None and oe_val is not None and rb_val != 0:
                diff_pct = abs(rb_val - oe_val) / rb_val
                if diff_pct > 0.05:
                    flags.append((measure, interval, "RB vs OE Divergence >5%",
                                   f"RB={rb_val:.4f}, OE={oe_val:.4f}, diff={diff_pct:.1%}",
                                   rb_val, oe_val))

            # Outlier / structural event keyword scan (full reasoning, not truncated)
            lower_reasoning = full_reasoning.lower()
            hit_kw = next((kw for kw in _OUTLIER_KEYWORDS if kw in lower_reasoning), None)
            if hit_kw:
                # Find the snippet around the keyword
                idx = lower_reasoning.find(hit_kw)
                snippet = full_reasoning[max(0, idx - 10):idx + 70].strip()
                flags.append((measure, interval, "Outlier / Structural Event",
                               snippet, rb_val, oe_val))

    ws = wb["Anomalies"]

    if not flags:
        ws.append(["(No anomalies detected)", "", "", "", "", ""])
        print("  Anomalies tab: no anomalies detected")
        return

    for measure, interval, flag_type, detail, rb_val, oe_val in flags:
        ws.append([
            measure,
            interval,
            flag_type,
            detail,
            rb_val if rb_val is not None else "",
            oe_val if oe_val is not None else "",
        ])

    print(f"  Anomalies tab: {len(flags)} flag(s) written")


# Sheets that are not measure selection sheets — skip guard checks for these
_NON_SELECTION_SHEETS = frozenset({"Anomalies", "Exposure", "Diagnostics"})


def main():
    """Update Chain Ladder Selections Excel file with selections from per-measure JSON files."""
    # Load selections from per-measure JSON files
    selections = load_per_measure_json_files(SELECTIONS_PATTERN, "rules-based")
    
    if not selections:
        print(f"No selections found matching pattern: {SELECTIONS_PATTERN}")
        print("Skipping update - no selections to apply.")
        return

    # Load AI selections if available
    ai_selections = load_per_measure_json_files(AI_SELECTIONS_PATTERN, "open-ended AI")
    if not ai_selections:
        print(f"No open-ended AI selections found matching pattern: {AI_SELECTIONS_PATTERN} (optional)")

    wb = openpyxl.load_workbook(EXCEL_FILE)

    measure_sheets = [s for s in wb.sheetnames if s not in _NON_SELECTION_SHEETS]

    # Abort if any measure sheet has final selections to avoid overwriting manual work
    sheets_with_user = [s for s in measure_sheets if has_existing_final_selections(wb[s])]
    if sheets_with_user:
        raise ValueError(
            f"Existing Final Selections found in sheet(s): {sheets_with_user}\n"
            "Clear Final Selections manually before re-running to avoid overwriting manual edits."
        )

    # Abort if any measure sheet already has AI selections to avoid overwriting actuary work
    sheets_with_selections = [s for s in measure_sheets if has_existing_selections(wb[s])]
    if sheets_with_selections:
        raise ValueError(
            f"Existing selections found in sheet(s): {sheets_with_selections}\n"
            "Clear selections manually before re-running to avoid overwriting actuary edits."
        )

    # Abort if AI rows already have values
    sheets_with_ai = [s for s in measure_sheets if has_existing_ai_selections(wb[s])]
    if sheets_with_ai:
        raise ValueError(
            f"Existing AI selections found in sheet(s): {sheets_with_ai}\n"
            "Clear AI selections manually before re-running."
        )

    # Group selections by measure
    by_measure = {}
    for sel in selections:
        m = sel["measure"]
        by_measure.setdefault(m, []).append(sel)

    by_measure_ai = {}
    for sel in ai_selections:
        m = sel["measure"]
        by_measure_ai.setdefault(m, []).append(sel)

    for sheet_name in wb.sheetnames:
        # Match sheet name to measure (sheet name may be truncated to 31 chars)
        matched = None
        for measure in by_measure:
            if measure[:31] == sheet_name[:31]:
                matched = measure
                break
        if matched:
            ws = wb[sheet_name]
            # update_sheet finds header/selection rows internally
            update_sheet(ws, by_measure[matched])
            # update_ai_sheet needs interval_to_col — derive from find_selections_section
            header_row, _, _ = find_selections_section(ws)
            if header_row and matched in by_measure_ai:
                interval_to_col = get_interval_columns(ws, header_row)
                update_ai_sheet(ws, by_measure_ai[matched], interval_to_col)
        else:
            print(f"No selections found for sheet '{sheet_name}' - skipping")

    # Populate Anomalies tab before saving
    averages_path = config.PROCESSED_DATA + "4_ldf_averages.parquet"
    populate_anomalies_sheet(wb, by_measure, by_measure_ai, averages_path)

    wb.save(EXCEL_FILE)
    print(f"\nSaved: {EXCEL_FILE}")


if __name__ == "__main__":
    main()
