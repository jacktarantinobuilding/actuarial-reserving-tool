"""
Data preparation script for triangle analysis.

Reads raw triangle data, optional prior selections, and optional expected loss rates,
validates them, and saves to standardized format.

Run from scripts/ directory: python 1a-load-and-validate.py

By default this script auto-detects standard triangle layouts in every .xlsx file
under raw-data/. Override `read_triangle_data` or `read_and_process_triangles`
below only if the auto-detect output is wrong (see Step 3 reference).
"""

import glob
import pandas as pd
from pathlib import Path
from typing import Optional

from modules import config
from modules.triangle_reader import auto_load_workbook, read_triangle_sheet, TriangleReadError
from modules.validators import (
    validate_combined_data,
    validate_prior_selections,
    validate_expected_loss_rates
)

# Paths from modules/config.py — override here if needed:
DATA_FILE_PATH = config.RAW_DATA
OUTPUT_PATH = config.PROCESSED_DATA
EXPECTED_LOSS_RATES_FILE = None  # Optional: path to expected loss rates file


def read_triangle_data(
    file_path: str,
    sheet_name: Optional[str] = None,
    **kwargs
) -> pd.DataFrame:
    """Read one sheet from an Excel workbook into canonical long format.

    Default behavior: auto-detects the triangle layout (header row + AY column +
    sorted-numeric age columns) and infers measure/unit_type from the sheet name.

    Override this function only if your workbook has a non-standard layout
    (e.g., multiple triangles on one sheet, age units in years, AY column not
    in column 0/1). Required output schema:
        - period (ordered categorical str), age (ordered categorical str),
          value (float), measure (category), unit_type (category),
          source (category), details (str)
        - measure must be one of: "Incurred Loss", "Paid Loss", "Reported Count",
          "Closed Count", "Exposure"
        - unit_type must be "Count" or "Dollars"
        - For Exposure rows: age=None is allowed; one row per period
    """
    if sheet_name is None:
        raise ValueError("read_triangle_data requires sheet_name")
    measure = kwargs.get("measure")
    unit_type = kwargs.get("unit_type")
    return read_triangle_sheet(file_path, sheet_name, measure=measure, unit_type=unit_type)


def read_and_process_triangles():
    """Auto-load every .xlsx under raw-data/, validate, save to processed-data/.

    Override this function only when the auto-detect summary printed by
    auto_load_workbook misclassifies sheets or skips ones that shouldn't be
    skipped. See `modules/triangle_reader.py` for the detection logic.
    """
    files = sorted(glob.glob(DATA_FILE_PATH + "*.xlsx"))
    if not files:
        raise FileNotFoundError(f"No .xlsx files found in {DATA_FILE_PATH}")

    frames = []
    for f in files:
        df, _report = auto_load_workbook(f)
        frames.append(df)

    if len(frames) == 1:
        all_data = frames[0]
    else:
        all_data = pd.concat(frames, ignore_index=True)
        # Re-apply unified ordered categoricals across the merged frame.
        # Triangle frames carry period/age categories; exposure rows have age=None.
        tri = all_data[all_data["measure"] != "Exposure"]
        period_cats = sorted({str(p) for p in tri["period"].dropna().unique()} | {str(p) for p in all_data["period"].dropna().unique()}, key=lambda x: int(x))
        age_cats = sorted({str(a) for a in tri["age"].dropna().unique()}, key=lambda x: int(x))
        all_data["period"] = pd.Categorical(all_data["period"].astype(str), categories=period_cats, ordered=True)
        all_data["age"] = pd.Categorical(all_data["age"].astype("object").where(all_data["age"].notna(), None), categories=age_cats, ordered=True)
        all_data["measure"] = all_data["measure"].astype("category")
        all_data["unit_type"] = all_data["unit_type"].astype("category")
        all_data["source"] = all_data["source"].astype("category")

    validate_combined_data(all_data)

    all_data.to_parquet(OUTPUT_PATH + "1_triangles.parquet", index=False)
    print(f"  Loaded {len(all_data):,} rows across {len(files)} file(s)")


def read_and_process_prior_selections(triangle_data: pd.DataFrame) -> Optional[pd.DataFrame]:
    """Read and validate prior selections if they exist."""
    prior_file = OUTPUT_PATH + "../prior-selections.csv"
    
    if not Path(prior_file).exists():
        print("  No prior selections file found (optional)")
        return None
    
    print(f"  Found prior selections file: {prior_file}")
    df_prior = pd.read_csv(prior_file)
    
    # Ensure required columns
    required = ['measure', 'interval', 'selection']
    if not all(col in df_prior.columns for col in required):
        raise ValueError(f"Prior selections must have columns: {', '.join(required)}")
    
    if 'reasoning' not in df_prior.columns:
        df_prior['reasoning'] = ''
    
    if df_prior.empty:
        print("  Prior selections file is empty")
        return None
    
    validate_prior_selections(df_prior, triangle_data)
    
    # Ensure consistent types
    df_prior = df_prior[['measure', 'interval', 'selection', 'reasoning']].copy()
    df_prior['measure'] = df_prior['measure'].astype(str)
    df_prior['interval'] = df_prior['interval'].astype(str)
    df_prior['selection'] = df_prior['selection'].astype(float)
    df_prior['reasoning'] = df_prior['reasoning'].fillna('').astype(str)
    
    print(f"  Validated {len(df_prior)} prior selections")
    return df_prior



def read_and_process_expected_loss_rates(triangle_data: pd.DataFrame, file_path: Optional[str] = None) -> Optional[pd.DataFrame]:
    """Read and validate expected loss rates if they exist."""
    if file_path is None:
        if EXPECTED_LOSS_RATES_FILE is None:
            print("  Expected loss rates not configured")
            return None
        file_path = DATA_FILE_PATH + EXPECTED_LOSS_RATES_FILE
    
    if not Path(file_path).exists():
        print("  No expected loss rates file found (optional)")
        return None
    
    print(f"  Found expected loss rates file: {file_path}")
    
    # Read file
    if file_path.lower().endswith('.csv'):
        df = pd.read_csv(file_path)
    elif file_path.lower().endswith(('.xlsx', '.xls')):
        df = pd.read_excel(file_path, engine='openpyxl')
    else:
        raise ValueError(f"Unsupported file format: {file_path}")
    
    # Clean data
    df = df.dropna(subset=['period', 'expected_loss_rate', 'expected_freq'], how='all')
    df = df.dropna(subset=['period'])
    df['period'] = df['period'].astype(str).str.strip()
    df = df.dropna(subset=['expected_loss_rate', 'expected_freq'], how='all')

    df['expected_loss_rate'] = pd.to_numeric(df['expected_loss_rate'], errors='coerce')
    df['expected_freq'] = pd.to_numeric(df['expected_freq'], errors='coerce')

    df.to_parquet(OUTPUT_PATH + "1_expected_loss_rates.parquet", index=False)
    print(f"  Saved {len(df)} expected loss rate records")
    return df

if __name__ == "__main__":
    """Run the data preparation process."""
    print("="*70)
    print("TRIANGLE DATA PREPARATION SCRIPT")
    print("="*70)
    
    try:
        # Process triangle data
        print("\n[1/3] Processing triangle data...")
        read_and_process_triangles()
        print(f"✓ Triangle data complete: {OUTPUT_PATH}1_triangles.parquet")
        
        # Load triangles (already validated in read_and_process_triangles)
        df_triangles = pd.read_parquet(OUTPUT_PATH + "1_triangles.parquet")
        print(f"  ✓ Loaded {len(df_triangles)} rows")
        
        # Process prior selections (optional)
        print("\n[2/3] Processing prior selections (if available)...")
        df_prior = read_and_process_prior_selections(df_triangles)
        if df_prior is not None:
            output_file = OUTPUT_PATH + "../prior-selections.csv"
            df_prior.to_csv(output_file, index=False)
            print(f"✓ Prior selections validated and saved to: {output_file}")
        
        # Process expected loss rates (optional)
        print("\n[3/3] Processing expected loss rates (if available)...")
        df_expected = read_and_process_expected_loss_rates(df_triangles)
        if df_expected is not None:
            validate_expected_loss_rates(df_expected, df_triangles)
            print(f"✓ Expected loss rates validated and saved to: {OUTPUT_PATH}1_expected_loss_rates.parquet")
        
        print("\n" + "="*70)
        print("✓ DATA PREPARATION COMPLETE!")
        print("="*70)
        
    except TriangleReadError as e:
        print(f"\n✗ AUTO-DETECT FAILED: {e}")
        print("\nNEXT STEPS:")
        print("1. Review the detection summary above to see what was found / skipped")
        print("2. If a sheet was misclassified or missed, override read_triangle_data()")
        print("   or read_and_process_triangles() in this script (see docstrings)")
        print("3. Required output schema: see modules/triangle_reader.py and")
        print("   modules/validators.py::validate_combined_data")
        print("="*70)
        exit(1)
    except Exception as e:
        print(f"\n✗ ERROR: {type(e).__name__}: {e}")
        print("="*70)
        exit(1)
