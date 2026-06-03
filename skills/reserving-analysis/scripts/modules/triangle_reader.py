"""Auto-detect triangle layout in Excel workbooks and read to canonical long format.

Single source of truth for both metadata extraction (extract_metadata.py) and
data intake (1a-load-and-validate.py). Detection is openpyxl-only so it works
before pandas/polars are available; value-reading uses openpyxl as well to
avoid pandas' header-guessing quirks with multi-row title blocks and trailing
empty columns.

Canonical long format produced by the readers:
    period (ordered categorical str), age (ordered categorical str), value (float),
    measure (categorical), unit_type (categorical), source (categorical),
    details (str)
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Optional

import openpyxl


__all__ = [
    "MEASURE_PATTERNS",
    "TriangleReadError",
    "TriangleShape",
    "detect_triangle",
    "classify_measure",
    "read_triangle_sheet",
    "read_exposure_sheet",
    "auto_load_workbook",
]


MEASURE_PATTERNS = [
    (re.compile(r"\b(paid)\b", re.IGNORECASE), "Paid Loss", "Dollars"),
    (re.compile(r"\b(incurred|inc)\b", re.IGNORECASE), "Incurred Loss", "Dollars"),
    (re.compile(r"\b(closed)\b", re.IGNORECASE), "Closed Count", "Count"),
    (re.compile(r"\b(reported|rep)\b", re.IGNORECASE), "Reported Count", "Count"),
    (re.compile(r"\b(ct|count)\b", re.IGNORECASE), "Reported Count", "Count"),
    (re.compile(r"\b(exposure|exp|payroll|premium|sales|earned)\b", re.IGNORECASE), "Exposure", "Dollars"),
]


class TriangleReadError(ValueError):
    """Raised when a sheet expected to contain a triangle cannot be parsed."""


@dataclass
class TriangleShape:
    header_row_idx: int          # 0-based index into the rows list
    ay_col_idx: int              # 0-based column index of the accident-year column
    age_col_indices: list[int]   # 0-based column indices of the age data columns
    ages_months: list[int]
    accident_years: list[int]
    latest_diagonal_age: int


def detect_triangle(ws) -> Optional[TriangleShape]:
    """Scan the first 30 rows for an age-header row + AY column pattern.

    Returns a TriangleShape with the indices needed to read values, or None
    if no triangle is detected. Heuristics:
        - A header row contains a sorted run of >= 3 numeric ages (in months).
        - The first column of the body holds 4-digit accident years (>= 3 rows).
        - Ages must be strictly increasing; non-numeric cells between numerics
          are tolerated only if they're trailing (e.g., a trailing notes column).
    """
    rows = list(ws.iter_rows(min_row=1, max_row=30, values_only=True))
    for header_idx, row in enumerate(rows):
        if not row or len(row) < 4:
            continue

        # Collect (column_index, numeric_age) pairs from the row, looking for the
        # sorted-numeric tail. Try each possible AY column (0 or 1) — most
        # workbooks put AY at col 0, but allow a small offset for indented layouts.
        for ay_col in range(min(2, len(row))):
            age_cells: list[tuple[int, int]] = []
            for col_idx in range(ay_col + 1, len(row)):
                cell = row[col_idx]
                if cell is None:
                    if age_cells:
                        # Stop at first gap after we've already started collecting
                        break
                    continue
                if not isinstance(cell, (int, float)):
                    if age_cells:
                        break
                    continue
                age_cells.append((col_idx, int(cell)))

            if len(age_cells) < 3:
                continue
            ages = [a for _, a in age_cells]
            if ages != sorted(ages) or len(set(ages)) != len(ages):
                continue

            # Find accident years in the AY column from the body onwards
            ays: list[int] = []
            body_start = header_idx + 1
            for body_row in rows[body_start:]:
                if not body_row or ay_col >= len(body_row):
                    continue
                first = body_row[ay_col]
                year: Optional[int] = None
                if isinstance(first, (int, float)) and 1900 < first < 2100:
                    year = int(first)
                elif isinstance(first, str):
                    s = first.strip()
                    if s.isdigit() and 1900 < int(s) < 2100:
                        year = int(s)
                if year is not None:
                    ays.append(year)
                elif ays:
                    # Stop at the first non-year row after we've started collecting
                    break

            if len(ays) < 3:
                continue

            # Latest diagonal age = the largest age column that has a value in the last body row
            last_row_idx = body_start + len(ays) - 1
            latest_age = ages[0]
            if last_row_idx < len(rows):
                last_row = rows[last_row_idx]
                for col_idx, age in age_cells:
                    if col_idx < len(last_row) and isinstance(last_row[col_idx], (int, float)):
                        latest_age = age

            return TriangleShape(
                header_row_idx=header_idx,
                ay_col_idx=ay_col,
                age_col_indices=[c for c, _ in age_cells],
                ages_months=ages,
                accident_years=ays,
                latest_diagonal_age=latest_age,
            )
    return None


def classify_measure(sheet_name: str) -> Optional[tuple[str, str]]:
    """Return (measure, unit_type) from a sheet name, or None if no keyword matches."""
    for pattern, measure, unit in MEASURE_PATTERNS:
        if pattern.search(sheet_name):
            return measure, unit
    return None


def _read_triangle_long(ws, sheet_name: str, shape: TriangleShape, measure: str, unit_type: str):
    """Read triangle values from an openpyxl worksheet into a list of row dicts."""
    rows = list(ws.iter_rows(min_row=1, max_row=shape.header_row_idx + 1 + len(shape.accident_years), values_only=True))
    body_start = shape.header_row_idx + 1
    out: list[dict] = []
    for ay_offset, ay in enumerate(shape.accident_years):
        body_row = rows[body_start + ay_offset]
        for col_idx, age in zip(shape.age_col_indices, shape.ages_months):
            if col_idx >= len(body_row):
                continue
            val = body_row[col_idx]
            if val is None:
                continue
            if not isinstance(val, (int, float)):
                continue
            out.append({
                "period": str(ay),
                "age": str(age),
                "value": float(val),
                "measure": measure,
                "unit_type": unit_type,
                "source": sheet_name,
                "details": "",
            })
    return out


def _read_exposure_from_ws(ws, sheet_name: str):
    """Read an exposure sheet from an already-opened worksheet."""
    rows = list(ws.iter_rows(min_row=1, max_row=200, values_only=True))

    period_col = None
    period_rows: list[tuple[int, int]] = []
    for col_idx in range(8):
        ys: list[tuple[int, int]] = []
        for r_idx, row in enumerate(rows):
            if not row or col_idx >= len(row):
                continue
            v = row[col_idx]
            if isinstance(v, (int, float)) and 1900 < v < 2100:
                ys.append((r_idx, int(v)))
            elif isinstance(v, str) and v.strip().isdigit() and 1900 < int(v.strip()) < 2100:
                ys.append((r_idx, int(v.strip())))
        if len(ys) >= 3:
            period_col = col_idx
            period_rows = ys
            break

    if period_col is None:
        raise TriangleReadError(
            f"No period column with 4-digit years found in sheet {sheet_name!r}."
        )

    value_col = None
    for col_idx in range(period_col + 1, period_col + 8):
        hits = 0
        for r_idx, _ in period_rows:
            row = rows[r_idx]
            if col_idx >= len(row):
                continue
            v = row[col_idx]
            if isinstance(v, (int, float)) and not (1900 < v < 2100):
                hits += 1
        if hits >= max(3, len(period_rows) // 2):
            value_col = col_idx
            break

    if value_col is None:
        raise TriangleReadError(
            f"No numeric value column found alongside period column in sheet {sheet_name!r}."
        )

    out = []
    for r_idx, year in period_rows:
        row = rows[r_idx]
        if value_col >= len(row):
            continue
        v = row[value_col]
        if not isinstance(v, (int, float)):
            continue
        out.append({
            "period": str(year),
            "age": None,
            "value": float(v),
            "measure": "Exposure",
            "unit_type": "Dollars",
            "source": sheet_name,
            "details": "",
        })

    if not out:
        raise TriangleReadError(f"Exposure sheet {sheet_name!r} produced no rows.")
    return out


def read_triangle_sheet(file_path: str, sheet_name: str, measure: Optional[str] = None, unit_type: Optional[str] = None):
    """Open a sheet, detect the triangle, and return a pandas DataFrame in canonical long format.

    If `measure` or `unit_type` aren't passed, they're inferred from the sheet name.
    Raises TriangleReadError if no triangle shape is found.
    """
    import pandas as pd

    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            raise TriangleReadError(f"Sheet {sheet_name!r} not found in {file_path}")
        ws = wb[sheet_name]
        shape = detect_triangle(ws)
        if shape is None:
            raise TriangleReadError(
                f"No triangle shape detected in sheet {sheet_name!r}. "
                f"Expected a header row with >=3 sorted numeric ages (months) "
                f"and a first column of 4-digit accident years."
            )

        if measure is None or unit_type is None:
            classified = classify_measure(sheet_name)
            if classified is None:
                raise TriangleReadError(
                    f"Could not classify measure from sheet name {sheet_name!r}. "
                    f"Pass measure and unit_type explicitly, or rename the sheet to include "
                    f"a keyword like Paid / Incurred / Reported / Closed."
                )
            measure, unit_type = classified

        rows = _read_triangle_long(ws, sheet_name, shape, measure, unit_type)
    finally:
        wb.close()

    df = pd.DataFrame(rows, columns=["period", "age", "value", "measure", "unit_type", "source", "details"])
    if df.empty:
        raise TriangleReadError(f"Triangle in sheet {sheet_name!r} contained no numeric values.")
    return df


def read_exposure_sheet(file_path: str, sheet_name: str):
    """Read an exposure sheet (period + one numeric value column, no triangle).

    Returns a DataFrame with age=None and measure='Exposure'.
    """
    import pandas as pd

    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    try:
        if sheet_name not in wb.sheetnames:
            raise TriangleReadError(f"Sheet {sheet_name!r} not found in {file_path}")
        ws = wb[sheet_name]
        rows = _read_exposure_from_ws(ws, sheet_name)
    finally:
        wb.close()

    df = pd.DataFrame(rows, columns=["period", "age", "value", "measure", "unit_type", "source", "details"])
    return df


def _apply_canonical_dtypes(df, periods: Iterable[str], ages: Iterable[str]):
    """Apply ordered categoricals to a combined long-format DataFrame."""
    import pandas as pd

    period_cats = sorted({str(p) for p in periods}, key=lambda x: int(x))
    age_cats = sorted({str(a) for a in ages}, key=lambda x: int(x))
    df = df.copy()
    df["period"] = pd.Categorical(df["period"], categories=period_cats, ordered=True)
    df["age"] = pd.Categorical(df["age"], categories=age_cats, ordered=True)
    df["measure"] = df["measure"].astype("category")
    df["unit_type"] = df["unit_type"].astype("category")
    df["source"] = df["source"].astype("category")
    df["value"] = df["value"].astype(float)
    if "details" in df.columns:
        df["details"] = df["details"].fillna("").astype(str)
    return df


@dataclass
class WorkbookLoadReport:
    triangles: list[dict]   # [{sheet, measure, header_row, ays, ages}]
    exposures: list[dict]   # [{sheet, periods, total}]
    skipped: list[dict]     # [{sheet, reason}]

    def format_block(self, file_path: str) -> str:
        name = Path(file_path).name
        lines = [f"Detected {len(self.triangles)} triangle sheet(s) + {len(self.exposures)} exposure sheet(s) in {name}:"]
        for t in self.triangles:
            ays = t["accident_years"]
            ages = t["ages_months"]
            lines.append(
                f"  - {t['sheet']!r:<14} -> {t['measure']:<15} "
                f"(header row {t['header_row']}; AYs {min(ays)}-{max(ays)}; ages {min(ages)}-{max(ages)} mo)"
            )
        for e in self.exposures:
            lines.append(
                f"  - {e['sheet']!r:<14} -> Exposure        "
                f"({len(e['periods'])} periods, sum {e['total']:,.0f})"
            )
        if self.skipped:
            skip_names = ", ".join(f"{s['sheet']!r}" for s in self.skipped)
            lines.append(f"Sheets skipped (no triangle shape, no measure keyword): {skip_names}")
        return "\n".join(lines)


def auto_load_workbook(file_path: str, verbose: bool = True):
    """Iterate every sheet, auto-classify, concatenate, return canonical long DataFrame.

    Strategy per sheet:
      1. classify_measure(sheet_name) — if no keyword match AND no triangle shape, skip.
      2. detect_triangle(ws) — if found, read as triangle (measure from classify or required).
      3. Otherwise if a measure keyword matched, try as exposure sheet.

    Prints a one-block detection summary if verbose=True. Returns (df, report).
    """
    import pandas as pd

    triangle_rows: list[list[dict]] = []
    exposure_rows: list[list[dict]] = []
    report = WorkbookLoadReport(triangles=[], exposures=[], skipped=[])

    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            classified = classify_measure(sheet_name)
            shape = detect_triangle(ws)

            if shape is not None and classified is not None and classified[0] != "Exposure":
                measure, unit_type = classified
                rows = _read_triangle_long(ws, sheet_name, shape, measure, unit_type)
                if not rows:
                    report.skipped.append({"sheet": sheet_name, "reason": "triangle detected but contained no numeric values"})
                    continue
                triangle_rows.append(rows)
                report.triangles.append({
                    "sheet": sheet_name,
                    "measure": measure,
                    "header_row": shape.header_row_idx + 1,
                    "accident_years": shape.accident_years,
                    "ages_months": shape.ages_months,
                })
                continue

            if shape is not None and classified is None:
                report.skipped.append({
                    "sheet": sheet_name,
                    "reason": "triangle detected but no measure keyword in sheet name",
                })
                continue

            if classified is not None and classified[0] == "Exposure":
                try:
                    rows = _read_exposure_from_ws(ws, sheet_name)
                except TriangleReadError as e:
                    report.skipped.append({"sheet": sheet_name, "reason": str(e)})
                    continue
                exposure_rows.append(rows)
                periods = sorted({r["period"] for r in rows}, key=int)
                total = sum(r["value"] for r in rows)
                report.exposures.append({"sheet": sheet_name, "periods": periods, "total": total})
                continue

            report.skipped.append({"sheet": sheet_name, "reason": "no measure keyword, no triangle shape"})
    finally:
        wb.close()

    if not triangle_rows and not exposure_rows:
        raise TriangleReadError(
            f"No triangles or exposure sheets detected in {file_path}. "
            f"Skipped sheets: {[s['sheet'] for s in report.skipped]}"
        )

    flat_triangle_rows = [r for batch in triangle_rows for r in batch]
    flat_exposure_rows = [r for batch in exposure_rows for r in batch]
    all_rows = flat_triangle_rows + flat_exposure_rows
    combined = pd.DataFrame(all_rows, columns=["period", "age", "value", "measure", "unit_type", "source", "details"])

    if flat_triangle_rows:
        periods = {r["period"] for r in flat_triangle_rows} | {r["period"] for r in flat_exposure_rows}
        ages = {r["age"] for r in flat_triangle_rows}
    else:
        periods = {r["period"] for r in flat_exposure_rows}
        ages = set()

    combined = _apply_canonical_dtypes(combined, periods, ages)

    if verbose:
        print(report.format_block(file_path))

    return combined, report
