"""Extract REPORT.md metadata from one or more triangle workbooks.

CLI:
    python extract_metadata.py <file1.xlsx> [<file2.xlsx> ...]

Prints a single JSON object to stdout with workbook properties, sheet
shapes, and inferred LOB / basis / currency / valuation date so the
reserving-analysis Step 2 agent can populate REPORT.md without
improvising ad-hoc Python.

openpyxl-only: no polars / pandas dependency, so this works on a fresh
environment even before the heavier processing scripts run.
"""

import json
import re
import sys
from datetime import date, timedelta
from pathlib import Path

import openpyxl

from modules.triangle_reader import detect_triangle, classify_measure


try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except AttributeError:
    pass


LOB_ABBREV = {
    "WC": "Workers' Compensation",
    "GL": "General Liability",
    "CGL": "Commercial General Liability",
    "CA": "Commercial Auto",
    "CAL": "Commercial Auto Liability",
    "PA": "Personal Auto",
    "PPA": "Private Passenger Auto",
    "HO": "Homeowners",
    "BOP": "Business Owners Policy",
    "CMP": "Commercial Multi-Peril",
    "PL": "Professional Liability",
    "MPL": "Medical Professional Liability",
    "D&O": "Directors and Officers Liability",
    "E&O": "Errors and Omissions",
    "CYBER": "Cyber Liability",
    "UMB": "Umbrella",
}

LABEL_KEYS = {"line", "lob", "coverage", "segment", "program"}

BASIS_PATTERN = re.compile(r"\b(gross|ceded|net)\b", re.IGNORECASE)


def add_months(d, months):
    m = d.month + months
    y = d.year + (m - 1) // 12
    m = ((m - 1) % 12) + 1
    return date(y, m, d.day)


def expand_lob(raw):
    if not raw:
        return None
    key = raw.strip().upper()
    return LOB_ABBREV.get(key, raw.strip())


def scan_for_labels(ws):
    """Return {label: value} for label/value pairs in the first ~10 rows.

    Matches cells whose text (stripped, lowercased, trailing colon removed)
    is in LABEL_KEYS. The value is the next non-empty cell to the right.
    """
    found = {}
    for row in ws.iter_rows(min_row=1, max_row=10, values_only=True):
        if not row:
            continue
        for i, cell in enumerate(row):
            if not isinstance(cell, str):
                continue
            key = cell.strip().rstrip(":").lower()
            if key not in LABEL_KEYS:
                continue
            for j in range(i + 1, len(row)):
                v = row[j]
                if v is not None and str(v).strip():
                    found[key] = str(v).strip()
                    break
    return found


def find_triangle_in_sheet(ws):
    """Compat shim — returns the legacy dict shape from the shared detector."""
    shape = detect_triangle(ws)
    if shape is None:
        return None
    return {
        "ages_months": shape.ages_months,
        "accident_years": shape.accident_years,
        "latest_diagonal_age": shape.latest_diagonal_age,
    }


def infer_currency(ws):
    count = 0
    for row in ws.iter_rows(min_row=1, max_row=60):
        for cell in row:
            count += 1
            if count > 800:
                return None
            if not isinstance(cell.value, (int, float)):
                continue
            fmt = (cell.number_format or "").upper()
            if "[$USD" in fmt or "$" in fmt:
                return "USD"
            if "[$EUR" in fmt or "EUR" in fmt:
                return "EUR"
            if "[$GBP" in fmt or "GBP" in fmt:
                return "GBP"
    return None


def infer_basis_from_sheets(sheet_names):
    for name in sheet_names:
        m = BASIS_PATTERN.search(name)
        if m:
            return m.group(1).capitalize()
    return None


def infer_measure_from_sheet_name(name):
    classified = classify_measure(name)
    return classified[0] if classified else None


def valuation_date_from_ay_age(latest_ay, latest_age):
    if not isinstance(latest_ay, int) or not isinstance(latest_age, int):
        return None
    if latest_age < 1 or latest_age > 600:
        return None
    start = date(latest_ay, 1, 1)
    return (add_months(start, latest_age) - timedelta(days=1)).isoformat()


def analyze_file(path):
    out = {
        "path": str(path),
        "creator": None,
        "title": None,
        "subject": None,
        "sheets": [],
        "warnings": [],
    }
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception as e:
        out["warnings"].append(f"Could not open workbook: {e}")
        return out

    try:
        props = wb.properties
        out["creator"] = props.creator
        out["title"] = props.title
        out["subject"] = props.subject
    except Exception as e:
        out["warnings"].append(f"Could not read workbook properties: {e}")

    lob_label_value = None
    currency_found = None

    for name in wb.sheetnames:
        sheet_info = {"name": name}
        try:
            ws = wb[name]
            labels = scan_for_labels(ws)
            if labels:
                sheet_info["labels"] = labels
                if not lob_label_value:
                    for k in ("line", "lob", "coverage", "segment", "program"):
                        if k in labels:
                            lob_label_value = labels[k]
                            break

            tri = find_triangle_in_sheet(ws)
            if tri:
                sheet_info["looks_like_triangle"] = True
                sheet_info.update(tri)
            else:
                sheet_info["looks_like_triangle"] = False

            measure = infer_measure_from_sheet_name(name)
            if measure:
                sheet_info["inferred_measure"] = measure

            basis_match = BASIS_PATTERN.search(name)
            if basis_match:
                sheet_info["inferred_basis"] = basis_match.group(1).capitalize()

            if currency_found is None:
                currency_found = infer_currency(ws)

        except Exception as e:
            sheet_info["error"] = str(e)
            out["warnings"].append(f"Sheet {name!r}: {e}")
        out["sheets"].append(sheet_info)

    wb.close()

    out["_lob_label_value"] = lob_label_value
    out["_currency_signal"] = currency_found
    return out


def aggregate(files_data, source_paths):
    inferred = {
        "lob": None,
        "lob_source": None,
        "basis": None,
        "basis_source": None,
        "currency": None,
        "currency_source": None,
        "valuation_date": None,
        "valuation_date_source": None,
        "prepared_by": None,
        "available_measures": [],
        "exposure_available": False,
    }
    warnings = []

    creator = next((f["creator"] for f in files_data if f.get("creator")), None)
    if creator:
        inferred["prepared_by"] = creator

    lob_raw = None
    lob_source = None
    for f in files_data:
        if f.get("_lob_label_value"):
            lob_raw = f["_lob_label_value"]
            lob_source = f"`Line:` label in {Path(f['path']).name}"
            break
    if not lob_raw:
        title = next((f["title"] for f in files_data if f.get("title")), None)
        if title:
            lob_raw = title
            lob_source = "Workbook title"
    if not lob_raw:
        for p in source_paths:
            stem = Path(p).stem
            for token in re.split(r"[\s_\-]+", stem):
                if token.upper() in LOB_ABBREV:
                    lob_raw = token.upper()
                    lob_source = f"Filename token in {Path(p).name}"
                    break
            if lob_raw:
                break
    if lob_raw:
        inferred["lob"] = expand_lob(lob_raw)
        inferred["lob_source"] = lob_source
    else:
        warnings.append("LOB / segment could not be inferred from the workbook; ask the user.")

    basis_seen = []
    for f in files_data:
        for s in f.get("sheets", []):
            b = s.get("inferred_basis")
            if b and b not in basis_seen:
                basis_seen.append(b)
    if len(basis_seen) == 1:
        inferred["basis"] = basis_seen[0]
        inferred["basis_source"] = "Sheet name keyword"
    elif len(basis_seen) > 1:
        inferred["basis"] = basis_seen[0]
        inferred["basis_source"] = f"Mixed sheet keywords ({', '.join(basis_seen)}); using {basis_seen[0]}"
        warnings.append(f"Multiple basis keywords in sheet names: {basis_seen}. Defaulting to {basis_seen[0]}.")
    else:
        inferred["basis"] = "Gross"
        inferred["basis_source"] = "Default (no Net/Ceded keyword found)"
        warnings.append("No Net/Ceded keyword in sheet names; defaulted to Gross.")

    currency = next((f.get("_currency_signal") for f in files_data if f.get("_currency_signal")), None)
    if currency:
        inferred["currency"] = currency
        inferred["currency_source"] = "Cell number-format"
    else:
        inferred["currency"] = "USD"
        inferred["currency_source"] = "Default (no currency format hint)"
        warnings.append("No currency hint in cell formats; defaulted to USD.")

    latest_ay = None
    latest_age = None
    for f in files_data:
        for s in f.get("sheets", []):
            if not s.get("looks_like_triangle"):
                continue
            ays = s.get("accident_years") or []
            age = s.get("latest_diagonal_age")
            if not ays or age is None:
                continue
            ay = max(ays)
            if latest_ay is None or ay > latest_ay or (ay == latest_ay and (latest_age or 0) < age):
                latest_ay = ay
                latest_age = age
    if latest_ay is not None and latest_age is not None:
        vd = valuation_date_from_ay_age(latest_ay, latest_age)
        if vd:
            inferred["valuation_date"] = vd
            inferred["valuation_date_source"] = (
                f"AY {latest_ay} + {latest_age} months from Jan 1, minus 1 day"
            )
        else:
            warnings.append("Could not compute valuation date from AY/age.")
    else:
        warnings.append("No triangle shape detected; ask the user for valuation date.")

    measures = []
    for f in files_data:
        for s in f.get("sheets", []):
            m = s.get("inferred_measure")
            if m and m != "Exposure" and m not in measures:
                measures.append(m)
            if m == "Exposure":
                inferred["exposure_available"] = True
    inferred["available_measures"] = measures

    for f in files_data:
        for w in f.get("warnings", []):
            warnings.append(f"{Path(f['path']).name}: {w}")

    return inferred, warnings


def strip_private(files_data):
    for f in files_data:
        f.pop("_lob_label_value", None)
        f.pop("_currency_signal", None)
    return files_data


def main(argv):
    if len(argv) < 2:
        print("Usage: python extract_metadata.py <file.xlsx> [<file2.xlsx> ...]", file=sys.stderr)
        return 2

    paths = [Path(p) for p in argv[1:]]
    files_data = [analyze_file(p) for p in paths]
    inferred, warnings = aggregate(files_data, paths)
    out = {
        "files": strip_private(files_data),
        "inferred": inferred,
        "warnings": warnings,
    }
    print(json.dumps(out, indent=2, default=str))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
