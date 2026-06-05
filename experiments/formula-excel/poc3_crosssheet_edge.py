# POC-3: cross-SHEET references, edge cases, and round-trip save durability.
#
# Proves the harder structural cases that a real Analysis.xlsx hits:
#   (a) Paid-Loss IBNR = Ultimate - INCURRED actual  -> cross-sheet ref (same file)
#   (b) a Summary sheet pulling a selected ultimate across sheets with IF override
#   (c) edge cases: an immature AY with BLANK actual must yield BLANK ultimate/IBNR,
#       never #VALUE!  (guard with ISNUMBER)
#   (d) round-trip: open in Excel, type an override, SAVE, reopen with openpyxl
#       data_only and confirm the cache refreshed to the new value.
#
# Run:  python poc3_crosssheet_edge.py

import pathlib, sys, time
import xlsxwriter
from openpyxl import load_workbook

HERE = pathlib.Path(__file__).parent
OUT = (HERE / "poc3.xlsx").resolve()
TOL = 0.01
def approx(a, b):
    if a is None or b is None: return a is None and b is None
    try: return abs(float(a)-float(b)) <= TOL + 1e-6*max(abs(float(a)),abs(float(b)),1)
    except (TypeError, ValueError): return False

# Data: 4 AYs. AY2024 is brand-new with NO incurred/paid actual yet (immature edge case).
AYS = [2021, 2022, 2023, 2024]
INCURRED = {2021: 10_000, 2022: 8_500, 2023: 6_000, 2024: None}   # 2024 blank
PAID     = {2021: 9_500,  2022: 7_000, 2023: 4_200, 2024: None}   # 2024 blank
INC_CDF  = {2021: 1.02,   2022: 1.08,  2023: 1.25,  2024: 1.60}
PAID_CDF = {2021: 1.05,   2022: 1.18,  2023: 1.55,  2024: 2.40}

def py_inc_ult(ay):  return None if INCURRED[ay] is None else INCURRED[ay]*INC_CDF[ay]
def py_paid_ult(ay): return None if PAID[ay] is None else PAID[ay]*PAID_CDF[ay]
# Paid IBNR special case: Ultimate(Paid) - Incurred actual
def py_paid_ibnr(ay):
    u = py_paid_ult(ay)
    if u is None or INCURRED[ay] is None: return None
    return u - INCURRED[ay]

wb = xlsxwriter.Workbook(str(OUT))
fmt = wb.add_format({"num_format": "#,##0", "border": 1})
fhd = wb.add_format({"bold": True, "bg_color": "#1F4E78", "font_color": "white", "border": 1})
fud = wb.add_format({"num_format": "#,##0", "border": 1, "bg_color": "#DDEBF7"})  # user-editable

def build_cl_sheet(name, actual_map, cdf_map, ult_fn):
    ws = wb.add_worksheet(name)
    for c, h in enumerate(["AY", "Actual", "CDF", "Ultimate", "IBNR"]):
        ws.write(0, c, h, fhd)
    for i, ay in enumerate(AYS):
        r = i + 1; er = r + 1
        ws.write_number(r, 0, ay, fmt)
        a = actual_map[ay]
        if a is None: ws.write_blank(r, 1, None, fmt)
        else:         ws.write_number(r, 1, a, fmt)
        ws.write_number(r, 2, cdf_map[ay], fmt)
        # Ultimate guarded by ISNUMBER so blank actual -> "" not #VALUE
        u = ult_fn(ay)
        ws.write_formula(r, 3, f'=IF(AND(ISNUMBER(B{er}),ISNUMBER(C{er})),B{er}*C{er},"")', fmt, "" if u is None else u)
        # plain IBNR = Ult - Actual (same sheet), guarded
        ibnr = None if u is None or a is None else u - a
        ws.write_formula(r, 4, f'=IF(ISNUMBER(D{er}),D{er}-B{er},"")', fmt, "" if ibnr is None else ibnr)
    return ws

build_cl_sheet("Incurred CL", INCURRED, INC_CDF, py_inc_ult)

# Paid sheet: IBNR references Incurred actual on the OTHER sheet (cross-sheet, same file)
wsp = wb.add_worksheet("Paid CL")
for c, h in enumerate(["AY", "Actual", "CDF", "Ultimate", "IBNR (vs Incurred)"]):
    wsp.write(0, c, h, fhd)
for i, ay in enumerate(AYS):
    r = i + 1; er = r + 1
    wsp.write_number(r, 0, ay, fmt)
    a = PAID[ay]
    if a is None: wsp.write_blank(r, 1, None, fmt)
    else:         wsp.write_number(r, 1, a, fmt)
    wsp.write_number(r, 2, PAID_CDF[ay], fmt)
    u = py_paid_ult(ay)
    wsp.write_formula(r, 3, f'=IF(AND(ISNUMBER(B{er}),ISNUMBER(C{er})),B{er}*C{er},"")', fmt, "" if u is None else u)
    # cross-sheet: Paid IBNR = Ultimate - 'Incurred CL'!Actual(B)
    ibnr = py_paid_ibnr(ay)
    wsp.write_formula(
        r, 4,
        f"=IF(AND(ISNUMBER(D{er}),ISNUMBER('Incurred CL'!B{er})),D{er}-'Incurred CL'!B{er},\"\")",
        fmt, "" if ibnr is None else ibnr)

# Summary sheet: selected ultimate per AY with an override lane, pulling from Paid CL.
# Selected = IF(UserOverride<>"", UserOverride, 'Paid CL'!Ultimate)
wss = wb.add_worksheet("Summary")
for c, h in enumerate(["AY", "Paid CL Ult", "User Override", "Selected Ult"]):
    wss.write(0, c, h, fhd)
for i, ay in enumerate(AYS):
    r = i + 1; er = r + 1
    wss.write_number(r, 0, ay, fmt)
    wss.write_formula(r, 1, f"='Paid CL'!D{er}", fmt, "" if py_paid_ult(ay) is None else py_paid_ult(ay))
    wss.write_blank(r, 2, None, fud)   # user override (editable, blank)
    wss.write_formula(r, 3, f'=IF(C{er}<>"",C{er},B{er})', fmt, "" if py_paid_ult(ay) is None else py_paid_ult(ay))
wb.close()
print(f"Wrote {OUT.name}")

# ── TEST A: openpyxl data_only reads cache incl. blanks-as-"" and cross-sheet ──
print("\n=== TEST A: openpyxl cache (cross-sheet + blank edge cases) ===")
w = load_workbook(str(OUT), data_only=True)
okA = True
for i, ay in enumerate(AYS):
    r = i + 2
    pu = w["Paid CL"].cell(r, 4).value
    pib = w["Paid CL"].cell(r, 5).value
    exp_u, exp_ib = py_paid_ult(ay), py_paid_ibnr(ay)
    cu = approx(pu, exp_u) if exp_u is not None else (pu in (None, ""))
    cib = approx(pib, exp_ib) if exp_ib is not None else (pib in (None, ""))
    okA &= cu and cib
    print(f"  [{'OK ' if cu and cib else 'FAIL'}] AY{ay}: PaidUlt={pu!r} (exp {exp_u})  PaidIBNR={pib!r} (exp {exp_ib})")
print("  RESULT:", "PASS" if okA else "FAIL")

# ── TEST B: Excel recalc, then live override + SAVE round-trip ────────────────
print("\n=== TEST B: Excel recalc + edit + SAVE + reopen (round-trip) ===")
import win32com.client
xl = win32com.client.DispatchEx("Excel.Application")
for _ in range(10):
    try: xl.Visible = False; xl.DisplayAlerts = False; break
    except Exception: time.sleep(0.5)
okB = True
try:
    bk = xl.Workbooks.Open(str(OUT)); xl.CalculateFullRebuild()
    # check no #VALUE errors anywhere & blanks stayed blank for AY2024
    pu_2024 = bk.Sheets("Paid CL").Cells(5, 4).Value   # AY2024 ultimate -> should be blank/None
    print(f"  immature AY2024 Paid Ultimate after recalc = {pu_2024!r}  (expect blank/None)")
    okB &= pu_2024 in (None, "")
    # type a user override on Summary for AY2021 (row 2, col C=3): force 99999
    bk.Sheets("Summary").Cells(2, 3).Value = 99999
    xl.CalculateFullRebuild()
    sel = bk.Sheets("Summary").Cells(2, 4).Value
    print(f"  Summary AY2021 Selected after override=99999 -> {sel!r} (expect 99999)")
    okB &= approx(sel, 99999)
    bk.Save()              # SAVE the override (Excel rewrites cache)
    bk.Close(SaveChanges=False)
finally:
    xl.Quit()
time.sleep(1.5)            # OneDrive: Excel saves to cloud URL; let local copy resync before reading
# reopen with openpyxl data_only: cache must now reflect saved override
w2 = load_workbook(str(OUT), data_only=True)
sel_saved = w2["Summary"].cell(2, 4).value
print(f"  reopened with openpyxl data_only: Selected AY2021 = {sel_saved!r} (expect 99999)")
okB &= approx(sel_saved, 99999)
print("  RESULT:", "PASS" if okB else "FAIL")

print("\n" + "="*60)
print(f"TEST A (cross-sheet + blanks cache): {'PASS' if okA else 'FAIL'}")
print(f"TEST B (recalc + save round-trip)  : {'PASS' if okB else 'FAIL'}")
sys.exit(0 if okA and okB else 1)
