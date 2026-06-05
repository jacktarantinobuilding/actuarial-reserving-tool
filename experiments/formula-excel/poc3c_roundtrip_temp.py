# POC-3c: the SAME 3-sheet cross-sheet round-trip as poc3, but run entirely in a
# non-OneDrive %TEMP% dir to remove OneDrive sync conflicts from the equation.
# If this passes, the formula approach's round-trip durability is proven; the poc3
# failure is confirmed as a OneDrive-path test-harness artifact.

import pathlib, sys, tempfile, time
import xlsxwriter
from openpyxl import load_workbook
import win32com.client

TMP = pathlib.Path(tempfile.gettempdir()) / "ta_formula_poc"
TMP.mkdir(exist_ok=True)
OUT = (TMP / "poc3c.xlsx").resolve()
TOL = 0.01
def approx(a, b):
    if a is None or b is None: return a is None and b is None
    try: return abs(float(a)-float(b)) <= TOL + 1e-6*max(abs(float(a)),abs(float(b)),1)
    except (TypeError, ValueError): return False

AYS = [2021, 2022, 2023, 2024]
INCURRED = {2021: 10_000, 2022: 8_500, 2023: 6_000, 2024: None}
PAID     = {2021: 9_500,  2022: 7_000, 2023: 4_200, 2024: None}
INC_CDF  = {2021: 1.02,   2022: 1.08,  2023: 1.25,  2024: 1.60}
PAID_CDF = {2021: 1.05,   2022: 1.18,  2023: 1.55,  2024: 2.40}
def py_paid_ult(ay): return None if PAID[ay] is None else PAID[ay]*PAID_CDF[ay]

wb = xlsxwriter.Workbook(str(OUT))
fmt = wb.add_format({"num_format": "#,##0", "border": 1})
fud = wb.add_format({"num_format": "#,##0", "border": 1, "bg_color": "#DDEBF7"})

wsi = wb.add_worksheet("Incurred CL")
for i, ay in enumerate(AYS):
    r=i+1
    wsi.write_number(r,0,ay,fmt)
    if INCURRED[ay] is None: wsi.write_blank(r,1,None,fmt)
    else: wsi.write_number(r,1,INCURRED[ay],fmt)

wsp = wb.add_worksheet("Paid CL")
for i, ay in enumerate(AYS):
    r=i+1; er=r+1
    wsp.write_number(r,0,ay,fmt)
    if PAID[ay] is None: wsp.write_blank(r,1,None,fmt)
    else: wsp.write_number(r,1,PAID[ay],fmt)
    wsp.write_number(r,2,PAID_CDF[ay],fmt)
    u=py_paid_ult(ay)
    wsp.write_formula(r,3,f'=IF(AND(ISNUMBER(B{er}),ISNUMBER(C{er})),B{er}*C{er},"")',fmt,"" if u is None else u)

wss = wb.add_worksheet("Summary")
for i, ay in enumerate(AYS):
    r=i+1; er=r+1
    wss.write_number(r,0,ay,fmt)
    wss.write_formula(r,1,f"='Paid CL'!D{er}",fmt,"" if py_paid_ult(ay) is None else py_paid_ult(ay))
    wss.write_blank(r,2,None,fud)
    wss.write_formula(r,3,f'=IF(C{er}<>"",C{er},B{er})',fmt,"" if py_paid_ult(ay) is None else py_paid_ult(ay))
wb.close()
print(f"Wrote {OUT}")

xl = win32com.client.DispatchEx("Excel.Application")
for _ in range(10):
    try: xl.Visible=False; xl.DisplayAlerts=False; break
    except Exception: time.sleep(0.5)
ok=True
try:
    bk=xl.Workbooks.Open(str(OUT));
    print(f"  ReadOnly={bk.ReadOnly}  Path={bk.FullName}")
    xl.CalculateFullRebuild()
    # AY2024 immature ultimate stays blank
    pu=bk.Sheets("Paid CL").Cells(5,4).Value
    print(f"  immature AY2024 Paid Ult = {pu!r} (expect blank)"); ok &= pu in (None,"")
    # override on Summary AY2021 C2
    bk.Sheets("Summary").Cells(2,3).Value=99999
    xl.CalculateFullRebuild()
    sel=bk.Sheets("Summary").Cells(2,4).Value
    print(f"  Summary AY2021 selected after override -> {sel!r} (expect 99999)"); ok &= approx(sel,99999)
    bk.Save(); bk.Close(SaveChanges=False)
finally:
    xl.Quit()
sel_saved=load_workbook(str(OUT),data_only=True)["Summary"].cell(2,4).value
print(f"  reopened openpyxl: Selected AY2021 = {sel_saved!r} (expect 99999)"); ok &= approx(sel_saved,99999)
print("\nRESULT:", "PASS — round-trip durable in non-OneDrive path" if ok else "FAIL")
sys.exit(0 if ok else 1)
