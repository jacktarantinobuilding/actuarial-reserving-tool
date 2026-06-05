# POC-3b: isolate the round-trip-save failure. Hypothesis: the OneDrive-synced
# path interferes with Excel COM Save(). Compare the SAME edit+save+reopen cycle
# in (1) the OneDrive working dir vs (2) a non-OneDrive %TEMP% dir.

import os, pathlib, shutil, tempfile, time
import xlsxwriter
from openpyxl import load_workbook
import win32com.client

def make(path):
    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("S")
    ws.write_number(0, 0, 100)                       # A1
    ws.write_blank(0, 1, None)                        # B1 user override (blank)
    ws.write_formula(0, 2, '=IF(B1<>"",B1,A1)', None, 100)  # C1 selected
    wb.close()

def roundtrip(path, label):
    print(f"\n=== {label}: {path} ===")
    make(path)
    xl = win32com.client.DispatchEx("Excel.Application")
    for _ in range(10):
        try: xl.Visible=False; xl.DisplayAlerts=False; break
        except Exception: time.sleep(0.5)
    try:
        bk = xl.Workbooks.Open(str(path))
        print(f"  ReadOnly={bk.ReadOnly}  Path={bk.FullName}")
        bk.Sheets("S").Cells(1, 2).Value = 77777      # B1 override
        xl.CalculateFullRebuild()
        live = bk.Sheets("S").Cells(1, 3).Value
        print(f"  live C1 after override = {live!r} (expect 77777)")
        try:
            bk.Save()
            print("  Save() returned without error")
        except Exception as e:
            print(f"  Save() RAISED: {e}")
        print(f"  bk.Saved property = {bk.Saved}")
        bk.Close(SaveChanges=False)
    finally:
        xl.Quit()
    time.sleep(1.0)   # let any sync settle
    c1 = load_workbook(str(path), data_only=True)["S"].cell(1, 3).value
    b1 = load_workbook(str(path), data_only=False)["S"].cell(1, 2).value
    ok = (c1 == 77777)
    print(f"  reopened: B1 raw={b1!r}  C1 cached={c1!r}  -> {'PERSISTED' if ok else 'LOST'}")
    return ok

here = pathlib.Path(__file__).parent
onedrive_path = (here / "poc3b_onedrive.xlsx").resolve()
temp_dir = pathlib.Path(tempfile.gettempdir()) / "ta_formula_poc"
temp_dir.mkdir(exist_ok=True)
temp_path = (temp_dir / "poc3b_temp.xlsx").resolve()

r_od = roundtrip(onedrive_path, "OneDrive-synced path")
r_tmp = roundtrip(temp_path, "Non-OneDrive %TEMP% path")

print("\n" + "="*60)
print(f"OneDrive path round-trip : {'PERSISTED' if r_od else 'LOST'}")
print(f"%TEMP%  path round-trip  : {'PERSISTED' if r_tmp else 'LOST'}")
print("\nConclusion:",
      "OneDrive is the culprit." if (r_tmp and not r_od)
      else "Both work — earlier failure was something else." if (r_tmp and r_od)
      else "Both fail — not OneDrive-specific." if (not r_tmp and not r_od)
      else "Odd: temp failed but OneDrive worked.")
