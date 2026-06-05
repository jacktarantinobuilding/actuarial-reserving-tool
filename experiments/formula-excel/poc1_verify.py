# POC-1 verifier. Three independent checks:
#
#   TEST 1 (portable):  openpyxl data_only must read the CACHED values, not None.
#                       This is the script-7 compatibility gate.
#   TEST 2 (oracle):    open in real Excel (win32com), full recalc, compare every
#                       formula result to the cached value.  Proves formulas are correct.
#   TEST 3 (cascade):   type a NEW user override into an LDF cell, recalc, and confirm
#                       CDF -> Ultimate -> IBNR all move to the new Python-expected number.
#                       Proves the live North-Star override actually works.
#
# Run:  python poc1_verify.py   (Excel must be closed)

import os
import pathlib
import sys
import time

from openpyxl import load_workbook

HERE = pathlib.Path(__file__).parent
XLSX = (HERE / "poc1.xlsx").resolve()

TOL = 0.01

def approx(a, b):
    if a is None or b is None:
        return a is None and b is None
    return abs(float(a) - float(b)) <= TOL + 1e-6 * max(abs(float(a)), abs(float(b)), 1)

# Re-derive Python ground truth from the builder so the two stay in sync.
import poc1_build as P


def test1_openpyxl_cache():
    print("\n=== TEST 1: openpyxl data_only reads cached values (script-7 gate) ===")
    wb = load_workbook(str(XLSX), data_only=True)
    ws = wb["CL Paid"]
    # Per-AY rows start at excel row 10 (0-based 9): A=AY,B=age,C=actual,D=cdf,E=ult,F=ibnr
    first = 10
    ok = True
    for i, ay in enumerate(P.AYS):
        r = first + i
        cdf  = ws.cell(r, 4).value
        ult  = ws.cell(r, 5).value
        ibnr = ws.cell(r, 6).value
        exp = P.CACHED[ay]
        row_ok = approx(cdf, exp["cdf"]) and approx(ult, exp["ult"]) and approx(ibnr, exp["ibnr"])
        ok &= row_ok
        flag = "OK " if row_ok else "FAIL"
        print(f"  [{flag}] AY{ay}: cdf={cdf!r:>20} ult={ult!r:>12} ibnr={ibnr!r:>12}")
        if cdf is None:
            print("        ^ cached value is None -> openpyxl/script-7 would break")
    print("  RESULT:", "PASS" if ok else "FAIL")
    return ok


def _excel():
    import win32com.client
    xl = win32com.client.DispatchEx("Excel.Application")
    for _ in range(10):
        try:
            xl.Visible = False
            xl.DisplayAlerts = False
            break
        except Exception:
            time.sleep(0.5)
    return xl


def test2_excel_recalc():
    print("\n=== TEST 2: Excel recalc matches cached values (correctness oracle) ===")
    xl = _excel()
    ok = True
    try:
        wb = xl.Workbooks.Open(str(XLSX))
        xl.CalculateFullRebuild()
        ws = wb.Sheets("CL Paid")
        first = 10
        for i, ay in enumerate(P.AYS):
            r = first + i
            cdf  = ws.Cells(r, 4).Value
            ult  = ws.Cells(r, 5).Value
            ibnr = ws.Cells(r, 6).Value
            exp = P.CACHED[ay]
            row_ok = approx(cdf, exp["cdf"]) and approx(ult, exp["ult"]) and approx(ibnr, exp["ibnr"])
            ok &= row_ok
            print(f"  [{'OK ' if row_ok else 'FAIL'}] AY{ay}: excel cdf={cdf:.4f} ult={ult:,.0f} ibnr={ibnr:,.0f}  (py ult={exp['ult']:,.0f})")
        # total ibnr cell F15 (excel row 15)
        tot = ws.Cells(15, 6).Value
        tot_ok = approx(tot, P.TOTAL_IBNR_CACHED)
        ok &= tot_ok
        print(f"  [{'OK ' if tot_ok else 'FAIL'}] Total IBNR: excel={tot:,.2f}  py={P.TOTAL_IBNR_CACHED:,.2f}")
        wb.Close(SaveChanges=False)
    finally:
        xl.Quit()
    print("  RESULT:", "PASS" if ok else "FAIL")
    return ok


def test3_live_override():
    print("\n=== TEST 3: live override cascades LDF -> CDF -> Ultimate -> IBNR ===")
    # We will type a user override for the 24->36 interval (column C, row 5),
    # value 1.30 (AI was 1.20). Then recalc in Excel and compare to a fresh
    # Python expectation that includes BOTH the pre-existing 12->24=1.40 override
    # AND this new 24->36=1.30 override.
    new_user = dict(P.USER_LDF)   # {12:1.40}
    new_user[24] = 1.30

    def eff(age):
        return new_user.get(age, P.AI_LDF[age])
    expected = P.py_expected(eff)
    exp_total = sum(v["ibnr"] for v in expected.values())

    xl = _excel()
    ok = True
    try:
        wb = xl.Workbooks.Open(str(XLSX))
        ws = wb.Sheets("CL Paid")
        # User Override row is excel row 5. Interval 24->36 is column C (3).
        ws.Cells(5, 3).Value = 1.30
        xl.CalculateFullRebuild()
        first = 10
        for i, ay in enumerate(P.AYS):
            r = first + i
            ibnr = ws.Cells(r, 6).Value
            cdf  = ws.Cells(r, 4).Value
            exp = expected[ay]
            row_ok = approx(ibnr, exp["ibnr"]) and approx(cdf, exp["cdf"])
            ok &= row_ok
            print(f"  [{'OK ' if row_ok else 'FAIL'}] AY{ay}: new cdf={cdf:.4f} ibnr={ibnr:,.0f}  (py expects ibnr={exp['ibnr']:,.0f})")
        tot = ws.Cells(15, 6).Value
        tot_ok = approx(tot, exp_total)
        ok &= tot_ok
        print(f"  [{'OK ' if tot_ok else 'FAIL'}] Total IBNR after override: excel={tot:,.0f}  py={exp_total:,.0f}")
        print(f"        (was {P.TOTAL_IBNR_CACHED:,.0f} before the 24->36 override)")
        wb.Close(SaveChanges=False)   # discard the edit; file stays pristine
    finally:
        xl.Quit()
    print("  RESULT:", "PASS" if ok else "FAIL")
    return ok


if __name__ == "__main__":
    if not XLSX.exists():
        sys.exit("poc1.xlsx not found — run poc1_build.py first")
    r1 = test1_openpyxl_cache()
    r2 = test2_excel_recalc()
    r3 = test3_live_override()
    print("\n" + "=" * 60)
    print(f"TEST 1 (openpyxl cache) : {'PASS' if r1 else 'FAIL'}")
    print(f"TEST 2 (Excel recalc)   : {'PASS' if r2 else 'FAIL'}")
    print(f"TEST 3 (live override)  : {'PASS' if r3 else 'FAIL'}")
    sys.exit(0 if (r1 and r2 and r3) else 1)
