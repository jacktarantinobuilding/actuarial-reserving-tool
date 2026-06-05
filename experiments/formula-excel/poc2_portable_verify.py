# POC-2: PORTABLE formula verification with the pure-Python `formulas` library.
#
# The prior attempt verified formulas with win32com (Windows + Excel only). For a
# distributable tool we need formula-correctness checks that run on any OS with no
# Excel. This tests whether `formulas` can load poc1.xlsx, recalc it, and return
# values matching our Python cached values — covering IF(), SUM(), and the `Tail`
# defined name.
#
# Run:  python poc2_portable_verify.py

import pathlib
import sys
import warnings
warnings.filterwarnings("ignore")

import formulas
import poc1_build as P

HERE = pathlib.Path(__file__).parent
XLSX = (HERE / "poc1.xlsx").resolve()
TOL = 0.01

def approx(a, b):
    try:
        return abs(float(a) - float(b)) <= TOL + 1e-6 * max(abs(float(a)), abs(float(b)), 1)
    except (TypeError, ValueError):
        return False

def cell(solution, sheet, a1):
    """Pull a recalculated value out of the formulas solution dict.
    Key format observed: '[poc1.xlsx]CL PAID'!D10  (filename original case, sheet upper)."""
    key = f"'[{XLSX.name}]{sheet.upper()}'!{a1}"
    val = solution.get(key)
    # formulas returns numpy/ranges; unwrap scalars
    try:
        return val.value[0, 0]
    except Exception:
        return val

def main():
    if not XLSX.exists():
        sys.exit("poc1.xlsx not found — run poc1_build.py first")
    print("Loading + recalculating poc1.xlsx with pure-Python `formulas` (no Excel)...")
    xl_model = formulas.ExcelModel().loads(str(XLSX)).finish()
    sol = xl_model.calculate()

    # Discover the exact key format once (helps debugging across versions).
    sample_keys = [k for k in sol if "CL PAID" in k.upper()][:3]
    print("  sample solution keys:", sample_keys)

    ok = True
    first = 10
    for i, ay in enumerate(P.AYS):
        r = first + i
        cdf  = cell(sol, "CL Paid", f"D{r}")
        ult  = cell(sol, "CL Paid", f"E{r}")
        ibnr = cell(sol, "CL Paid", f"F{r}")
        exp = P.CACHED[ay]
        row_ok = approx(cdf, exp["cdf"]) and approx(ult, exp["ult"]) and approx(ibnr, exp["ibnr"])
        ok &= row_ok
        print(f"  [{'OK ' if row_ok else 'FAIL'}] AY{ay}: cdf={cdf} ult={ult} ibnr={ibnr}  (py ult={exp['ult']:.1f})")

    tot = cell(sol, "CL Paid", "F15")
    tot_ok = approx(tot, P.TOTAL_IBNR_CACHED)
    ok &= tot_ok
    print(f"  [{'OK ' if tot_ok else 'FAIL'}] Total IBNR: formulas={tot}  py={P.TOTAL_IBNR_CACHED:.2f}")
    print("\n  RESULT:", "PASS — portable verification works without Excel" if ok else "FAIL")
    return 0 if ok else 1

if __name__ == "__main__":
    sys.exit(main())
