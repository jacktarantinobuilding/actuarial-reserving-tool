# POC-1: self-contained formula-driven chain-ladder cascade.
#
# Goal: prove the North-Star cascade (LDF -> CDF -> Ultimate -> IBNR) works inside
# ONE workbook with ZERO cross-workbook references, every formula carrying a cached
# value (so openpyxl data_only and script 7 still read real numbers), plus a
# live "User override" column using =IF(User<>"",User,AI).
#
# This is deliberately a realistic mini chain-ladder, not a toy: 5 accident years,
# ages 12..60, a tail, selected LDFs, an override lane, and IBNR totals.
#
# Run:  python poc1_build.py    -> writes poc1.xlsx

import xlsxwriter

OUT = "poc1.xlsx"

# ── Toy-but-real chain ladder data ────────────────────────────────────────────
# Accident years, their current age (latest diagonal), and latest cumulative paid.
AYS = [2020, 2021, 2022, 2023, 2024]
AGES = [12, 24, 36, 48, 60]                 # development ages (months)
CURRENT_AGE = {2020: 60, 2021: 48, 2022: 36, 2023: 24, 2024: 12}
LATEST_ACTUAL = {2020: 9_800, 2021: 8_600, 2022: 7_100, 2023: 5_200, 2024: 2_900}

# AI-selected age-to-age LDFs for each development interval, plus tail.
# interval i is "AGES[i] -> AGES[i+1]"; last age (60) develops only via tail.
AI_LDF = {12: 1.50, 24: 1.20, 36: 1.10, 48: 1.05}   # 4 intervals for 5 ages
TAIL = 1.02

# A pretend "user override" the actuary typed for one LDF, to demo the lane.
# (Leave others blank.) Override the 12->24 factor down from 1.50 to 1.40.
USER_LDF = {12: 1.40}


# ── Python ground-truth cascade (also used as the cached values) ──────────────
def effective_ldf(age):
    return USER_LDF.get(age, AI_LDF[age])

def cdf_from_age(age, ldf_source):
    """CDF to ultimate from a given development age = product of remaining LDFs * tail."""
    cdf = TAIL
    for a in AGES[:-1]:           # intervals start at each age except the last
        if a >= age:
            cdf *= ldf_source(a)
    return cdf

def py_expected(ldf_source):
    rows = {}
    for ay in AYS:
        age = CURRENT_AGE[ay]
        cdf = cdf_from_age(age, ldf_source)
        actual = LATEST_ACTUAL[ay]
        ult = actual * cdf
        ibnr = ult - actual
        rows[ay] = dict(age=age, actual=actual, cdf=cdf, ult=ult, ibnr=ibnr)
    return rows

# Cached values are computed with the EFFECTIVE ldf (AI overlaid with any user input),
# because that is what Excel will display after recalc.
CACHED = py_expected(effective_ldf)
TOTAL_IBNR_CACHED = sum(r["ibnr"] for r in CACHED.values())


# ── Build the workbook ────────────────────────────────────────────────────────
wb = xlsxwriter.Workbook(OUT, {"use_future_functions": True})
ws = wb.add_worksheet("CL Paid")

f_title  = wb.add_format({"bold": True, "font_size": 13})
f_hdr    = wb.add_format({"bold": True, "bg_color": "#1F4E78", "font_color": "white", "border": 1, "align": "center"})
f_lbl    = wb.add_format({"bold": True, "border": 1})
f_ai     = wb.add_format({"bg_color": "#FFF2CC", "border": 1, "num_format": "0.000"})   # AI input (yellow)
f_user   = wb.add_format({"bg_color": "#DDEBF7", "border": 1, "num_format": "0.000"})   # user input (blue, editable)
f_calc   = wb.add_format({"border": 1, "num_format": "0.000"})                          # derived factor
f_money  = wb.add_format({"border": 1, "num_format": "#,##0"})
f_money_b= wb.add_format({"border": 1, "num_format": "#,##0", "bold": True})

# Defined name for tail so CDF formulas read cleanly and survive row shifts.
# Put tail in a parking cell H2 and name it.
ws.write("G2", "Tail", f_lbl)
ws.write_number("H2", TAIL, f_calc)
wb.define_name("Tail", "='CL Paid'!$H$2")

ws.write("A1", "POC-1  Chain Ladder — Paid (self-contained, formula-driven)", f_title)

# ── LDF selection block ───────────────────────────────────────────────────────
# Row 3 header: blank, then interval labels
# Row 4: AI Selected LDF (yellow input)
# Row 5: User Override  (blue input, blank unless typed)
# Row 6: Effective LDF  = IF(User<>"",User,AI)
intervals = AGES[:-1]                          # 12,24,36,48
LDF_COL0 = 1                                   # column B is first interval
ws.write(2, 0, "Interval", f_hdr)
for j, a in enumerate(intervals):
    ws.write(2, LDF_COL0 + j, f"{a}-{a+12}", f_hdr)
ws.write(2, LDF_COL0 + len(intervals), "Tail", f_hdr)

ws.write(3, 0, "AI Selected LDF", f_lbl)
ws.write(4, 0, "User Override", f_lbl)
ws.write(5, 0, "Effective LDF", f_lbl)

# helper to map interval index -> column letter
def col(idx):
    return xlsxwriter.utility.xl_col_to_name(idx)

for j, a in enumerate(intervals):
    c = LDF_COL0 + j
    cl = col(c)
    ws.write_number(3, c, AI_LDF[a], f_ai)                         # AI selected
    if a in USER_LDF:
        ws.write_number(4, c, USER_LDF[a], f_user)                 # user override
    else:
        ws.write_blank(4, c, None, f_user)                         # blank, editable
    # Effective = IF(User<>"", User, AI)  — cached to the effective value
    eff_cached = effective_ldf(a)
    ws.write_formula(5, c, f'=IF({cl}5<>"",{cl}5,{cl}4)', f_calc, eff_cached)
# tail column on the effective row just echoes the named tail
tail_c = LDF_COL0 + len(intervals)
ws.write_formula(5, tail_c, "=Tail", f_calc, TAIL)

EFF_ROW = 6   # 1-based Excel row of the Effective LDF line (row index 5 -> excel row 6)

# ── Per-AY cascade table ──────────────────────────────────────────────────────
tbl_top = 8
headers = ["Accident Year", "Current Age", "Latest Actual", "CDF", "Ultimate", "IBNR"]
for j, h in enumerate(headers):
    ws.write(tbl_top, j, h, f_hdr)

# Build CDF formula per AY: product of effective LDFs for intervals with age>=current * Tail.
# Effective LDFs live on row EFF_ROW, columns B.. for each interval.
def cdf_formula(current_age):
    parts = []
    for j, a in enumerate(intervals):
        if a >= current_age:
            parts.append(f"{col(LDF_COL0 + j)}{EFF_ROW}")
    parts.append("Tail")
    return "=" + "*".join(parts) if parts else "=Tail"

first_data = tbl_top + 1
for i, ay in enumerate(AYS):
    r = first_data + i
    er = r + 1                         # excel 1-based row
    cv = CACHED[ay]
    ws.write_number(r, 0, ay, f_lbl)
    ws.write_number(r, 1, cv["age"], f_calc)
    ws.write_number(r, 2, cv["actual"], f_money)        # static actual (latest diagonal)
    ws.write_formula(r, 3, cdf_formula(cv["age"]), f_calc, cv["cdf"])           # CDF
    ws.write_formula(r, 4, f"=C{er}*D{er}", f_money, cv["ult"])                 # Ultimate = Actual*CDF
    ws.write_formula(r, 5, f"=E{er}-C{er}", f_money, cv["ibnr"])               # IBNR = Ult-Actual

# Totals row
tot_r = first_data + len(AYS)
etop = first_data + 1
ebot = first_data + len(AYS)
ws.write(tot_r, 0, "Total", f_lbl)
ws.write_formula(tot_r, 4, f"=SUM(E{etop}:E{ebot})", f_money_b, sum(r["ult"] for r in CACHED.values()))
ws.write_formula(tot_r, 5, f"=SUM(F{etop}:F{ebot})", f_money_b, TOTAL_IBNR_CACHED)

ws.set_column(0, 0, 16)
ws.set_column(1, 5, 14)

wb.close()
print(f"Wrote {OUT}")
print(f"Python cached Total IBNR = {TOTAL_IBNR_CACHED:,.2f}")
for ay in AYS:
    c = CACHED[ay]
    print(f"  AY{ay}: age={c['age']:>2}  actual={c['actual']:>6,}  CDF={c['cdf']:.4f}  ult={c['ult']:>9,.0f}  ibnr={c['ibnr']:>8,.0f}")
