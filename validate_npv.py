"""Independent Python cross-check of capstone_npv_calculator.xlsx.

Reads the inputs straight from the workbook's Inputs sheet, recomputes the
full DCF table, equipment costs, IRR and sensitivities from first principles
in Python, recalculates the workbook with LibreOffice, and compares:
  (a) each Excel value against the Python reference (tolerance 0.01%);
  (b) each Excel value against the report's printed values (tolerance 0.1%,
      because the report's printed values are rounded);
  (c) the workbook's own PASS/FAIL flags in the DCF check block.
Prints PASS/FAIL per check.

Report source: CENG 124B final report, Group B07, SPR 2026 — economics p.19,
fixed-capital method p.40, equipment table and NPV table pp.41-42.

Usage:  python3 validate_npv.py [path/to/capstone_npv_calculator.xlsx]
"""
import math
import os
import subprocess
import sys
import tempfile

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
XLSX = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "capstone_npv_calculator.xlsx")

# ------------------------------------------------------------------ inputs
wb_in = openpyxl.load_workbook(XLSX, data_only=True)
inp = wb_in["Inputs"]
FCI = inp["B4"].value
GP = inp["B5"].value
TAX = inp["B6"].value
DISC = inp["B7"].value
LIFE = int(inp["B8"].value)
CONSTR = int(inp["B9"].value)
MACRS = [inp.cell(row=13 + i, column=3).value for i in range(6)]
SPEND = {int(inp.cell(row=22 + i, column=2).value): inp.cell(row=22 + i, column=3).value
         for i in range(5)}

# ------------------------------------------------------- Python reference
YEARS = list(range(0, 21))  # DCF table runs years 0..20

def dcf_series(gp_annual):
    """Full DCF series for a given annual gross profit (MM$/yr)."""
    rows = []
    ti_prev = 0.0
    cumpv = 0.0
    for t in YEARS:
        operating = CONSTR < t <= CONSTR + LIFE
        gp = gp_annual if operating else 0.0
        k = t - CONSTR
        depr = FCI * MACRS[k - 1] if (operating and 1 <= k <= len(MACRS)) else 0.0
        ti = gp - depr
        taxes = 0.0 if (t == 0 or t > CONSTR + LIFE) else TAX * ti_prev
        spend = SPEND.get(t, 0.0)
        cf = gp - taxes - spend
        df = 1.0 / (1.0 + DISC) ** t
        pv = cf * df
        cumpv += pv
        rows.append(dict(year=t, gp=gp, depr=depr, ti=ti, taxes=taxes,
                         spend=spend, cf=cf, df=df, pv=pv, cumpv=cumpv))
        ti_prev = ti
    return rows

rows = dcf_series(GP)
npv = sum(r["pv"] for r in rows)
total_cf = sum(r["cf"] for r in rows)
op_inflows = sum(r["cf"] for r in rows if CONSTR < r["year"] <= CONSTR + LIFE)
avg_cf = op_inflows / LIFE
total_gp = sum(r["gp"] for r in rows)
total_taxes = sum(r["taxes"] for r in rows)
total_depr = sum(r["depr"] for r in rows)
total_spend = sum(r["spend"] for r in rows)
breakeven = next(r["year"] for r in rows if r["cumpv"] > 0)

def npv_at_rate(rate):
    return sum(r["cf"] / (1.0 + rate) ** r["year"] for r in rows)

def npv_at_gp(factor):
    return sum(r["pv"] for r in dcf_series(GP * factor))

def irr_bisect(lo=0.0, hi=10.0, tol=1e-12):
    def f(rate):
        return sum(r["cf"] / (1.0 + rate) ** r["year"] for r in rows)
    flo, fhi = f(lo), f(hi)
    assert flo > 0 and fhi < 0, "IRR bracket does not straddle zero"
    for _ in range(200):
        mid = (lo + hi) / 2
        if f(mid) > 0:
            lo = mid
        else:
            hi = mid
        if hi - lo < tol:
            break
    return (lo + hi) / 2

irr_py = irr_bisect()

# equipment costs (report Figure 6, p.41)
equip = [
    ("Reactor", 53000, 28000, 0.8, 18, 335732.697),
    ("Scrubber", 10000, 29, 0.85, 29075, 190463.661),
    ("Flash", 10000, 29, 0.85, 6592, 61116.6774),
    ("LPC vessel", 10000, 29, 0.85, 30495, 197928.367),
    ("LPC Trays", 110, 380, 1.8, 3.83, 4371.29293),
    ("HPC vessel", 10000, 29, 0.85, 2291, 30817.0566),
    ("HPC Trays", 110, 380, 1.8, 0.63, 275.423264),
]
ce_py = {name: a + b * s ** n for name, a, b, n, s, _ in equip}

# report's printed per-year values (NPV table, p.42) for the years it covers
report_years = {
    0:  dict(cf=-0.2575, pv=-0.2575),
    1:  dict(cf=-3.6024087, pv=-3.2164364),
    2:  dict(cf=-3.1741058, pv=-2.5303777),
    3:  dict(cf=37.6, pv=26.7629373),
    4:  dict(cf=29.9561686, pv=19.0376867),
    5:  dict(cf=30.1074698, pv=17.0837869),
    6:  dict(cf=29.9460819, pv=15.171617),
    7:  dict(cf=29.8492491, pv=13.5022844),
    8:  dict(cf=29.8492491, pv=12.0556111),
    9:  dict(cf=29.7766246, pv=10.7377493),
    10: dict(cf=29.704, pv=9.56389302),
    11: dict(cf=29.704, pv=8.5391902),
    12: dict(cf=29.704, pv=7.62427696),
}
report_checks = {
    "NPV (MM$)": 134.074719,
    "Total undiscounted cash flow (MM$)": 299.162828,
    "Operating cash inflows, years 3–12 (MM$)": 306.196843,
    "Average annual cash flow (MM$/yr)": 30.6196843,
    "Total gross profit (MM$)": 376,
    "Total taxes paid (MM$)": 69.8031569,
    "Total depreciation (MM$)": 6.00401458,
    "Total capital spend (MM$)": 7.0340145,
    "Breakeven year": 3,
}
py_checks = {
    "NPV (MM$)": npv,
    "Total undiscounted cash flow (MM$)": total_cf,
    "Operating cash inflows, years 3–12 (MM$)": op_inflows,
    "Average annual cash flow (MM$/yr)": avg_cf,
    "Total gross profit (MM$)": total_gp,
    "Total taxes paid (MM$)": total_taxes,
    "Total depreciation (MM$)": total_depr,
    "Total capital spend (MM$)": total_spend,
    "Breakeven year": breakeven,
}

# ------------------------------------------- recalculate workbook (LibreOffice)
tmpdir = tempfile.mkdtemp(prefix="npv_recalc_")
profile = os.path.join(tmpdir, "lo_profile")
cmd = ["soffice", "--headless", "--norestore",
       "-env:UserInstallation=file://" + profile,
       "--convert-to", "xlsx", "--outdir", tmpdir, XLSX]
r = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
recalc = os.path.join(tmpdir, os.path.basename(XLSX))
if r.returncode != 0 or not os.path.exists(recalc):
    print("ERROR: LibreOffice recalculation failed")
    print(r.stdout)
    print(r.stderr)
    sys.exit(1)

wb_xl = openpyxl.load_workbook(recalc, data_only=True)
dc = wb_xl["DCF"]
fc = wb_xl["FCI build-up"]
rs = wb_xl["Results"]

# ------------------------------------------------------------------- compare
REL_PY = 0.0001   # 0.01% Excel-vs-Python
REL_REP = 0.001   # 0.1%  Excel-vs-report (printed values are rounded)
npass = nfail = 0


def check(label, xl, py, tol, ref_label="Python"):
    global npass, nfail
    if xl is None:
        print(f"{label:52s} {'MISSING':>14s} {py:14.6g} {'':>9s}  FAIL (not found)")
        nfail += 1
        return
    if isinstance(xl, str):
        print(f"{label:52s} {xl:>14s} {py:14.6g} {'':>9s}  FAIL (formula error)")
        nfail += 1
        return
    if py == 0:
        diff, ok = abs(xl - py), abs(xl - py) <= 1e-9
        diff_s = f"{diff:.2g}"
    else:
        diff = (xl - py) / py
        ok = abs(diff) <= tol
        diff_s = f"{diff * 100:+.4f}%"
    print(f"{label:52s} {xl:14.6g} {py:14.6g} {diff_s:>9s}  {'PASS' if ok else 'FAIL'}  [{ref_label}]")
    if ok:
        npass += 1
    else:
        nfail += 1


print("=== DCF table, Excel vs Python (years 0-12, the report's horizon) ===")
print(f"{'Quantity':52s} {'Excel':>14s} {'Python':>14s} {'diff':>9s}  result")
for k in range(13):
    r = rows[k]
    xr = 4 + k
    check(f"Year {k} cash flow", dc.cell(row=xr, column=7).value, r["cf"], REL_PY)
    check(f"Year {k} present value", dc.cell(row=xr, column=9).value, r["pv"], REL_PY)
print("=== DCF table, years 13-20 (report defaults: all zero) ===")
for k in range(13, 21):
    r = rows[k]
    xr = 4 + k
    check(f"Year {k} cash flow", dc.cell(row=xr, column=7).value, r["cf"], REL_PY)
    check(f"Year {k} present value", dc.cell(row=xr, column=9).value, r["pv"], REL_PY)

print("=== Headline checks, Excel vs Python and vs report ===")
labels = list(report_checks.keys())
for i, label in enumerate(labels):
    xr = 29 + i
    xl_val = dc.cell(row=xr, column=3).value
    check(label + " [vs Python]", xl_val, py_checks[label], REL_PY)
    check(label + " [vs report]", xl_val, report_checks[label], REL_REP, ref_label="report")

print("=== Per-year cash flow / PV vs report printed values (0.1%) ===")
for t, rep in report_years.items():
    xr = 4 + t
    check(f"Year {t} cash flow [vs report]", dc.cell(row=xr, column=7).value, rep["cf"], REL_REP, "report")
    check(f"Year {t} present value [vs report]", dc.cell(row=xr, column=9).value, rep["pv"], REL_REP, "report")

print("=== Equipment costs Ce = a + b*S^n, Excel vs Python and vs report ===")
for i, (name, a, b, n, s, rep) in enumerate(equip):
    xr = 5 + i
    check(f"Ce {name} [vs Python]", fc.cell(row=xr, column=6).value, ce_py[name], REL_PY)
    check(f"Ce {name} [vs report]", fc.cell(row=xr, column=6).value, rep, REL_REP, "report")

print("=== Results sheet ===")
check("NPV", rs["B5"].value, npv, REL_PY)
check("NPV [vs report]", rs["B5"].value, 134.074719, REL_REP, "report")
check("IRR", rs["B6"].value, irr_py, 0.001)
for i, rate in enumerate([0.08, 0.10, 0.12, 0.14, 0.16]):
    check(f"NPV at discount rate {rate:.0%}", rs.cell(row=21 + i, column=2).value,
          npv_at_rate(rate), REL_PY)
check("NPV at 90% gross profit", rs["B30"].value, npv_at_gp(0.9), REL_PY)
check("NPV at 110% gross profit", rs["B32"].value, npv_at_gp(1.1), REL_PY)

print("=== Workbook's own check-block flags ===")
for i, label in enumerate(labels):
    xr = 29 + i
    flag = dc.cell(row=xr, column=5).value
    ok = flag == "PASS"
    print(f"{label:52s} {'':>14s} {'':>14s} {'':>9s}  {flag}  {'PASS' if ok else 'FAIL'}")
    if ok:
        npass += 1
    else:
        nfail += 1
fci_flag = fc["C22"].value
print(f"{'Inputs FCI = printed CFC':52s} {'':>14s} {'':>14s} {'':>9s}  {fci_flag}  "
      f"{'PASS' if fci_flag == 'PASS' else 'FAIL'}")
if fci_flag == "PASS":
    npass += 1
else:
    nfail += 1

print("-" * 100)
print(f"Python reference: NPV = {npv:.6f} MM$, IRR = {irr_py:.4%}, "
      f"breakeven year {breakeven}, total CF = {total_cf:.6f} MM$")
print(f"NPV at 8/10/12/14/16%: " + ", ".join(f"{npv_at_rate(rt):.2f}" for rt in [0.08, 0.10, 0.12, 0.14, 0.16]))
print(f"NPV at 90%/110% gross profit: {npv_at_gp(0.9):.4f} / {npv_at_gp(1.1):.4f} MM$")
print(f"{npass} passed, {nfail} failed")
if nfail == 0:
    print("ALL CHECKS PASSED — Excel, Python and the report agree.")
    sys.exit(0)
sys.exit(1)
