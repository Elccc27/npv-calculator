# Capstone NPV / DCF Calculator — CENG 124B IPA Production Plant

A reusable discounted-cash-flow model in Excel that reproduces the economic
evaluation in Ella's CENG 124B final report (Group B07, SPR 2026), and can be
re-pointed at another project by changing the inputs alone.

## Files

| File | What it is |
|---|---|
| `capstone_npv_calculator.xlsx` | The model (Inputs, DCF, FCI build-up, Results) |
| `validate_npv.py` | Independent Python recomputation of the full DCF table, equipment costs, IRR and sensitivities, compared against both the Excel values and the report's printed values |
| `README.md` | This file |

## Source

CENG 124B final report, Group B07, SPR 2026 (Gradescope print
`submission_416061622_0_s2ty.pdf` in the workspace). Economics text p.19;
fixed-capital method p.40 (Eqs. 9–11); equipment-cost table and NPV table
pp.41–42. Report values used as the model defaults:

| Input | Value |
|---|---|
| Fixed capital investment (FCI) | $6.00401458M |
| Gross profit | $37.6M per operating year |
| Project life | 10 operating years + 2 years installation/construction (no operation) |
| MACRS recovery period | 5 years (20%, 32%, 19.2%, 11.52%, 11.52%, 5.76%) |
| Corporate tax rate | 21% |
| Discount (interest) rate | 12% |
| Capital spend | Year 0: $0.2575M, year 1: $3.6024087M, year 2: $3.1741058M |

## Method

- **DCF table (years 0–20).** Year, Gross Profit, Depreciation, Taxable Income,
  Taxes Paid, Capital Spend, Cash Flow, Discount Factor, Present Value,
  Cumulative PV. Every result cell is a live Excel formula linked to Inputs.
  The table runs to year 20 so a longer project life can be modeled from
  Inputs alone; with the report defaults, years 13–20 are all zero.
- **Operating years** are the years *after* the construction years, up to
  construction + life (with the defaults, years 3–12). Gross profit is earned
  only in those years.
- **Depreciation** is MACRS on the FCI, starting in the first operating year
  (year 3 with the defaults) and running 6 years (years 3–8). It totals the FCI.
- **Taxable Income = Gross Profit − Depreciation.**
- **Taxes Paid in year t = 21% × Taxable Income of year t−1 (one-year lag).**
  This is how the report's table works: year 3 taxes are 0, year 4 taxes are
  21% of year 3's taxable income ($7.64383139M), and so on. It is reproduced
  as printed, not "corrected" to same-year taxation.
- **Cash Flow = Gross Profit − Taxes Paid − Capital Spend** (in construction
  years this is just the negative capital spend).
- **Discount Factor = 1/(1.12)^t; Present Value = Cash Flow × Discount Factor.**
- **NPV** is the sum of present values. **Breakeven year** is the first year
  cumulative PV turns positive. **IRR** is Excel's IRR on the cash-flow
  series (years 0–20) — it is **not in the report** and is labeled as such.
- **Sensitivities (Results sheet, live formulas):** NPV at discount rates 8%,
  10%, 12%, 14%, 16%, and NPV at gross profit ±10% (recomputed cash flows,
  not a scaling of NPV).

## How closely the workbook reproduces the report

All 9 headline check values on the DCF sheet show PASS at a 0.1% tolerance
(the report's printed values are rounded), and every per-year cash flow and
present value for years 0–12 matches the printed NPV table. `validate_npv.py`
compares all of these plus the equipment costs against an independent Python
recomputation: **120 checks, 0 failures**.

| Check value | Report (as printed) | Workbook |
|---|---|---|
| NPV | $134.074719M | $134.074719M |
| Total undiscounted cash flow | $299.162828M | $299.162829M |
| Operating cash inflows (years 3–12) | $306.196843M | $306.196843M |
| Average annual cash flow | $30.6196843M/yr | $30.6196843M/yr |
| Total gross profit | $376M | $376M |
| Total taxes paid | $69.8031569M | $69.803157M |
| Total depreciation | $6.00401458M | $6.00401458M |
| Total capital spend | $7.0340145M | $7.0340145M |
| Breakeven year | 3 | 3 |

Computed here, not in the report: IRR ≈ 209.36%; NPV at 8/10/12/14/16% =
$171.65M / $151.35M / $134.07M / $119.29M / $106.58M; NPV at 90%/110% gross
profit = $120.13M / $148.02M.

## Two quirks in the report, reproduced as printed

1. **Capital spend vs FCI.** The capital-spend schedule (years 0–2) sums to
   $7.0340145M, which is $1.03M MORE than the FCI of $6.00401458M. The report
   does not itemize the difference. The yearly spend numbers are reproduced
   exactly as printed and are not forced to sum to the FCI. Hypothesis only,
   not a report fact: the extra $1.03M may be working capital.
2. **FCI intermediates do not reconcile.** The report's Figure 6 table prints
   Ce = 1.0309091, C = 3.29890911, ISBL = 10.8864001, CFC = 6.00401458 (MM$),
   but the individual equipment costs (Ce = a + b·S^n, all reproduced by live
   formulas and matching the printed values) sum to $0.8207M, not the printed
   Ce of $1.0309M, and CFC is smaller than ISBL. The factor values
   (fp, fm, fer, fel, fi, fc, fs, fl, F, CS, OS, D&E, X) are not printed in
   the report, so no reconciliation is attempted and none is invented. The
   DCF uses the final printed CFC = $6.00401458M as the FCI.

## Honest caveat

The report's FCI of about $6M is low for a 40,000 MT/yr plant — the grader's
comment #9 questioned whether it is reasonable — and that small capital base
against ~$30M/yr of cash flow is why the NPV is so large ($134M) and the IRR
so high (~209%). This workbook reproduces the report's calculation faithfully;
it does **not** re-estimate the capital cost. If the FCI were re-estimated
upward, the NPV would fall sharply — try it on the Inputs sheet.

## How to reuse this model for another project

Change only the yellow cells on the Inputs sheet; everything else follows:

- **FCI, gross profit, tax rate, discount rate, operating life,
  construction years** — type the new project's values.
- **MACRS table** — replace the six recovery rates if the project uses a
  different recovery period (the DCF reads the first six rates; a longer
  schedule needs the table extended and the depreciation formula's "6"
  adjusted).
- **Capital spend schedule** — type the spend for each construction year
  (years 0–4 are provided; extend the table if construction runs longer).
- The DCF table covers years 0–20. A project with operating life above 18
  years (20 minus construction) needs more rows added to the DCF table.
- The check block at the foot of the DCF sheet compares against *this
  report's* printed values. When the inputs are changed for another project,
  those flags will (correctly) show FAIL — they test reproduction of the
  report, not the model itself. The model is verified separately by
  `validate_npv.py`, which reads whatever inputs are in the workbook.
