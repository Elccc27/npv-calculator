# Capstone NPV / DCF Calculator

I wrote the economics section of my capstone poster, so after the project I rebuilt our economic evaluation as a reusable Excel model. It reproduces the numbers in my team's report, and I can point it at another project by changing only the inputs.

## Files

- `npv_calculator.xlsx`: the model (Inputs, DCF, FCI build-up, Results)
- `validate_npv.py`: a Python script I use to recompute the DCF, equipment costs, IRR, and sensitivities, and compare them with the workbook

## My inputs

These are the values from our report, and they are the defaults in the workbook:

| Input | Value |
|---|---|
| Fixed capital investment (FCI) | $6.00401458M |
| Gross profit | $37.6M per operating year |
| Project life | 10 operating years + 2 years construction |
| MACRS recovery | 5 years (20%, 32%, 19.2%, 11.52%, 11.52%, 5.76%) |
| Tax rate | 21% |
| Discount rate | 12% |
| Capital spend | Year 0: $0.2575M, year 1: $3.6024087M, year 2: $3.1741058M |

## Method

- My DCF table runs years 0 to 20, so I can model a longer life from Inputs alone. With our defaults, years 13 to 20 are zero.
- Operating years are the years after construction, years 3 to 12 with our defaults. Gross profit only comes in those years.
- Depreciation is MACRS on the FCI, starting in the first operating year and running 6 years. It totals the FCI.
- Taxable income = gross profit - depreciation.
- Taxes in year t are 21% of taxable income in year t-1. That one-year lag is how our report table works, so I reproduced it as printed instead of changing it to same-year tax.
- Cash flow = gross profit - taxes paid - capital spend.
- Discount factor = 1/(1.12)^t. NPV is the sum of present values. Breakeven is the first year cumulative PV turns positive.
- IRR is Excel's IRR on the cash flows. It was not in our report, so I label it as my own calculation.
- Sensitivities on Results: NPV at discount rates 8% to 16%, and NPV at gross profit plus/minus 10%, with cash flows recomputed, not just scaled.

## How well it matches our report

All 9 headline checks pass at 0.1% tolerance, and every per-year cash flow and present value for years 0 to 12 matches our printed table. My Python check runs 120 comparisons with 0 failures.

| Check value | Our report | My workbook |
|---|---|---|
| NPV | $134.074719M | $134.074719M |
| Total undiscounted cash flow | $299.162828M | $299.162829M |
| Operating cash inflows (years 3-12) | $306.196843M | $306.196843M |
| Average annual cash flow | $30.6196843M/yr | $30.6196843M/yr |
| Total gross profit | $376M | $376M |
| Total taxes paid | $69.8031569M | $69.803157M |
| Total depreciation | $6.00401458M | $6.00401458M |
| Total capital spend | $7.0340145M | $7.0340145M |
| Breakeven year | 3 | 3 |

Numbers I computed myself, not from our report: IRR about 209.36%. NPV at 8/10/12/14/16% discount rate is $171.65M / $151.35M / $134.07M / $119.29M / $106.58M. NPV at 90% and 110% gross profit is $120.13M and $148.02M.

## Two things in our report I want to be honest about

1. **Capital spend is bigger than FCI.** Our spend schedule adds up to $7.034M, which is $1.03M more than our FCI of $6.004M, and we did not itemize the difference. I kept the yearly numbers as printed instead of forcing them to match. My guess is the extra may be working capital, but that is only a guess.
2. **The FCI build-up does not fully reconcile.** Our individual equipment costs add up to $0.8207M, but our printed equipment total is $1.0309M, and some intermediate values do not line up. The factor values are not printed in our report, so I did not invent a reconciliation. My DCF uses our final FCI of $6.00401458M.

Also, our FCI of about $6M is low for a 40,000 MT/yr plant. That small capital base against about $30M/yr of cash flow is why our NPV is so large and the IRR is so high. My workbook reproduces our calculation. It does not re-estimate the capital cost. If I raise the FCI on Inputs, the NPV falls fast, and I think that is the right way to show the sensitivity.

## How I reuse it

I only change the yellow cells on Inputs: FCI, gross profit, tax rate, discount rate, operating life, construction years, the MACRS rates, and the capital spend schedule. The check block at the bottom of the DCF sheet compares against our capstone report, so when I change inputs for another project those flags will show FAIL. That is correct. They test whether I reproduced our report, not whether the model works. My Python script checks the model itself with whatever inputs are in the workbook.
