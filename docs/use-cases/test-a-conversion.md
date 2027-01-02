# Test a Roth conversion

**Goal:** see what moving traditional savings to a Roth IRA costs in one year, and what it changes over the whole plan.

## Before you start

Your plan must be up to date, with at least one retirement year and some traditional savings. A conversion is taxed as income in its year. It can also lower a Marketplace credit, and raise the Medicare surcharge two years later.

New to a term? See the [glossary](../glossary.md).

## Steps

**First, compare one year.**

1. On **Income_Targeting**, enter the age to compare in **B5**. Enter **0** for the first retirement year.
2. Under **2. Roth conversion to test**, in **B21**, enter an amount in dollars of that year.
3. On **Summary**, choose **Calculate plan**. It updates the plan and this comparison.
4. On **Income_Targeting**, compare **Active plan** with **Requested scenario**: tax, healthcare, withdrawals and any shortfall. The comparison never changes your plan.
5. Choose **Open conversion detail** to see a range of amounts, or **View conversion charts**.

**Then test it over the whole plan.**

6. Save the report. On **Planning Metrics**, write down **After-tax net worth at end (future dollars)**.
7. Change the amount to today's dollars. Divide by the price index of that year:

   $`C_{\text{today}} = \dfrac{C_t}{(1+\pi)^{\,t}}`$

   Here $`C_t`$ is the amount you tested, $`\pi`$ is your inflation rate and $`t`$ is the number of years after the opening year. With 2.5% inflation, $10,000 in year 20 is $6,103 today.
8. On **Plan Inputs**, enter it in **Annual Roth conversion once retired** (row 89). The plan converts this amount every year from retirement to **Last conversion age (traditional owner)** (row 91), and raises it with inflation.
9. Choose **Calculate plan**. Compare the last balance on page 1, the after-tax net worth and **Tax due** on **Annual Detail** with the figures you saved.

## What you should see

**Income_Targeting** shows the extra tax for one year. **Planning Metrics** shows **Total Roth converted (future dollars)** and **After-tax net worth at end (future dollars)** for the whole plan.

## If it differs

- The conversion is smaller than you asked: the plan skips or limits a conversion it cannot pay for. With withdrawal order 2 it also stops at the **Ordinary TAXABLE income ceiling (today's $)** (row 90), which starts at $0. Enter a ceiling there, or order 2 converts nothing. With order 1 that ceiling does not limit a conversion.
- The last balance is lower but the after-tax net worth is higher: you paid tax earlier. The result depends on **Effective tax rate on the traditional balance** (row 95).
- The comparison is blank or out of date: choose **Calculate plan**.

## Next

[Compare and save](compare-and-save.md) the plan with and without conversions. [Tax rules](../model-methods.md#tax-rates-and-healthcare-credits) · [Medicare income surcharges](../model-methods.md#medicare-income-surcharges)
