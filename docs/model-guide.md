# Sheets, colors and states

Look up what each tab is for and how to read **Summary**. To do something, start from [what you want to do](README.md).

<a id="workbook-guide"></a>
<a id="start-here"></a>

## Sheets and tab colors

The color of a tab says what the sheet is for. **Appendix** repeats this list and links to the sheets after it.

| Tab color | What the sheet is for | Sheets |
| --- | --- | --- |
| Blue | Your entries | **Plan Inputs**, **Asset_Allocation**, **Fund_List**, **Income_Targeting**, **Risk_Settings** |
| Navy | Results | **Summary**, **Planning Metrics**, **Annual Detail**, **Risk Results** |
| Brown | Tax rules | **Tax_Tables** |
| Slate | Year by year | **Cash_Flow**, **Projection**, **Roth_Access**, **Healthcare**, **Checks**, **Year_Policy**, **Funding_Detail** |
| Gray | Supporting data | **Conversion Detail**, **Path_Ledger** |

**Start Here** and **Appendix** have colors of their own. Six sheets hold only data for these pages and are [hidden](workbook-schedules.md#hidden-sheets).

<a id="inputs"></a>
<a id="state-details"></a>
<a id="kansas"></a>
<a id="oregon"></a>

## State choices

Choose the state where everyone in the household lives for the full year. Every scenario has its own **State tax jurisdiction** (row 9) and **Household filing profile** (row 10). Choose **Single** or **Joint**. Joint means Married Filing Jointly.

| State | Code | State income tax |
| --- | --- | --- |
| California | `CA` | Yes |
| Florida | `FL` | None |
| Texas | `TX` | None |
| Kansas | `KS` | Yes |
| Oregon | `OR` | Yes |
| Missouri | `MO` | Yes |

All six states use the same inputs, the same base projection and the same market risk run. The only state-specific input is the opening California capital loss carryforward, which other states ignore. Each state's rates and thresholds are in one table on **Tax_Tables**. [State tax rules](model-methods.md#tax-rates-and-healthcare-credits)

<a id="read-the-results"></a>

## Summary

### Is the result up to date?

Read the line under the title first. It is printed with the page.

| The line says | What it means | What to do |
| --- | --- | --- |
| **Up to date with the inputs.** | The results belong to the entries you see. | Read the report. |
| **Not calculated yet. Choose Calculate plan.** | The workbook has no results for this plan. | Choose **Calculate plan**. |
| **Out of date. Choose Calculate plan.** | An entry changed after the last calculation. | Choose **Calculate plan**. |
| **Needs review from** and a year | The plan could not confirm its own result for that year. | [Read what a review means](use-cases/fix-a-problem.md#needs-review). |
| **An entry needs attention. Choose Calculate plan to see which one.** | An entry is missing or not accepted. | Read the message and correct the entry. |

In every state but the first, the results on **Summary** are blank. On the year-by-year sheets the last figures stay and turn gray when they are out of date. Do not use them.

This line is about the plan only. The top of **Income_Targeting** says when the Roth conversion comparison is out of date. Page 1 says when market results are.

A change in a scenario you are not viewing also makes the results out of date. A change of **Dollar view** does not.

### The report by page

| Page | What to review |
| --- | --- |
| 1. Retirement outlook | Does the base plan cover spending and taxes through the end age? If not, when is the first shortfall? Then review the market success rate and balance range. |
| 2. Retirement cash flow | Which income and savings pay the bills around retirement? Are those accounts available when needed? |
| 3. Risk and decisions | Compare low, median and high market paths, spending cuts and early losses. Note the next change you want to test. |
| 4. Inflation and longevity | Review the separate inflation, longer-retirement and medical-budget tests. |
| 5. Input decisions | Check the ages, income, savings and account-access assumptions used in the report. |
| 6. Spending decisions | Check the spending, healthcare and account choices recorded with the plan. |

Market results are separate from the base projection. Read them only when the status says **Risk results are current**. See [what the market results mean](risk-analysis.md#what-you-should-see).

<a id="first-shortfall"></a>

### What a first shortfall is

A shortfall means that any amount of spending or tax was unpaid when due. The **first shortfall** is the first year this happens. **Summary** gives its age and year, and the amount. Below one cent it says **Less than $0.01**.

A later year can repay the cost. The first shortfall stays. In a separate fictional plan, $100 of spending goes unpaid at age 55 in 2027. Income of $2,000 comes the next year and repays it. Spending is the same every year, and what is left earns a return. The plan ends with $1,912, and its first shortfall is still at age 55.

A plan can also show unpaid spending while money is left in the health savings account (HSA). The plan never takes a taxed HSA withdrawal to cover a shortfall.

[Fix a shortfall](use-cases/fix-a-shortfall.md)

<a id="print-your-plan"></a>

### Dollar view

- **Today's dollars:** amounts at opening-year prices, for comparison with your current budget.
- **Future dollars:** amounts at each projected year's prices.

The pages of input decisions keep their opening-year amounts in either view. [Compare, print and save](use-cases/compare-and-save.md)

## Planning Metrics

More detail on the result: savings benchmarks, balances at retirement, funding, taxes and healthcare.

| Figure | How to read it |
| --- | --- |
| **Spending benchmark before income** | Living and healthcare costs divided by the withdrawal rate. It leaves out income, taxes and account access, so use the funding result to see whether bills are paid. |
| **Savings available at retirement (future dollars)** and **Years to bridge (retirement age to 60)** | The brokerage and Roth money for the years before 60, and how many years it must last. [Retire before 60](use-cases/retire-before-60.md) |
| **Inputs that differ across scenarios** | How many entries are not the same in all three scenarios. It does not compare results. |

## Asset_Allocation

Choose the plan's funds and set how each account is invested. [Choose funds and a mix](use-cases/choose-funds.md)

**Investment assumptions used by the plan** shows each account's return after fund fees and the adviser or account fee, including inflation. **Opening balances in the mix for retirement** shows what today's balances would hold in that mix, and how much of it the early-loss tests reduce.

Use **On this sheet** to jump between the parts of the sheet. The same index on the other working tabs links to their main sections and back to Summary.

## Fund_List

This sheet lists 32 US funds as examples. Check the figures of the funds you use:

| Figure | What it does in the plan |
| --- | --- |
| **Expected return before fees** | The growth the plan assumes each year, including inflation. It is an assumption by type of fund, not a forecast. |
| **Fund fee** | Comes off the fund's return. Enter an adviser or account fee on **Plan Inputs**, and leave fund fees out of it. |
| **Volatility** | How much returns vary from year to year in the market run. The base plan does not use it. |
| **Ordinary income yield** and **Qualified dividend yield** | The part of the return that is taxed each year in the taxable account. |
| **Correlation of monthly returns** | How closely two funds move together in the market run. |

To replace a listed figure, enter it under **Your figure, for a listed fund**. To add a fund, use **Your own funds**. The report names your own funds and marks the funds whose figures you replaced.

The benchmark returns and the long-run history are there for comparison. The plan does not use them. [Where the figures come from](model-methods.md#where-the-fund-figures-come-from)

<a id="compare-roth-conversions-and-market-risk"></a>

## Income_Targeting

Compares one retirement year with and without a Roth conversion. It never changes the plan. The display limit in **3. Largest amount to show on charts** controls the range on **Conversion Detail** and the charts. [Test a Roth conversion](use-cases/test-a-conversion.md)

## Risk_Settings

Holds the spending-cut rule, early-loss returns and simulation settings. [Every setting](risk-analysis.md#risk_settings)

## Tax_Tables

Review the years and values used for federal, state, payroll, retirement-account and healthcare calculations. **Summary** and **Annual Detail** record the opening filing status, state and state tax rules version. In Florida and Texas scenarios, federal taxes apply and the estimate has zero state individual income tax and employee state payroll tax. Use the links under **On this sheet** to reach a table.

Medicare income surcharges come from the 2027 column of **Medicare income-related monthly adjustment amounts**. The 2026 figures there are for reference. If you change a figure the plan uses, the results show as out of date until you calculate again. **Year_Policy** shows the figure used in each year.

Future values may be estimates. Check the year and source before changing a value. Maintainers should follow the [annual tax review](annual-tax-review.md).

## Appendix

This page explains the tab colors and links to every sheet you can see after it. Start with **Annual Detail** for the yearly plan or **Risk Results** for market outcomes. Use **Cash_Flow** to investigate a shortfall and **Checks** to investigate a calculation message.

The [calculation-sheet guide](workbook-schedules.md) explains each of these sheets and links to the calculation rules, including [how the Monte Carlo simulation works](model-methods.md#how-the-monte-carlo-simulation-works). Select a formula cell to read its calculation. To change a formula in your own copy, choose **Review → Unprotect Sheet**; no password is needed.
