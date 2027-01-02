# Workbook guide

Check the [state and filing choices](#state-choices) before entering figures. For your own plan, start with **Plan Inputs**, then read **Summary**. The later tabs show assumptions and detailed calculations.

[Try the example first](getting-started.md) · [Detailed input reference](input-reference.md) · [All documentation](README.md)

<a id="run-your-first-plan"></a>

## Start Here

1. Open the workbook in desktop Excel for Mac and choose **Enable Macros**. Windows is unverified.
2. Save a private copy in the workbook's original Excel format.
3. Choose **Open Plan Inputs** and make your entries.
4. On **Summary**, choose **Calculate plan**. Do this after every change. [The four buttons](macro-runner.md)

With macros off you can read saved results, but the buttons do not run. [Macros are off](getting-started.md#macros-are-off)

### Sheets and tab colors

The color of a tab says what the sheet is for. **Appendix** repeats this list and links to the sheets after it.

| Tab color | What the sheet is for | Sheets |
| --- | --- | --- |
| Blue | Your entries | **Plan Inputs**, **Asset_Allocation**, **Fund_List**, **Income_Targeting**, **Risk_Settings** |
| Navy | Results | **Summary**, **Planning Metrics**, **Annual Detail**, **Risk Results** |
| Brown | Tax rules | **Tax_Tables** |
| Slate | Year by year | **Cash_Flow**, **Projection**, **Roth_Access**, **Healthcare**, **Checks**, **Year_Policy**, **Funding_Detail** |
| Gray | Supporting data | **Conversion Detail**, **Path_Ledger** |

**Start Here** and **Appendix** have colors of their own. Six sheets hold only data for these pages and are [hidden](workbook-schedules.md#hidden-sheets).

<a id="enter-income-spending-and-savings"></a>
<a id="enter-retirement-account-details"></a>
<a id="enter-healthcare-costs"></a>

## Inputs

<a id="state-details"></a>
<a id="kansas"></a>
<a id="oregon"></a>

### State choices

Choose the state where everyone in the household lives for the full year. Every scenario has its own **State tax jurisdiction** and **Household filing profile**. Choose **Single** or **Joint**.

| State | Code | State income tax |
| --- | --- | --- |
| California | `CA` | Yes |
| Florida | `FL` | None |
| Texas | `TX` | None |
| Kansas | `KS` | Yes |
| Oregon | `OR` | Yes |
| Missouri | `MO` | Yes |

All six states use the same inputs, the same base projection and the same market risk run. The only state-specific input is the opening California capital loss carryforward, which other states ignore. Each state's rates and thresholds are in one table on **Tax_Tables**. [State tax rules](model-methods.md#tax-rates-and-healthcare-credits)

If you plan to retire before age 60, check [when traditional savings become available](model-methods.md#traditional-savings-before-age-60). Use [the healthcare input guide](input-reference.md#detailed-healthcare-and-medicare-returns) to choose between annual budgets and a detailed estimate.

<a id="plan-inputs-in-v140"></a>

### Plan Inputs

Scenario 1 holds the fictional example plan. Enter your own figures in any scenario on **Plan Inputs** and give it a **Scenario name**. The number in **Scenario to view or edit (1–3)** decides which scenario is calculated. A note that ends in **Shared by all scenarios** marks an entry for every scenario. Use **Section index** to find any group.

1. In **Household and plan dates**, set the opening year, birth years and retirement age. The forecast starts the next year. In the active scenario's column, choose **State tax jurisdiction** and **Household filing profile** from their dropdowns.
2. Work through **Pay and retirement income**, **Savings and contributions**, and **Spending and healthcare**. Use annual amounts at opening-year prices unless the field says otherwise.
3. Read the message at the top of the sheet. **Ready to review** means that the sheet found nothing missing. If it says that an estimate is in use, read the note beside the input. Review advanced assumptions if they apply. Enter **One-time expenses** in the final section.
4. Open **Summary** and choose **Calculate plan**. Confirm the state, starting filing status and ages.

Where a note says **See the Input reference**, read [detailed healthcare](input-reference.md#detailed-healthcare). It has the coverage codes and says what each cost includes.

Choose **Single** for one filer or **Joint** for Married Filing Jointly. For a joint plan, include both people and review the survivor settings. [Plan Inputs reference](input-reference.md#plan-inputs)

### Compare one choice

1. Save the first **Summary** as a report.
2. Change one input in the same scenario, such as retirement age, spending or savings.
3. Choose **Calculate plan** and compare.

To compare market results, run market risk for each set of inputs. **Input decisions** in the list beside the report opens the assumptions it used.

<a id="read-the-results"></a>

## Summary

### Is the result up to date?

Read the line under the title first. It is printed with the page.

| The line says | What it means | What to do |
| --- | --- | --- |
| **Up to date with the inputs.** | The results belong to the entries you see. | Read the report. |
| **Not calculated yet. Choose Calculate plan.** | The workbook has no results for this plan. | Choose **Calculate plan**. |
| **Out of date. Choose Calculate plan.** | An entry changed after the last calculation. | Choose **Calculate plan**. |
| **Needs review from** and a year | The plan could not confirm its own result for that year. | [Read what a review means](#needs-review). |
| **An entry needs attention. Choose Calculate plan to see which one.** | An entry is missing or not accepted. | Read the message and correct the entry. |

In every state but the first, the results on **Summary** are blank. On the year-by-year sheets the last figures stay and turn gray when they are out of date. Do not use them.

This line is about the plan only. The top of **Income_Targeting** says when the Roth conversion comparison is out of date. Page 1 says when market results are.

A change in a scenario you are not viewing also makes the results out of date. A change of **Dollar view** does not.

### Read the report in page order

| Page | What to review |
| --- | --- |
| 1. Retirement outlook | Does the base plan cover spending and taxes through the end age? If not, when is the first shortfall? Then review the market success rate and balance range. |
| 2. Retirement cash flow | Which income and savings pay the bills around retirement? Are those accounts available when needed? |
| 3. Risk and decisions | Compare low, median and high market paths, spending cuts and early losses. Note the next change you want to test. |
| 4. Inflation and longevity | Review the separate inflation, longer-retirement and medical-budget tests. |
| 5. Input decisions | Check the ages, income, savings and account-access assumptions used in the report. |
| 6. Spending decisions | Check the spending, healthcare and account choices recorded with the plan. |

Market results are separate from the base projection. Read them only when the status says **Risk results are current**. See [what the market results mean](risk-analysis.md#read-the-summary).

### First shortfall

A shortfall means that any amount of spending or tax was unpaid when due. The **first shortfall** is the first year this happens. **Summary** gives its age and year, and the amount. Below one cent it says **Less than $0.01**.

Open **Annual Detail** to compare income, savings used and unpaid costs in that year. Summary also lists workplace Roth savings that remain unavailable at the end.

A later year can repay the cost. The first shortfall stays. In a separate fictional plan, $100 of spending goes unpaid at age 55 in 2027. Income of $2,000 comes the next year and repays it. Spending is the same every year, and what is left earns a return. The plan ends with $1,912, and its first shortfall is still at age 55.

A plan can also show unpaid spending while money is left in the health savings account (HSA). The plan never takes a taxed HSA withdrawal to cover a shortfall.

### Needs review

**Needs review** is not a shortfall. It means that the plan could not confirm the withdrawal of one year, so it stopped there. It does not mean that your money runs out.

- The year-by-year sheets keep the years before it. Later years are not shown.
- The Roth conversion comparison and market risk do not run.
- **Funding_Detail** names the year and the check that failed.

Do not change your entries just to clear the message. You would get the result of a different plan. [What to report](model-methods.md#how-a-withdrawal-is-found)

### Print your plan

Choose a **Dollar view** on Summary:

- **Today's dollars:** amounts at opening-year prices, for comparison with your current budget.
- **Future dollars:** amounts at each projected year's prices.

Print when the line under the title says **Up to date with the inputs.** Otherwise the results are blank. Check the scenario, opening year, dollar view and risk status. You can print the base plan while market results need updating. Include simulated results after **Risk results are current** appears.

Select only **Summary**, then choose **File → Print → Active Sheets**. Check all six pages before printing or saving a PDF. Print **Annual Detail** separately for the full timeline. The input decision pages keep their original opening-year amounts in either dollar view.

To compare plans, save a report before changing an input. Choose **Calculate plan** for each scenario, and run market risk if you want to compare simulated results. Each completed run replaces the previous one.

## Planning Metrics

Use this sheet for more detail on the result: savings benchmarks, balances available at retirement, funding, taxes, healthcare and scenario comparisons.

**Spending benchmark before income** divides living and healthcare costs by the withdrawal rate. Use the funding result to check whether the plan can pay each year's bills. It includes income timing, taxes and account access.

## Asset_Allocation

Choose the plan's funds here and set how each account is invested.

1. Under **Funds in this plan**, choose up to ten funds from **Fund_List**.
2. In **My mix 1**, **My mix 2** or **My mix 3**, enter each account's share of each fund. Each account column must total 100%.
3. On **Plan Inputs**, under **Investment and cost assumptions**, choose a mix for working years and a mix for retirement. You can also choose one of the five starter mixes.

A starter mix holds the same shares in every account, and its funds must be in your plan. If a fund or a mix cannot be used, the plan stops and says what to change. [Every entry and message](input-reference.md#funds-and-mixes)

**Investment assumptions used by the plan** shows each account's return after fund fees and the adviser or account fee, before inflation. **Opening balances in the mix for retirement** shows what today's balances would hold in that mix, and how much of it the early-loss tests reduce.

Use **On this sheet** to jump between the parts of the sheet. The same index on the other working tabs links to their main sections and back to Summary.

## Fund_List

This sheet lists 32 US funds as examples. Check the figures of the funds you use:

| Figure | What it does in the plan |
| --- | --- |
| **Expected return before fees** | The growth the plan assumes each year. It is an assumption by type of fund, not a forecast. |
| **Fund fee** | Comes off the fund's return. Enter an adviser or account fee on **Plan Inputs**, and leave fund fees out of it. |
| **Volatility** | How much returns vary from year to year in the market run. The base plan does not use it. |
| **Ordinary income yield** and **Qualified dividend yield** | The part of the return that is taxed each year in the taxable account. |
| **Correlation of monthly returns** | How closely two funds move together in the market run. |

To replace a listed figure, enter it under **Your figure, for a listed fund**. To add a fund, use **Your own funds**. The report names your own funds and marks the funds whose figures you replaced.

The benchmark returns and the long-run history are there for comparison. The plan does not use them. [Where the figures come from](model-methods.md#where-the-fund-figures-come-from)

<a id="compare-roth-conversions-and-market-risk"></a>

## Income_Targeting

Use this sheet to compare a Roth conversion in one retirement year.

1. Choose the retirement age to compare. Enter **0** for the first retirement year.
2. In **2. Roth conversion to test**, enter an amount in that year's dollars.
3. On **Summary**, choose **Calculate plan**. It updates the plan and this comparison. The download has the plan but not the comparison.
4. Review funded costs, withdrawals, taxes and healthcare together. Choose **Open conversion detail** to see the range of tested amounts.
5. To see a conversion over the full plan, including later Medicare costs, enter it under **Annual Roth conversion once retired** on **Plan Inputs** and calculate again.

The display limit controls the range shown in Conversion Detail and the charts below the comparison. Choose **View conversion charts** to see them.

## Risk_Settings

Set the spending-cut rule and simulation assumptions here. Start the run from **Summary**. [Set up and run market risk](risk-analysis.md#risk_settings)

## Tax_Tables

Review the years and values used for federal, state, payroll, retirement-account and healthcare calculations. **Summary** and **Annual Detail** record the opening filing status, state and state tax rules version. In Florida and Texas scenarios, federal taxes apply and the estimate has zero state individual income tax and employee state payroll tax. Use the links under **On this sheet** to reach a table.

Medicare income surcharges come from the 2027 column of **Medicare income-related monthly adjustment amounts**. The 2026 figures there are for reference. If you change a figure the plan uses, the results show as out of date until you calculate again. **Year_Policy** shows the figure used in each year.

Future values may be estimates. Check the year and source before changing a value. Maintainers should follow the [annual tax review](annual-tax-review.md).

## Appendix

This page explains the tab colors and links to every sheet you can see after it. Start with **Annual Detail** for the yearly plan or **Risk Results** for market outcomes. Use **Cash_Flow** to investigate a shortfall and **Checks** to investigate a calculation message.

The [calculation-sheet guide](workbook-schedules.md) explains each of these sheets and links to the calculation rules, including [how the Monte Carlo simulation works](model-methods.md#how-the-monte-carlo-simulation-works). Select a formula cell to read its calculation. To change a formula in your own copy, choose **Review → Unprotect Sheet**; no password is needed.

<a id="how-the-model-works"></a>
<a id="withdrawals-and-taxes"></a>
<a id="when-roth-savings-become-available"></a>
<a id="how-income-affects-social-security-taxes"></a>
<a id="tax-rates-and-healthcare-credits"></a>
<a id="investment-mix-and-account-values"></a>

## Calculation rules

See [how the model calculates the plan](model-methods.md) for withdrawal order, Roth access, taxes, account values and market assumptions.

## Items to estimate separately

The workbook leaves the following items for you to estimate separately.

- **Shortfalls and the HSA.** The plan never takes a taxed HSA withdrawal to cover a shortfall. A withdrawal that is not for eligible care would be taxed, and often carries an added tax. [What an HSA pays](model-methods.md#what-an-hsa-pays)
- **Social Security.** A spousal addition to a low own benefit, and the credit at full retirement age for benefits withheld because of wages. [Social Security for two people](model-methods.md#social-security-for-two-people)
- **Roth 401(k) saving.** This includes extra saving from age 50 that must be Roth. [Catch-ups that must be Roth](model-methods.md#catch-ups-that-must-be-roth)
- **Survivor planning.** Life insurance, pension survivor choices, the joint tax return for the year of death and changes to cost basis at death.
- **Other filing statuses.** Married Filing Separately, Head of Household and Qualifying Surviving Spouse require calculations outside this workbook.
- **Federal taxes.** Qualified charitable distributions and medical-expense deductions.
- **State taxes.** Other states, moves between states, part-year residency, local and property taxes, sales taxes, changes in state law, California tax on HSA earnings and California’s treatment of certain municipal interest.

Also make separate estimates for mixed opening Roth IRA and workplace Roth balances, inherited accounts, backdoor Roth contributions, rollovers, the age-55 separation exception and early nonqualified workplace Roth withdrawals. [Account details](input-reference.md#account-access-withdrawals-and-taxes)

For the calculation rules and tax assumptions, see [how the model works](model-methods.md). When sharing the workbook, use a fresh copy with fictional figures and include the [license](../LICENSE). Your working file contains all three scenarios and saved market results.

## Plans from an earlier version

There is no import. Enter an earlier plan again by hand. [What to enter differently](input-reference.md#move-a-plan-from-an-earlier-version)
