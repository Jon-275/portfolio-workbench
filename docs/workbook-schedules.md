# Yearly and detail sheets

These sheets stand after **Appendix**. The groups below are those of **Appendix**, which links to each sheet a person can see. In the row of tabs, **Year_Policy**, **Funding_Detail** and **Path_Ledger** are the last three. For the first tabs and the [tab colors](model-guide.md#sheets-and-tab-colors), see [sheets, colors and states](model-guide.md).

You make choices on the first group only, and enter a path code on **Path_Ledger**. The other sheets take no entries. **Calculate plan** and **Run market risk** fill them. If the figures of a year-by-year sheet are gray, they are out of date.

The base plan and market trials share the same annual calculation rules. [How the plan is calculated](model-methods.md) · [Market result definitions](risk-analysis.md#what-you-should-see)

## Understand a calculation

| Calculation | Explanation |
| --- | --- |
| Withdrawals, bills and taxes | [Cash-flow rules](model-methods.md#withdrawals-and-taxes) |
| Account balances and cost basis | [Investment and account calculations](model-methods.md#investment-mix-and-account-values) |
| Roth withdrawals | [When savings become available](model-methods.md#when-roth-savings-become-available) |
| Tax and healthcare estimates | [Tax rates and credits](model-methods.md#tax-rates-and-healthcare-credits) |
| Monte Carlo simulation | [From random draws to the success rate](model-methods.md#how-the-monte-carlo-simulation-works) |

The sheet list below shows where to inspect each calculation in Excel.

<a id="planning-metrics"></a>
<a id="asset_allocation"></a>
<a id="income_targeting"></a>
<a id="risk_settings-and-risk-results"></a>
<a id="tax_tables"></a>

## Results and settings

| Tab | Use it to |
| --- | --- |
| Planning Metrics | Review savings benchmarks, balances at retirement, taxes and healthcare. [Supporting figures](model-guide.md#planning-metrics) |
| Asset_Allocation | Choose the plan's funds and the mix of each account. [Investment assumptions](model-guide.md#asset_allocation) |
| Fund_List | See the returns, fees, yields, volatility and correlations of 35 US funds, with their sources. Enter your own figure or your own fund. [Fund figures](model-guide.md#fund_list) |
| Income_Targeting | Compare one year's taxes, healthcare and withdrawals with and without a Roth conversion. [Roth conversions](model-guide.md#income_targeting) |
| Risk_Settings | Set spending cuts, early-loss tests and the number of market paths. [Market risk settings](risk-analysis.md#risk_settings) |
| Tax_Tables | Look up federal and state rates, limits and credits, with their sources. [Tax values](model-guide.md#tax_tables) |

## Report detail

| Tab | Use it to |
| --- | --- |
| Annual Detail | Follow income, spending, withdrawals, taxes and unpaid costs from the opening year to the end age. It follows Summary's dollar view and can be printed separately. |
| Risk Results | Read funding outcomes, early-loss tests and balances by age. It follows Summary's dollar view. |

## Annual schedules

| Tab | Use it to |
| --- | --- |
| Cash_Flow | Trace income, HSA payments, withdrawals, taxes and bills in each year's dollars. Find the year of a shortfall here. |
| Projection | Follow account balances and returns after deposits and withdrawals. Columns CE–CF track taxable cost basis removed and added. |
| Roth_Access | Check each owner's Roth contributions, conversions, earnings and available withdrawals. |
| Healthcare | Review premiums, Marketplace credits, Medicare surcharges, HSA payments and long-term care costs. |

### Cash_Flow and Projection

In a retired year the HSA pays eligible healthcare and long-term care, up to its balance. From the year its owner turns 65 it also pays any Medicare income surcharge. It pays nothing else. [What an HSA pays](model-methods.md#what-an-hsa-pays) Income and available withdrawals then pay taxes, prior unpaid spending and current bills. During working years, cash left after these costs can fund eligible Roth IRA savings; the rest goes to taxable savings.

On **Cash_Flow**, use **Open income sources** to see pay after pre-tax contributions, Social Security and spendable outside income. The model also includes any Marketplace premium credit. Columns **AH–AM** separate prior unpaid spending, repayments, current bills paid and new unpaid amounts. Bills unpaid in their due year still count as shortfalls after repayment. Unpaid spending carries forward without interest.

On **Projection**, a sale removes the same share of taxable cost basis as the share of the account sold. New deposits and reinvested income on remaining investments add to basis. After a full sale, a new deposit starts with its own basis.

### Roth_Access

The opening Roth balance uses one account type, chosen under **Account access, withdrawals and taxes** on **Plan Inputs**. One owner's pre-tax IRA and 401(k) savings also share a balance and withdrawal rules. [Ownership and access settings](input-reference.md#account-access-withdrawals-and-taxes)

<a id="calculation-checks"></a>
<a id="checks-and-report_data"></a>
<a id="funding_calc-and-targeting_calc"></a>

## Checks and comparisons

| Tab | Use it to |
| --- | --- |
| Checks | Reconcile cash, tax, accounts, cost basis, healthcare and HSA use. A **Review** status flags a difference or funding calculation to inspect. Balanced totals do not prove that all bills were paid. |
| Conversion Detail | Compare the conversion amounts tested for the year selected on Income_Targeting. |

## Calculation detail

| Tab | Use it to |
| --- | --- |
| Year_Policy | Look up the tax brackets, limits and rates used in one year. |
| Funding_Detail | See how the withdrawal of each year was found, and any year that needs review. |
| Path_Ledger | See one path year by year. Check **Displayed code** and **View status** before using the figures. |

### Year_Policy

Each row is one plan year. The first row is the year after the opening year. **Deferral limit**, for example, is the most a person can save before tax in a 401(k) that year, before any catch-up. Amounts are in that year's dollars.

Published amounts are used where the workbook has them, up to 2027. Later amounts are estimates. Those the law indexes rise with your inflation input, and the others stay the same. The published tables and their sources are on **Tax_Tables**.

### Funding_Detail

Each row is one year. You need this sheet in two cases:

- **A shortfall.** **Short** is 1 in a year with an unpaid cost. **Shortfall reason** is blank unless the unpaid amount is under one cent. To see what went unpaid, open **Cash_Flow**.
- **A review.** **Review rule** names the check that failed. Give that name when you [report it](https://github.com/Jon-275/portfolio-workbench/issues/new/choose).

**Selected draw** is the withdrawal the plan chose for the year. The other columns count the steps of the search. [How a withdrawal is found](model-methods.md#how-a-withdrawal-is-found)

<a id="supporting-data-and-calculations"></a>
<a id="engine_state"></a>
<a id="funding_paths-and-the-trial-schedules"></a>
<a id="market-trial-calculations"></a>

### Path_Ledger

The run calculates every trial with the base plan's annual rules and saves its results. **Path code** on **Risk Results** gives the codes of the low, median and high paths. Enter one of them in **B3**, or the code of any other trial, then choose **View path** on **Summary**. [Runner checks and saved data](macro-runner.md)

## Hidden sheets

Six sheets are hidden, because you do not need them to use the workbook. To look at one, choose Unhide from the menu of any tab. They are protected.

| Tab | What it holds |
| --- | --- |
| Inputs | Your entries as the calculation reads them, with the checks of each. |
| Report_Data | The values and chart data shown on Summary, in its selected dollar view. |
| Risk_Data | Market statistics, and whether the completed run matches the current assumptions. |
| Funding_Path_Data | The saved annual values of the low, median and high paths, in each year's dollars. |
| Risk_Trials | The saved result of every trial, from row 8. |
| Engine_State | Your entries at the last calculation, to tell whether the results are up to date. [What each state means](model-guide.md#is-the-result-up-to-date) |
