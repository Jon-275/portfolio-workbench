# Calculation sheets

<a id="planning-metrics"></a>
<a id="asset_allocation"></a>
<a id="income_targeting"></a>
<a id="risk_settings-and-risk-results"></a>
<a id="tax_tables"></a>

These sheets stand after **Appendix**. The groups below are those of **Appendix**, which links to each sheet. In the row of tabs, **Year_Policy**, **Funding_Detail**, **Engine_State** and **Path_Ledger** are the last four. For the earlier tabs and the [tab colors](model-guide.md#sheets-and-tab-colors), see the [workbook guide](model-guide.md).

You do not enter anything on these sheets, except a path code on **Path_Ledger**. **Calculate plan** and **Run market risk** fill them. If the figures of a year-by-year sheet are gray, they are out of date.

The base plan and market trials share the same annual calculation rules. [Model assumptions](model-methods.md) · [Market result definitions](risk-analysis.md#read-the-summary)

## Understand a calculation

| Calculation | Explanation |
| --- | --- |
| Withdrawals, bills and taxes | [Cash-flow rules](model-methods.md#withdrawals-and-taxes) |
| Account balances and cost basis | [Investment and account calculations](model-methods.md#investment-mix-and-account-values) |
| Roth withdrawals | [When savings become available](model-methods.md#when-roth-savings-become-available) |
| Tax and healthcare estimates | [Tax rates and credits](model-methods.md#tax-rates-and-healthcare-credits) |
| Monte Carlo simulation | [From random draws to the success rate](model-methods.md#how-the-monte-carlo-simulation-works) |

The sheet list below shows where to inspect each calculation in Excel.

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
| Year_Policy | Look up the tax brackets, limits and rates used in one year. |

### Cash_Flow and Projection

In a retired year the HSA pays eligible healthcare and long-term care, up to its balance. From the year its owner turns 65 it also pays any Medicare income surcharge. It pays nothing else. [What an HSA pays](model-methods.md#what-an-hsa-pays) Income and available withdrawals then pay taxes, prior unpaid spending and current bills. During working years, cash left after these costs can fund eligible Roth IRA savings; the rest goes to taxable savings.

On **Cash_Flow**, use **Open income sources** to see pay after pre-tax contributions, Social Security and spendable outside income. The model also includes any Marketplace premium credit. Columns **AR–AW** separate prior unpaid spending, repayments, current bills paid and new unpaid amounts. Bills unpaid in their due year still count as shortfalls after repayment. Unpaid spending carries forward without interest.

On **Projection**, a sale removes the same share of taxable cost basis as the share of the account sold. New deposits and reinvested income on remaining investments add to basis. After a full sale, a new deposit starts with its own basis.

### Roth_Access

The opening Roth balance uses one account type, chosen under **Account access, withdrawals and taxes** on **Plan Inputs**. One owner's pre-tax IRA and 401(k) savings also share a balance and withdrawal rules. [Ownership and access settings](input-reference.md#account-access-withdrawals-and-taxes)

### Year_Policy

Each row is one plan year. The first row is the year after the opening year. **Deferral limit**, for example, is the most a person can save before tax in a 401(k) that year, before any catch-up. Amounts are in that year's dollars.

Published amounts are used where the workbook has them, up to 2027. Later amounts are estimates. Those the law indexes rise with your inflation input, and the others stay the same. The published tables and their sources are on **Tax_Tables**.

## Calculation checks

| Tab | Use it to |
| --- | --- |
| Checks | Reconcile cash, tax, accounts, cost basis, healthcare and HSA use. A **Review** status flags a difference or funding calculation to inspect. Balanced totals do not prove that all bills were paid. |
| Funding_Detail | See how the withdrawal of each year was found, and any year that needs review. |

### Funding_Detail

Each row is one year. You need this sheet in two cases:

- **A shortfall.** **Short** is 1 in a year with an unpaid cost. **Shortfall reason** is blank unless the unpaid amount is under one cent. To see what went unpaid, open **Cash_Flow**.
- **A review.** **Review rule** names the check that failed. Give that name when you [report it](https://github.com/Jon-275/portfolio-workbench/issues/new/choose).

**Selected draw** is the withdrawal the plan chose for the year. The other columns count the steps of the search. [How a withdrawal is found](model-methods.md#how-a-withdrawal-is-found)

<a id="checks-and-report_data"></a>
<a id="funding_calc-and-targeting_calc"></a>

## Supporting data and calculations

| Tab | Use it to |
| --- | --- |
| Conversion Detail | Compare the conversion amounts tested for the year selected on Income_Targeting. |
| Report_Data | Trace the values and chart data shown on Summary in its selected dollar view. |
| Risk_Data | Review saved market statistics and whether the completed run matches the current assumptions. |
| Engine_State | See whether the results match the current inputs. |

### Engine_State

This sheet compares your present entries with those of the last calculation. **Base status** gives the answer in one word. The line under the title of **Summary** says the same in a sentence, so you rarely need this sheet. [What each state means](model-guide.md#is-the-result-up-to-date)

| Base status | The line on Summary |
| --- | --- |
| `current` | **Up to date with the inputs.** |
| `none` | **Not calculated yet. Choose Calculate plan.** |
| `stale` | **Out of date. Choose Calculate plan.** |
| `review` | **Needs review from** and a year |
| `invalid` | **An entry needs attention. Choose Calculate plan to see which one.** |

<a id="funding_paths-and-the-trial-schedules"></a>

## Market trial calculations

| Tab | Use it to |
| --- | --- |
| Funding_Paths | Follow annual income, withdrawals, balances and unpaid costs in the low, median and high paths. It follows Summary's dollar view. |
| Funding_Path_Data | Match a saved trial number and year to its source values in that year's dollars. |
| Risk_Trials | Read the saved result of every trial. Saved trials start in row 8. |
| Path_Ledger | See one path year by year: enter its code in **B3**, then choose **View path** on **Summary**. Check **Displayed code** and **View status** before using the figures. |

The run calculates every trial with the base plan's annual rules and saves its results. [Runner checks and saved data](macro-runner.md)
