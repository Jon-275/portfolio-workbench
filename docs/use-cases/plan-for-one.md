# Plan for one person

**Goal:** enter your own figures and see whether your savings and income cover your costs to the last age of the plan.

## Before you start

- [Check that it fits your case](check-fit.md).
- Save a private `.xlsm` copy. Keep it out of shared folders.
- Have your account balances, last pay statement, yearly budget, Social Security statement and brokerage cost basis at hand.

Use opening-year prices for every amount, unless the **Units** column shows only `$`.

New to a term? See the [glossary](../glossary.md).

## Steps

1. On **Plan Inputs**, keep **1** in **Scenario to view or edit (1–3)** and enter your figures in that column. Give it your own **Scenario name** (row 11).
2. Set the **Opening year** (row 8). This is the year your balances belong to. The forecast starts one year later.

   | Your balances are from | **Opening year** | First forecast year |
   | --- | --- | --- |
   | During 2026 | 2026 | 2027 |
   | During 2027 | 2027 | 2028 |

3. Choose **State tax jurisdiction** (row 9) and set **Household filing profile** (row 10) to `Single`.
4. Enter **Your birth year** (row 12), **Retirement age** (row 16) and **Plan through age** (row 17). Retirement age is your age in the first year without wages.
5. Under **Pay and retirement income**, set **Number of wage earners** (row 19) to 1. Enter your pay, Social Security benefit, claim age and [benefit basis](../input-reference.md#which-age-the-amount-is-for).
6. Under **Savings and contributions**, enter each balance and what you save each year.
7. Under **Spending and healthcare**, enter **Current annual spending** (row 41) with healthcare included. Enter **Retirement annual spending** (row 42) without it, and healthcare in rows 43 and 44.
8. **Replace every example value in the later sections.** They belong to a fictional person and stay in your plan until you change them.

   | Rows | What to check |
   | --- | --- |
   | 56 and 57 | The two investment mixes. [Choose funds and a mix](choose-funds.md) |
   | 58 to 62 | Wage growth, inflation, adviser fee, healthcare inflation and withdrawal rate |
   | 75 to 77 | Roth account type, first Roth tax year and the Roth basis you can withdraw now. With no Roth savings, enter 0 in rows 30 and 77. |
   | 78 | Cost basis of your taxable account. With no taxable account, enter 0 in rows 28 and 78. |
   | 73 and 80 to 82 | Shares and dates for a second person. A `Single` plan does not use them. |
   | 95 | Tax rate used only for after-tax net worth |

9. Read the message at the top of the sheet. When it says **Ready to review**, or that an estimate is in use, open **Summary** and choose **Calculate plan**. An estimate does not stop the plan. Read the note beside the entry, and enter your own figure if you have it.

## What you should see

The line under the title says **Up to date with the inputs.** Page 1 says whether the plan covers its costs, and gives the estimated portfolio at the last age. Page 5 lists the inputs it used. Check them once against your papers.

## If it differs

- **Plan Inputs** or **Summary** names an entry: correct it and choose **Calculate plan** again. [Fix a problem](fix-a-problem.md)
- The plan has a first shortfall: [fix a shortfall](fix-a-shortfall.md).
- The balance looks far too high or low: check that amounts are yearly, in dollars, and that no example value is left.

## Next

[Save the report](compare-and-save.md). Then [test market risk](../risk-analysis.md). If you stop work before 60, read [retire before 60](retire-before-60.md).
