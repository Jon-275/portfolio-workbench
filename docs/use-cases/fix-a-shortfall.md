# Fix a shortfall

**Goal:** find out why a bill went unpaid, and test a change that pays it.

## Before you start

**Summary** shows a first shortfall: the first year in which any spending or tax was not paid when due. Save this report, so that you can compare.

**Needs review** is something else. It means that the workbook could not confirm a result. [Fix a problem](fix-a-problem.md)

New to a term? See the [glossary](../glossary.md).

## Steps

1. On **Summary**, write down the age, year and amount of the first shortfall.
2. On **Annual Detail**, find that year. Compare income, withdrawals and unpaid costs.
3. On **Cash_Flow**, in the same year, see which bills were due and which accounts paid.
4. Find the cause:

   ```mermaid
   flowchart TD
     A["Open the year of the first shortfall"] --> I{"Is it a year with wages?"}
     I -- Yes --> J["Pay does not cover the bills"]
     I -- No --> B{"Is money left in any account?"}
     B -- No --> C["Savings ran out"]
     B -- Yes --> D{"Is the owner under 60?"}
     D -- Yes --> E["Savings are not available yet"]
     D -- No --> F{"Is only the HSA or workplace Roth left?"}
     F -- Yes --> G["The plan cannot use this money for these bills"]
     F -- No --> H["A large bill or tax in one year"]
   ```

5. Test one change for that cause. Choose **Calculate plan** after each one.

   | Cause | What you can test |
   | --- | --- |
   | Pay does not cover the bills | Lower **Current annual spending** (row 41), or less saving (rows 32, 34 and 35). A later **Retirement age** does not help here. |
   | Savings ran out | A later **Retirement age** (row 16), lower **Retirement annual spending** (row 42), more saving (rows 32 to 35) or a later claim age (row 22) |
   | Savings are not available yet | More in the taxable account, a later **Retirement age**, or fixed yearly payments. [Retire before 60](retire-before-60.md) |
   | The HSA is left | The HSA shares in rows 45, 46 and 129, if that care is eligible |
   | Workplace Roth is left | The confirmed withdrawal age in row 85 or 86, and the first tax year in row 83 or 84 |
   | A large bill or tax | A different year for a one-time expense (rows 132 to 139), or a smaller conversion (row 89) |

## What you should see

**Summary** shows no first shortfall, and the line under the title says **Up to date with the inputs.**

## If it differs

- The shortfall moves to a later year: the change helped but is not enough. Repeat from step 1.
- A later year repays the cost: the first shortfall stays, because the bill was late.
- The amount is less than a dollar: the plan pays in whole dollars, and a tax or credit changed at that point. [How a withdrawal is found](../model-methods.md#how-a-withdrawal-is-found)
- It started after a change to the investments: check the returns and fees on **Asset_Allocation**.

## Next

A plan that pays every bill at expected returns can still fall short in a weak market. [Test market risk](../risk-analysis.md)
