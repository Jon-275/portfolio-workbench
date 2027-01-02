# Retire before 60

**Goal:** check that you can pay every bill between your last wages and the year you turn 60.

## Before you start

Enter your plan for [one person](plan-for-one.md) or [a couple](plan-for-a-couple.md). Have your Roth contribution records and your brokerage cost basis at hand.

The workbook counts whole years and uses age 60 for the age-59½ rule. Until then, this is what the plan can spend:

| Savings | Before 60 |
| --- | --- |
| Taxable brokerage account | Yes. The gain is taxed. |
| Roth IRA contributions | Yes |
| Roth IRA conversions | Yes, in the fifth tax year after the conversion year |
| Roth IRA earnings | No |
| Traditional IRA and 401(k) | No, unless you set up fixed yearly payments |
| Workplace Roth | No |
| HSA | Only the share of healthcare you mark as eligible |

New to a term? See the [glossary](../glossary.md).

## Steps

1. On **Plan Inputs**, check **Taxable brokerage balance today** (row 28), **Cost basis in taxable account TODAY** (row 78) and **Opening Roth IRA basis accessible today** (row 77).
2. Enter healthcare before Medicare in **Healthcare cost, pre-Medicare** (row 43). For Marketplace insurance with a credit you need [detailed healthcare](../input-reference.md#detailed-healthcare). The credit depends on your income, so a large sale or conversion can reduce it or end it.
3. Choose **Calculate plan** on **Summary**.
4. Open **Planning Metrics** and read **Savings available at retirement (future dollars)** and **Years to bridge (retirement age to 60)**.
5. Open **Roth_Access** to see which Roth savings are available in each year.
6. If there is a gap, test one change at a time:

   ```mermaid
   flowchart TD
     A{"Is there a shortfall before 60?"} -- No --> B["The bridge holds in the base plan"]
     A -- Yes --> C["Spend less or work longer"]
     C --> D{"Still a shortfall?"}
     D -- No --> B
     D -- Yes --> E["Save more in the taxable account while you work"]
     E --> F{"Still a shortfall?"}
     F -- No --> B
     F -- Yes --> G["Test fixed yearly payments: 72(t)"]
     G --> H["Get the payment rate from an IRS method or an adviser"]
   ```

7. To test fixed yearly payments, set **Use a 72(t)/SEPP election? 1 = yes, 0 = no** (row 93) to 1 and enter **72(t) payment as % of traditional balance** (row 94).

**The workbook does not check the payment rate.** It starts at an example value. Use a rate worked out with one of the IRS methods for your age and the interest rate of that month. A wrong payment can bring a tax penalty for all the years before. [IRS: substantially equal periodic payments](https://www.irs.gov/retirement-plans/substantially-equal-periodic-payments)

## What you should see

**Summary** shows no first shortfall before the year you turn 60. On **Cash_Flow**, the brokerage account, Roth savings or fixed payments pay the bills of those years.

## If it differs

- A shortfall while the total balance is large: the money is there, but the plan cannot reach it yet. [Fix a shortfall](fix-a-shortfall.md)
- Fixed payments are larger than you need: the plan pays tax on them and saves the rest in the taxable account.
- Roth conversions stop: the plan pauses them while fixed payments run.

## Next

[Test market risk](../risk-analysis.md). Losses in the first years matter most when you have few accounts to draw on. [Rules for savings before 60](../model-methods.md#traditional-savings-before-age-60)
