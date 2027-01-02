# Already retired

**Goal:** check how long your savings and income cover your costs when you have no wages.

## Before you start

Have your account balances, your Social Security award letter, pension statement and Medicare premiums at hand. You also need the tax returns of the **Opening year** and of the year before it. If you have not filed the newer one, estimate its income. Follow [plan for one person](plan-for-one.md) or [a couple](plan-for-a-couple.md), with the changes below.

New to a term? See the [glossary](../glossary.md).

## Steps

1. Set **Retirement age** (row 16) to your age in the **Opening year**, or to a lower age. The plan then has no working years.
2. Leave **Household gross wages** (row 20) blank, and enter 0 for contributions and the employer match (rows 32 to 35). Leave **Current annual spending** (row 41) blank. Enter your budget in **Retirement annual spending** (row 42).
3. Enter Social Security. If you have claimed, use your age when you claimed and **1** as the [benefit basis](../input-reference.md#which-age-the-amount-is-for). Enter the yearly amount before Medicare premiums and tax are taken out.
4. Enter a pension in **Other taxable income** (row 64), with its start and end age in rows 66 and 67. This row rises with inflation every year. If your pension is a fixed amount, the plan overstates it more each year. Enter a lower amount, or test the plan without it. For example, over 25 years at 2.5% inflation a fixed pension is worth about 74% of its first amount on average. With 74% entered, the early years are too low and the later years too high.
5. Leave **RMD start age** (row 92) blank. The plan then uses the age the law sets for the owner's birth year.
6. If anyone is 65 or over in the first two plan years, enter the past tax returns in rows 47 to 52. Use `MFJ` for a joint return or `Single`. The Medicare surcharge of a year follows the return of two years earlier.
7. Enter unused capital losses in row 96, and in row 97 for California.
8. Choose **Calculate plan** on **Summary**.

## What you should see

On **Projection**, no year says **Working** under **Phase**. **RMD required** starts at the owner's start age. Amounts you do not spend go to the taxable account.

## If it differs

- The plan asks for a past return: the message names the row. Enter 0 only if the income was 0.
- The Medicare surcharge looks too high: check the filing status and income of the return it uses. The workbook does not model an appeal after a life change.
- Required withdrawals look too high for a spouse more than ten years younger: the plan uses the standard IRS table for everyone.

## Next

[Test a Roth conversion](test-a-conversion.md), or [test market risk](../risk-analysis.md). [How required withdrawals work](../model-methods.md#withdrawals-and-taxes)
