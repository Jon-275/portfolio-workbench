# Plan for a couple

**Goal:** enter two people in one plan, and test what happens after a first death.

## Before you start

Work through [plan for one person](plan-for-one.md) first. This page lists only what changes for two people.

Decide who is "you". The workbook calls this person *primary* in some labels. The choice matters, because "you":

- sets **Retirement age** and **Plan through age**, which are your ages
- is the survivor if you test a first death
- is the wage earner if only one person works.

## Steps

1. Set **Household filing profile** (row 10) to `Joint` and enter **Spouse birth year (Joint only)** (row 14).
2. Set **Plan through age** (row 17) so that it covers the younger person. It counts your age. If you are 60, your spouse is 54 and you want the plan to reach your spouse's 95th year, enter 101.
3. Set **Retirement age** (row 16) to your age in the first year in which neither of you has wages. The plan has one date for both.
4. Enter the pay of both people together in **Household gross wages** (row 20).

   | Who works | **Number of wage earners** (row 19) | **Primary share of combined wages** (row 73) |
   | --- | --- | --- |
   | Both | 2 | Your part of the pay. It starts at 50%. |
   | Only you | 1 | Not used |
   | Only your spouse | 2 | 0% |

   The share also splits 401(k) contributions and the employer match.
5. Enter your Social Security in rows 21, 22 and 25, and your spouse's in rows 23, 24 and 26. Enter 0 for a person with no benefit.
6. Say who owns what: **HSA account owner** (row 36), **Traditional account owner** (row 79), **Primary share of opening Roth** (row 80) and **Primary share of Roth IRA savings** (row 81). If you both have traditional savings, choose the person with the larger balance. That person's age then sets access and required withdrawals for all of it.
7. Choose **Calculate plan** and read **Summary**.
8. To test a first death, enter your age at that time in **SURVIVORSHIP: your age at first death (999 = off)** (row 122). Set the survivor's shares in rows 123 to 125 and calculate again.
9. To test the other person as the survivor, swap the two people in a second scenario. Every row that names you or your spouse changes places, and **Retirement age** and **Plan through age** become the other person's ages.

## What you should see

Page 1 of **Summary** shows `Joint` and both ages. With a first death entered, tax uses the Single rules from the next year, and spending, healthcare and Social Security fall to the shares you set.

## If it differs

- The plan asks for a birth month: enter it for the person the message names. [Birth month](../input-reference.md#birth-month)
- Income drops to nothing for some years after a first death: the survivor's benefit starts only when you reach your claim age.
- One of you retires earlier: the plan cannot show it. Use the later date and the pay of the person who still works, or the earlier date and add the remaining pay as **Other taxable income** (row 64). The second way leaves out payroll tax, 401(k) saving and the earnings test.

## Next

[Compare and save](compare-and-save.md) the plan with and without a first death. [How benefits work for two people](../model-methods.md#social-security-for-two-people)
