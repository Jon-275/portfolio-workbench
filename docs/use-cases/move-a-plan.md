# Move a plan to a new version

**Goal:** carry your figures from an older workbook to this one without losing or changing any.

## Before you start

There is no import. You type the plan again. Keep the old workbook and its report, and find out which version it is from the release you downloaded.

New to a term? See the [glossary](../glossary.md).

## Steps

1. Open both workbooks. Save a new private copy of the new one.
2. On **Plan Inputs**, enter your figures section by section.
3. For a plan from v1.8.0, check these entries:

   | Entry | What to do |
   | --- | --- |
   | Funds | The five asset classes are gone. Choose funds that match what you hold. To keep a class's return, volatility and yields, add it as one of **Your own funds** with a fund fee of 0%, and keep your old yearly fee in **Adviser or account fee (not fund fees)**. Answer **Loses value in early-loss tests (Y or N)** too. Its correlations will differ, so market results change. |
   | Returns | Returns include inflation. The v1.8.0 guide said to leave it out, which was wrong. If you did, [change the return first](choose-funds.md#steps). |
   | Mixes | Enter your shares again. The mixes numbered 1 to 3 are now **My mix 1** to **My mix 3**. |
   | **Adviser or account fee (not fund fees)** | Each listed fund's own fee now comes off its return. Enter only what you pay on top, or 0%. |
   | Correlations | You cannot enter them one by one. Use **Moves most like** and **How closely** for a fund of your own. |
   | Treasury interest | Check the **Y** or **N** of each fund you hold in a taxable account. |

4. For a plan from v1.7.0 or earlier, check these entries too:

   | Entry | What to do |
   | --- | --- |
   | Birth years | Enter the year each person was born, not an age. The plan uses the age reached in the opening year, so it can be one year higher than before. |
   | Birth month | Enter it only if the plan asks: a claim before 67 with wages in the year of 67. |
   | One earner who is your spouse | Enter 2 earners and a primary share of 0%. |
   | Social Security | Each person has a benefit, a claim age and a basis row. Split one household amount into two. Enter **1** as the basis for an amount at the claim age. Until you split it, the whole amount starts at your claim age. |
   | Claim age | Use a whole number from **62 to 70**. |
   | **RMD start age** | Leave it blank. Do not copy the 75 of the older file. |
   | Wages of the year before | From age 50, enter each person's wages of the opening year. A blank is estimated from this year's salary. |
   | Shares the HSA can pay | Enter the three HSA-qualified shares. They start at **0%**, and then the HSA pays nothing toward these costs. |
   | **Health plan coverage for HSA savings** | Enter **1** for self-only or **2** for family. |
   | Past tax returns | Enter them if someone is retired and 65 or over in the first two plan years. |

5. Copy the settings you changed on **Income_Targeting** and **Risk_Settings**. Do not copy **Tax_Tables**, because the new workbook has its own figures.
6. On **Summary**, choose **Calculate plan**. Run market risk again if you use it.

## What you should see

Pages 5 and 6 of the new report list the same household, balances, income and spending as the old one.

## If it differs

The results can differ even when every entry matches, because this version applies more rules and newer tax figures. First compare the inputs on pages 5 and 6. Then compare the first year on **Annual Detail** line by line.

## Next

[Compare and save](compare-and-save.md). Guides for old workbooks stay with their release, for example [v1.3.0](https://github.com/Jon-275/portfolio-workbench/blob/v1.3.0/docs/input-reference.md), [v1.7.0](https://github.com/Jon-275/portfolio-workbench/blob/v1.7.0/docs/input-reference.md) and [v1.8.0](https://github.com/Jon-275/portfolio-workbench/blob/v1.8.0/docs/input-reference.md).
