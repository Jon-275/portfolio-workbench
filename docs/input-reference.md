# Inputs

Look up an entry of **Plan Inputs** by its row, or an entry for funds and mixes. To enter a whole plan, follow the steps for [one person](use-cases/plan-for-one.md) or [a couple](use-cases/plan-for-a-couple.md).

<a id="plan-inputs-in-v140"></a>

## Plan Inputs

In the **Units** column, **today's $** means opening-year prices. The plan raises these amounts with inflation. **$** means a balance or an amount of one year as it stands. "You" are the person the workbook also calls primary.

A note that ends in **Shared by all scenarios** marks an entry for every scenario. The **Status** column shows the age behind a birth year and, while the results are up to date, the savings limits of the first plan year. After you change an entry, choose **Calculate plan** on **Summary**.

### Household and plan dates

| Row | Entry | Unit | What to enter |
| ---: | --- | --- | --- |
| 8 | **Opening year** | year | The year your ages and balances belong to. The forecast starts the next year. Used by all scenarios. |
| 9 | **State tax jurisdiction** |  | The state where everyone lives all year. [State choices](model-guide.md#state-choices) |
| 10 | **Household filing profile** |  | `Single` for one person or `Joint` for Married Filing Jointly. |
| 11 | **Scenario name** |  | Your own name for this set of entries. |
| 12 | **Your birth year** | year | The year you were born. The plan uses the age you reach in the opening year. |
| 13 | **Your birth month** | month | Only if the plan asks. [Birth month](#birth-month) |
| 14 | **Spouse birth year (Joint only)** | year | As row 12, for your spouse. |
| 15 | **Spouse birth month (Joint only)** | month | Only if the plan asks. [Birth month](#birth-month) |
| 16 | **Retirement age** | age | Your age in the first year without wages. It ends all pay in the household. If you are already retired, enter your age in the opening year or lower. |
| 17 | **Plan through age** | age | Your age in the last year of the plan, up to 125. For a couple, allow for the younger person. |

### Pay and retirement income

| Row | Entry | Unit | What to enter |
| ---: | --- | --- | --- |
| 19 | **Number of wage earners** | 1 or 2 | 1 or 2. If only your spouse works, enter 2 and set row 73 to 0%. |
| 20 | **Household gross wages** | today's $ | Yearly pay of everyone before taxes and deductions. Leave it blank if nobody works. |
| 21 | **Your Social Security, annual benefit** | today's $ | Before tax, before the next January increase and before anything is withheld for wages. [Each benefit](#each-persons-benefit) |
| 22 | **Social Security claim age** | age | A whole number from 62 to 70. [Claim age](#social-security-claim-age) |
| 23 | **Spouse Social Security benefit in opening-year dollars** | today's $ | As row 21, for your spouse. Enter 0 for no benefit. |
| 24 | **Spouse Social Security claim age** | age | As row 22, for your spouse. |
| 25 | **Primary Social Security benefit basis** | 1 or 2 | 1 for the amount at the claim age, 2 for the amount at full retirement age. [Which age](#which-age-the-amount-is-for) |
| 26 | **Spouse Social Security benefit basis** | 1 or 2 | As row 25, for your spouse. |

### Savings and contributions

| Row | Entry | Unit | What to enter |
| ---: | --- | --- | --- |
| 28 | **Taxable brokerage balance today** | $ | Value of investments in taxable accounts. |
| 29 | **Opening pre-tax IRA or 401(k) balance** | $ | All traditional IRA and 401(k) savings. The plan gives them one owner, in row 79. |
| 30 | **Opening Roth balance** | $ | All Roth savings. The type is in row 75. |
| 31 | **HSA balance today** | $ | Balance of the health savings account (HSA). |
| 32 | **Annual pre-tax 401(k) contributions** | today's $ | For the whole household. [Yearly limits](#savings-and-yearly-limits) |
| 33 | **Employer match / profit share** | today's $ | For the whole household. [Yearly limits](#savings-and-yearly-limits) |
| 34 | **HSA contribution** | today's $ | For the household. [Yearly limits](#savings-and-yearly-limits) |
| 35 | **Annual Roth IRA savings target (combined)** | today's $ | For the people in the plan together. Cash, wages and income rules can reduce it. |
| 36 | **HSA account owner** | 1 or 2 | 1 if you own it, 2 if your spouse does. Enter 1 for `Single`. |
| 37 | **Health plan coverage for HSA savings** | 1 or 2 | 1 for self-only, 2 for family. Blank is an estimate. [Yearly limits](#savings-and-yearly-limits) |
| 38 | **Primary opening-year Social Security wages from this employer (W-2 box 3)** | $ | Only from age 50. Blank is estimated from this year's salary. [Wages of the year before](#savings-and-yearly-limits) |
| 39 | **Spouse opening-year Social Security wages from this employer (W-2 box 3)** | $ | As row 38, for your spouse. |

### Spending and healthcare

| Row | Entry | Unit | What to enter |
| ---: | --- | --- | --- |
| 41 | **Current annual spending** | today's $ | Living costs in working years, with healthcare and mortgage included. |
| 42 | **Retirement annual spending** | today's $ | Living costs in retirement, with a mortgage included and healthcare left out. |
| 43 | **Healthcare cost, pre-Medicare** | today's $ | Yearly premiums and care costs before 65, for the household. |
| 44 | **Healthcare cost, age 65+** | today's $ | Yearly Medicare, supplemental and out-of-pocket costs. The income surcharge is added for you. |
| 45 | **HSA-qualified share of healthcare cost, pre-Medicare** | % | The part of row 43 that your HSA can pay. At 0% it pays none. |
| 46 | **HSA-qualified share of healthcare cost, age 65+** | % | The part of row 44 that your HSA can pay. At 0% it pays none. |
| 47 | **Filing status for the return before the opening year** |  | `MFJ` or `Single`, as on that return. [Past returns](#detailed-healthcare-and-medicare-returns) |
| 48 | **Tax year of the return before the opening year** | year | The year on that return. |
| 49 | **Medicare income from the return before the opening year** | $ | Adjusted gross income plus tax-exempt interest. **-1** means not entered. |
| 50 | **Filing status for the opening-year return** |  | `MFJ` or `Single`, as on that return. |
| 51 | **Tax year of the opening-year return** | year | The year on that return. |
| 52 | **Medicare income from the opening-year return** | $ | Adjusted gross income plus tax-exempt interest. **-1** means not entered. |

Leave row 41 blank if the plan starts in retirement. Leave row 42 blank if the plan ends before retirement. Tests through age 100 or 105 still need it if they reach retirement.

### Investment and cost assumptions

| Row | Entry | Unit | What to enter |
| ---: | --- | --- | --- |
| 56 | **Investment mix during working years** |  | One of your three mixes or a starter mix. [Funds and mixes](#funds-and-mixes) |
| 57 | **Investment mix in retirement** |  | As row 56, from the first retirement year. |
| 58 | **Annual wage growth** | % | The full yearly raise, including inflation. 5% takes $80,000 to $84,000 in the next year. |
| 59 | **Inflation (CPI)** | % | Yearly rise in general prices. It also raises tax limits and Social Security. |
| 60 | **Adviser or account fee (not fund fees)** | % | What an adviser or the account charges. Leave fund fees out. Used by all scenarios. |
| 61 | **Annual healthcare inflation** | % | Yearly rise in healthcare budgets, premiums and long-term care. Blank uses row 59. Used by all scenarios. |
| 62 | **Safe withdrawal rate** | % | Used only for the spending benchmark on **Planning Metrics**. It does not change whether bills are paid. |

### Other income and housing details

| Row | Entry | Unit | What to enter |
| ---: | --- | --- | --- |
| 64 | **Other taxable income** | today's $ | Yearly taxable income apart from wages, such as a pension or rent. It rises with inflation, so a fixed pension is overstated. |
| 65 | **Cash share of other taxable income** | % | The part you can spend. 100% for a pension. |
| 66 | **Other taxable income starts at age** | age | Your age when it starts. 0 means from the first year. |
| 67 | **Other taxable income ends at age** | age | Your age in its last year. For one payment, use the same start and end age. |
| 68 | **Tax-exempt (municipal) interest** | today's $ | Interest from outside the accounts in this plan. Count it once. |
| 69 | **Cash share of tax-exempt interest** | % | The part paid to you in cash. |
| 70 | **Fixed non-inflating spending (mortgage P&I)** | $ per year | Mortgage principal and interest that is already in rows 41 and 42. It stays fixed until it ends. Keep property tax and insurance in spending. |
| 71 | **Final calendar year of that payment** | year | The year of the last payment. |
| 72 | **Months paid in that final year** | months | 1 to 12. January counts as 1. |
| 73 | **Primary share of combined wages** | % | Your part of the pay when two people work. It starts at 50%. It also splits 401(k) saving and the match. |

### Account access, withdrawals and taxes

| Row | Entry | Unit | What to enter |
| ---: | --- | --- | --- |
| 75 | **Opening Roth type: 1 = Roth IRA, 2 = workplace Roth** | 1 or 2 | One type for the whole opening balance. |
| 76 | **Primary first Roth IRA tax year** | year | The first tax year of your Roth IRA. 0 if unknown. |
| 77 | **Opening Roth IRA basis accessible today** | $ | Roth IRA contributions and conversions you could withdraw now. |
| 78 | **Cost basis in taxable account TODAY** | $ | What you paid for the investments in row 28, from your brokerage records. |
| 79 | **Traditional account owner** | 1 or 2 | 1 for you, 2 for your spouse. Enter 1 for `Single`. This person's age sets access, required withdrawals and the last conversion. |
| 80 | **Primary share of opening Roth** | % | Your part of rows 30 and 77. Not used for `Single`. |
| 81 | **Primary share of Roth IRA savings** | % | Your part of row 35. Not used for `Single`. |
| 82 | **Spouse first Roth IRA tax year** | year | The first tax year of your spouse's Roth IRA. 0 if unknown. |
| 83 | **Primary workplace Roth first tax year** | year | 0 if unknown. Then the plan cannot use this money. |
| 84 | **Spouse workplace Roth first tax year** | year | 0 if unknown. Then the plan cannot use this money. |
| 85 | **Primary first workplace distribution age** | age | The age your plan confirms for withdrawals. 126 if unconfirmed. |
| 86 | **Spouse first workplace distribution age** | age | As row 85, for your spouse. |
| 87 | **Include eligible Roth IRA savings?** | 0 or 1 | 1 to add new Roth IRA savings, 0 to leave them out. |
| 88 | **Withdrawal order: 1 = taxable first, 2 = fill brackets** | 1 or 2 | 1 or 2. [Withdrawal order](model-methods.md#withdrawals-and-taxes) |
| 89 | **Annual Roth conversion once retired** | today's $ | Moved every year from retirement to the age in row 91. [Test a Roth conversion](use-cases/test-a-conversion.md) |
| 90 | **Ordinary TAXABLE income ceiling (today's $)** | today's $ | Used with order 2 only. Income after the standard deduction. |
| 91 | **Last conversion age (traditional owner)** | age | The owner's age in the last conversion year. |
| 92 | **RMD start age** | age | Leave it blank for the age the law sets. [Start age](#account-access-withdrawals-and-taxes) |
| 93 | **Use a 72(t)/SEPP election? 1 = yes, 0 = no** | 0 or 1 | 1 for fixed yearly payments before 60. [Retire before 60](use-cases/retire-before-60.md) |
| 94 | **72(t) payment as % of traditional balance** | % | The payment as a share of the balance. The workbook does not check it. Use a rate from an IRS method. |
| 95 | **Effective tax rate on the traditional balance** | % | Used only to estimate after-tax net worth. |
| 96 | **Opening federal capital loss carryforward** | $ | Unused loss from your last federal return, as a positive amount. |
| 97 | **Opening California capital loss carryforward** | $ | Only a `CA` scenario uses it. |

**RMD start age.** Blank uses the age the law sets for the owner's birth year: 72 if born in 1950 or earlier, 73 if born from 1951 to 1959, and 75 if born in 1960 or later. The age for people born in 1959 is an estimate until the IRS rules are final. Enter a whole age from 72 to 120 only to test another start age.

The plan uses whole years and age **60** for the age-59½ rule. [Account-access rules](model-methods.md#when-roth-savings-become-available)

### Detailed healthcare

| Row | Entry | Unit | What to enter |
| ---: | --- | --- | --- |
| 99 | **Detailed healthcare model?** | 0 or 1 | 0 for the two yearly budgets in rows 43 and 44, 1 for costs by person. |
| 100 | **Primary pre-Medicare coverage** | code | A [coverage code](#detailed-healthcare). |
| 101 | **Spouse pre-Medicare coverage** | code | A [coverage code](#detailed-healthcare). |
| 102 | **Primary Medicare starts at age** | age | The confirmed age. 126 for someone who will not enroll. |
| 103 | **Spouse Medicare starts at age** | age | The confirmed age. 126 for someone who will not enroll. |
| 104 | **Primary pre-Medicare gross premium** | today's $ | Before credits. Use each person's share of a joint policy. |
| 105 | **Spouse pre-Medicare gross premium** | today's $ | Before credits. Use each person's share of a joint policy. |
| 106 | **Primary Medicare basic premium** | today's $ | Basic Medicare or Medicare Advantage premiums. Leave out the income surcharge. |
| 107 | **Spouse Medicare basic premium** | today's $ | As row 106, for your spouse. |
| 108 | **Primary Medigap and other premiums** | today's $ | Medigap and other supplemental premiums. |
| 109 | **Spouse Medigap and other premiums** | today's $ | As row 108, for your spouse. |
| 110 | **Primary qualified out-of-pocket costs** | today's $ | Costs after insurance that an HSA can pay. Leave premiums out. |
| 111 | **Spouse qualified out-of-pocket costs** | today's $ | As row 110, for your spouse. |
| 112 | **Primary other out-of-pocket costs** | today's $ | Costs after insurance that an HSA cannot pay. |
| 113 | **Spouse other out-of-pocket costs** | today's $ | As row 112, for your spouse. |
| 114 | **Primary eligible for Marketplace credit?** | 0 or 1 | 1 after you confirm it, 0 otherwise. Check employer, Medicaid and Medicare coverage. |
| 115 | **Spouse eligible for Marketplace credit?** | 0 or 1 | As row 114, for your spouse. |
| 116 | **Marketplace benchmark: both eligible** | today's $ | Yearly price of the second-lowest-cost silver plan for both of you. |
| 117 | **Marketplace benchmark: primary only** | today's $ | The same price for you alone. |
| 118 | **Marketplace benchmark: spouse only** | today's $ | The same price for your spouse alone. |
| 119 | **Legacy Marketplace income reference** | today's $ | Keep it above 0. It sets only a reference ratio on **Projection** and changes no other result. |
| 120 | **Spouse Marketplace credit starts at age** | age | Your spouse's age in the first year of their credit. Blank or 0 starts it at retirement. |

| Coverage code | Meaning |
| --- | --- |
| 0 | No coverage entered |
| 1 | Marketplace |
| 2 | Other coverage |
| 3 | COBRA |
| 4 | Marketplace with confirmed Medicare ineligibility after 65 |

**The Marketplace credit needs three things:** row 99 at 1, coverage code 1 or 4, and 1 in row 114 or 115. The credit is zero when income is below 100% or above 400% of the poverty guideline. [Tax rates and healthcare credits](model-methods.md#tax-rates-and-healthcare-credits)

### Survivor and long-term care

| Row | Entry | Unit | What to enter |
| ---: | --- | --- | --- |
| 122 | **SURVIVORSHIP: your age at first death (999 = off)** | age | Your age when the first person dies, or 999 for never. You are the survivor. |
| 123 | **Survivor’s share of combined Social Security** | % | The survivor's part of both benefits together. |
| 124 | **Survivor spending as % of the couple's** | % | The survivor's part of living costs. It also applies to the mortgage payment in row 70. |
| 125 | **Survivor healthcare as % of the couple's** | % | The survivor's part of healthcare. |
| 126 | **LONG-TERM CARE: start age (999 = off)** | age | Your age when care starts, or 999 for none. |
| 127 | **Long-term care annual cost (today's $)** | today's $ | One yearly cost. It rises with healthcare inflation. |
| 128 | **Long-term care duration (years)** | years | One period of care. |
| 129 | **HSA-qualified share of long-term care** | % | The part of this care that your HSA can pay. At 0% it pays none. |

The plan treats you as the survivor, from the year after the first death. To test the other person, swap the two people in a second scenario. [Plan for a couple](use-cases/plan-for-a-couple.md)

### One-time expenses

| Expense | Year | Cost in opening-year dollars |
| --- | ---: | ---: |
| Roof replacement | 2032 | $12,000 |

Enter each expense once, in rows 132 to 139. The plan adds costs in the same year and raises them with inflation. A cost applies to every scenario that includes that year. Use the yearly budget for ongoing home expenses.

## Social Security entries

### Social Security claim age

**Social Security claim age** must be a whole number from **62 to 70**. Retirement benefits cannot start before 62, and waiting past 70 adds nothing. This row does not cover disability or survivor benefits that start earlier.

| Your situation | What to enter |
| --- | --- |
| You have not claimed | The age at which you plan to claim. |
| You already receive benefits | The age when you claimed, or **70** if you claimed after 70. |
| You are over 70 and have not claimed | **70**. |
| You will have no benefit | **0** for the benefit, and any age from 62 to 70. In a Joint plan it still sets when a survivor's benefit starts. |

Any other entry stops the plan. **Calculate plan** gives no new result, and the message at the top of **Plan Inputs** names the row. The plan never picks an age for you. In a **Joint** plan the spouse's claim age has the same limits, and **0** in the spouse's benefit row means no benefit.

### Each person's benefit

Enter one yearly amount for each person, before tax and in opening-year prices, then say [which age it is for](#which-age-the-amount-is-for). Use the figure before the next January increase. If benefits have started, enter the amount before anything is withheld for wages. The plan subtracts for wages itself. Do not subtract first.

- **Joint:** enter the spouse's own benefit in **Spouse Social Security benefit in opening-year dollars**. If the spouse has none, enter **0** there and any age from 62 to 70. Both rows need a number.
- **Single:** the plan does not read the spouse rows.

The amount after a first death is a share of both benefits together. The share also counts a spouse's benefit that they had not claimed yet. If the first death comes before your claim age, benefits stop until you reach that age. **Summary** then says when benefits stop and when they start again. See [Social Security for two people](model-methods.md#social-security-for-two-people).

### Which age the amount is for

A Social Security statement gives an amount for each claim age. Say which one you entered in **Primary Social Security benefit basis**, and in **Spouse Social Security benefit basis** for a spouse.

| Your amount | Enter |
| --- | --- |
| The amount at your claim age | **1**. The plan uses it as it is. |
| The amount at your [full retirement age](glossary.md#fra) | **2**. The plan lowers it for an earlier claim and raises it for a later one. |
| You reach your claim age by the opening year | **1**. If you have claimed, enter the yearly amount before anything is withheld for wages. If not, enter the amount at your claim age. The plan does not accept **2** here. |
| No benefit | Leave the row blank, with **0** as the amount. **1** and **2** are also accepted. |

With an amount and a blank here the plan has no result, and the message at the top of **Plan Inputs** names the row. The plan never assumes which age an amount is for. A new workbook starts with **1** in your row, for the example's own benefit. Check it when you enter yours. [How the amount changes with the claim age](model-methods.md#social-security-for-two-people).

### Birth month

Wages can reduce a Social Security benefit that starts before 67. In the year a person reaches 67 only the months before their birthday month count, so the plan then needs that month.

Enter a whole month from **1** to **12** in **Your birth month** or **Spouse birth month** if that person does all of this:

- claims Social Security before 67
- has a benefit
- has wages in the year they reach 67. After a first death all wages are the primary's.

Otherwise leave the row blank. If the plan needs a month that is not there, it has no result, and the message at the top of **Plan Inputs** names the row. The plan never assumes a month. A market test can run to a later age than your plan and reach the year you turn 67. The plan then keeps its result, and only the market run stops and asks for the month. A `Single` plan does not read the spouse row. [How wages reduce a benefit](model-methods.md#wages-before-full-retirement-age).

<a id="savings-and-yearly-limits"></a>

## Savings limits

Enter yearly amounts at opening-year prices. They rise with inflation. The law limits what a person can save, and the plan stops at the limit. What you ask for above it stays in pay and is taxed.

While the results are up to date, **Plan Inputs** shows the limits of the first plan year beside the 401(k) and HSA contributions. The 2027 amounts below are official. The limits of later years are the plan's estimates.

**401(k) contributions.** Enter **Annual pre-tax 401(k) contributions** for the whole household. In 2027 each person saves at most $25,500, and more from age 50. With two wage earners, **Primary share of combined wages** splits the pay, the contributions and the employer match. With one wage earner the plan takes that person to be you. If only your spouse works, enter 2 earners and a primary share of 0%. [Yearly 401(k) limits](model-methods.md#yearly-401k-limits)

**Employer match.** Enter **Employer match / profit share** for the whole household. Each person's saving and match together stay within $75,000 in 2027, or pay if that is less. Extra saving from age 50 does not count toward this limit. Match above the limit is not added, and **Projection** shows it as **Match not made** for each person.

**Wages of the year before.** These rows matter only from age 50. The law makes the extra saving Roth for a person whose own wages from this employer were above $155,000, the amount for 2027. The plan has no Roth 401(k) saving, so it leaves the extra out in the first plan year. Each person is tested on their own wages, not on the household's. Use the employer that sponsors the 401(k). Enter each person's opening-year wages in **Primary opening-year Social Security wages from this employer (W-2 box 3)** and in the row for the spouse.

- Enter **0** if there were none.
- If you leave a row blank, the plan estimates it from this year's salary. A note beside the row and in the reports says so.
- Later years use the plan's own wages. [Catch-ups that must be Roth](model-methods.md#catch-ups-that-must-be-roth)

**HSA contributions.** Enter **HSA contribution** for the household. In 2027 the limit is $4,500 for self-only coverage and $9,000 for family coverage, with $1,000 more when the account owner is 55 or over. **Health plan coverage for HSA savings** says which one you have. Blank means family for `Joint` and self-only for `Single`. If you own the account, it means self-only after a death. A note says so. There is no HSA saving from the year the account owner's Medicare starts. With yearly healthcare budgets that is the year they turn 65. With detailed healthcare it is the Medicare start age you enter. [Yearly HSA limits](model-methods.md#yearly-hsa-limits)

**Roth IRA savings.** Enter **Annual Roth IRA savings target (combined)** for the people in the plan. Available cash, wages, contribution limits and income rules can reduce the amount saved. The model assumes these are the only IRA contributions. Estimate backdoor Roth contributions and tax separately.

<a id="detailed-healthcare-and-medicare-returns"></a>

## Past tax returns for Medicare

The surcharge of a year follows the tax return of two years earlier. If someone has Medicare in the first or second plan year, enter the filing status, tax year and income of the past return that year uses, in either healthcare mode. The rows are at the end of **Spending and healthcare**. A plan that opens in 2026 needs the 2025 return for 2027 and the 2026 return for 2028. Use the status on each return. The household filing profile applies to the opening year of the plan. A plan with a past return missing has no result, and the message at the top of the sheet names the row to fill in. Enter **0** only if the income was 0. In the two income rows **-1** means not entered. Leave it when no return is needed.

With yearly budgets, everyone who is retired and 65 or over counts as having Medicare. With detailed healthcare, the start ages in rows 102 and 103 decide.

## Funds and mixes

The plan invests in the funds you choose. They are examples, not recommendations. [The steps](use-cases/choose-funds.md) · [What each fund figure does](model-guide.md#fund_list) · [Where the figures come from](model-methods.md#where-the-fund-figures-come-from)

### Asset_Allocation entries

| Entry | What to enter |
| --- | --- |
| **Funds in this plan**, rows 6 to 15 | Up to ten funds, each once. Leave the other rows empty. |
| The name of a mix | Your own name for **My mix 1**, **My mix 2** or **My mix 3**. |
| The shares of a mix | Each account's share of each fund. A blank is 0%. Each account's total must be 100%. The model does not repair a total that is off. |

A share belongs to its row, not to the fund's name. After you move or remove a fund, check its shares in all three mixes. The order of the funds also decides which random numbers each one gets, so a new order changes the market results a little.

A starter mix gives every account the same shares. Choosing one leaves your own mixes as they are.

### Your figures for a listed fund

On **Fund_List**, columns I to L replace a listed figure. Leave a cell empty to keep the listed one. The sheet and the report mark each replacement.

| Entry | What to enter |
| --- | --- |
| **Your return before fees** | The yearly growth in dollars, before the fund's fee and including inflation. |
| **Your volatility** | How much yearly returns vary. |
| **Your ordinary income yield** | Interest and other income taxed at ordinary rates, as a share of the price. |
| **Your qualified dividend yield** | Dividends taxed at long-term rates. |
| **Your state-tax answer (Y or N)** | Column Q. **Y** only for a fund of US Treasuries. [Treasury interest and state tax](model-methods.md#treasury-interest-and-state-tax) |

The fund fee and the correlations of a listed fund are fixed. To use a higher fee, enter the listed return less the difference under **Your return before fees**. For a lower fee, add the difference. This is close, not exact. If you lower the return of `SGOV`, `VBIL` or `VGSH`, enter a yield that is lower by the same amount under **Your ordinary income yield**.

### Your own funds

Use rows 40 to 47 of **Fund_List** for a fund that is not in the list, such as a mutual fund. Then choose it on **Asset_Allocation**.

No fund of inflation-protected bonds, such as `VTIP`, is in the list. The plan gives every fund a return that does not follow inflation. If you add such a fund as your own, its return will not rise with inflation in the market test.

| Entry | What to enter |
| --- | --- |
| **Ticker** and **Fund** | A ticker that is not in the list, as text, and the fund's name. |
| **Expected return before fees**, **Fund fee**, **Volatility** and the two yields | All five are needed. Enter 0% where there is none. |
| **Loses value in early-loss tests (Y or N)** | **Y** for stock and property funds. |
| **Moves most like** | The listed fund that moves most like yours. |
| **How closely (0 to 0.99)** | How closely it follows that fund. Use a number near the top for the same kind of fund, and a lower one for a looser match. |
| **Treasury interest, exempt from state tax? (Y or N)** | **N**, unless it is a fund of US Treasuries with no qualified dividends. |

**Status** in column R says **Ready to use.** or names what is missing. You cannot enter single correlations. One that does not fit the others can make the whole table unusable, so the workbook works them out from **Moves most like** and **How closely**.

### If a fund or a mix cannot be used

The plan gives no result until you correct the entry. The message is on **Plan Inputs** and under **Checks of the funds and the chosen mixes** on **Asset_Allocation**.

| The message says | What to do |
| --- | --- |
| A fund **is listed twice. Keep one.** | Remove it from one row, and move its shares to the row you keep. |
| **Choose at least one fund in Funds in this plan.** | Choose a fund in rows 6 to 15. |
| A row **needs a fund from the list.** | Choose the fund from the dropdown. |
| A fund **is not in Fund_List. Check its spelling and capital letters.** | Choose it from the dropdown, or add it to **Your own funds** first. |
| A mix has a share in a row that **has no fund. Choose a fund or enter 0%.** | Do one of the two. |
| An account's share **is not a number.** or is **below 0%** | Enter a share from 0% to 100%. |
| An account **adds to** some other total. **Make it 100%.** | Correct that account's shares in the mix it names. |
| **Add** a fund **to Funds in this plan, or choose one of your mixes.** | A starter mix needs a fund your plan does not have. |
| A fund **needs** a figure or an answer, or has one **that is not a number.** | Fill in that cell of the fund on **Fund_List**. |
| **Enter how closely** a fund **follows** another, **from 0 to 0.99.** | Fill in **How closely (0 to 0.99)** for your own fund. |
| A fund **is in the list. Use Your figure instead.** | Delete it from **Your own funds** and replace the listed figures. |
| A fund **is entered twice in Your own funds. Rename one.** | Give each fund its own ticker. |
| A fund's **income yield is above its return. Lower the yield or raise the return.** | This stops the plan for `SGOV`, `VBIL` and `VGSH` only. For other funds, and your own, it is a note, because a bond fund can pay more than it earns when its price falls. |
| A fund **is marked as Treasury interest, so its qualified dividend yield must be 0%.** | Answer **N**, or enter 0% as its dividend yield. |
| **Choose an investment mix from the list on Plan Inputs.** | Choose both mixes from the dropdowns. |
| **Fund_List has a cell with an error. Clear it and enter a value.** | Look for a cell that shows an error such as `#N/A`. |
| **Use an original copy of the workbook.** | A locked correlation, starter mix or ticker was changed. Copy your entries into a new download. |

<a id="earlier-v130-workbook"></a>
<a id="move-a-plan-from-an-earlier-version"></a>

To bring figures from an older workbook, see [move a plan to a new version](use-cases/move-a-plan.md).
