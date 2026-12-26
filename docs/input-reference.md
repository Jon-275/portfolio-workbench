# Inputs reference

Find your input by the section title in [Plan Inputs](#plan-inputs) or by the [v1.3.0 row numbers](#earlier-v130-workbook). Use opening-year prices unless a cell says otherwise.

[Workbook guide](model-guide.md#inputs) · [Calculation rules](model-methods.md)

<a id="plan-inputs-in-v140"></a>

## Plan Inputs

Choose the scenario before entering figures. Check the active values as you work. A note that ends in **Shared by all scenarios** marks an entry that applies to every scenario. The **Units** column says what each number is. The **Status** column shows the age behind a birth year and, once the plan is calculated, the savings limits of the first plan year. Limits for years after 2027 are the plan's estimates.

| Section | What to enter or review |
| --- | --- |
| Household and plan dates | Set the opening year, your birth year, retirement age and **Plan through age**. Enter a spouse's birth year for **Joint**. The plan uses the age each person reaches in the opening year, so the ages change when you change that year. Enter a [birth month](#birth-month) only if the plan asks for it. In each scenario, use the **State tax jurisdiction** and **Household filing profile** dropdowns. [Available states](model-guide.md#state-choices). |
| Pay and retirement income | Enter wages before taxes and deductions. Set the number of earners for a Joint plan. Enter your own yearly Social Security, your claim age, a whole number from **62 to 70**, and [which age the amount is for](#which-age-the-amount-is-for). In a Joint plan enter the same three for the spouse. For a plan that starts in retirement, leave pay blank. Use one earner for a Single plan and enter spouse information for Joint. |
| Savings and contributions | Enter account balances at the start of the plan. Enter annual contributions and any employer match separately. Choose the health savings account (HSA) owner here. Enter last year's wages from your employer if you save in a 401(k) and are 50 or over. Enter your HSA coverage: **1** for self-only or **2** for family. It sets the [yearly HSA limit](model-methods.md#yearly-hsa-limits). |
| Spending and healthcare | Include healthcare in working-year spending. Enter retirement living costs and retirement healthcare budgets separately. Use **0** for a period you model with no spending. Enter past-return information here when someone has Medicare in the first two plan years. Then enter the share of each healthcare budget your HSA can cover, before Medicare and at age 65 or older. At **0%** the HSA pays none of that budget. [How the HSA pays](model-methods.md#what-an-hsa-pays). |
| Review your plan | Resolve any input messages and open **Summary** for the base result. |
| Investment and cost assumptions | Review working-year and retirement investment profiles, growth, inflation, fees and the withdrawal rate used for the spending benchmark. |
| Other income and housing details | Enter other taxable income, tax-exempt interest and the portion paid in cash. For mortgage principal and interest already included in spending, enter the payment, final calendar year and months paid in that year. |
| Account access, withdrawals and taxes | Enter ownership, Roth access, brokerage cost basis, planned Roth conversions, withdrawal order, and relevant loss carryforwards. |
| Detailed healthcare | Enter coverage, Medicare dates, premiums, out-of-pocket costs and applicable Marketplace details. |
| Survivor and long-term care | Review survivor assumptions for `Joint` and enter any care costs and the share an HSA can cover. Use the notes beside each field for how to leave these assumptions out. |
| One-time expenses | Enter an expense, calendar year and cost in the final section. A cost applies to every scenario that includes that year. |

### Social Security claim age

**Social Security claim age** must be a whole number from **62 to 70**. Retirement benefits cannot start before 62, and waiting past 70 adds nothing. This row does not cover disability or survivor benefits that start earlier.

| Your situation | What to enter |
| --- | --- |
| You have not claimed | The age at which you plan to claim. |
| You already receive benefits | The age when you claimed, or **70** if you claimed after 70. |
| You are over 70 and have not claimed | **70**. |
| You will have no benefit | **0** for the benefit, and any age from 62 to 70. In a Joint plan it still sets when a survivor's benefit starts. An age such as 99 no longer means "never". |

With any other entry the plan has no result, and the message at the top of **Plan Inputs** names the row. The plan never picks an age for you. In a **Joint** plan the spouse's claim age has the same limits, and **0** in the spouse's benefit row means no benefit.

### Each person's benefit

Enter one yearly amount for each person, before tax and in opening-year prices, then say [which age it is for](#which-age-the-amount-is-for). Use the figure before the next January increase. If benefits have started, enter the amount before anything is withheld for wages. The plan works out what wages withhold, so an amount already reduced for them would count them twice.

- **Joint:** enter the spouse's own benefit in **Spouse Social Security benefit in opening-year dollars**. If the spouse has none, enter **0** there and any age from 62 to 70. Both rows need a number.
- **Single:** the plan does not read the spouse rows.
- **From an earlier version:** earlier workbooks had one amount for the household. If yours held both people's benefits, split it: your part in your row and the spouse's part in the spouse's row. Until you do, the whole amount starts at your claim age. Enter **1** in the basis row of each part that is the amount at the claim age.

The amount after a first death is a share of both benefits together. The share also counts a spouse's benefit that they had not claimed yet. If the first death comes before your claim age, no benefit is paid until you reach it, even if your spouse was already paid. **Summary** then says when benefits stop and when they start again. See [Social Security for two people](model-methods.md#social-security-for-two-people).

### Which age the amount is for

A Social Security statement gives an amount for each claim age. Say in **Social Security benefit basis** which one you entered. Each person has their own row.

| Your amount | Enter |
| --- | --- |
| The amount at your claim age | **1**. The plan uses it as it is. |
| The amount at your [full retirement age](glossary.md#fra) | **2**. The plan lowers it for an earlier claim and raises it for a later one. |
| You reach your claim age by the opening year | **1**, with the yearly amount before anything is withheld for wages, or the amount at your claim age if you have not claimed yet. The plan does not accept **2** here. |
| No benefit | Leave the row blank, with **0** as the amount. **1** and **2** are also accepted. |

With an amount and a blank here the plan has no result, and the message at the top of **Plan Inputs** names the row. The plan never assumes which age an amount is for. A new workbook starts with **1** in your row, for the example's own benefit. Check it when you enter yours. [How the amount changes with the claim age](model-methods.md#social-security-for-two-people).

### Birth month

Wages can reduce a Social Security benefit that starts before 67. In the year a person reaches 67 only the months before their birthday month count, so the plan then needs that month.

Enter a whole month from **1** to **12** in **Your birth month** or **Spouse birth month** if that person does all of this:

- claims Social Security before 67
- has a benefit
- has wages in the year they reach 67. After a first death all wages are the primary's.

Otherwise leave the row blank. If the plan needs a month that is not there, it has no result, and the message at the top of **Plan Inputs** names the row. The plan never assumes a month. A test to a later age on **Risk Results** can reach the year of 67 when the plan itself ends before it. The plan then keeps its result, and only the market run stops and asks for the month. A `Single` plan does not read the spouse row. [How wages reduce a benefit](model-methods.md#wages-before-full-retirement-age).

### Account access, withdrawals and taxes

Choose the opening Roth account type and identify who owns the balances. Enter the first contribution tax year and any amounts already available for withdrawal. For a workplace plan, enter its confirmed withdrawal age. Use **126** for unconfirmed access. For `Single`, assign the traditional account and health savings account to yourself.

### Detailed healthcare and Medicare returns

Use the annual retirement healthcare budgets for an estimate before and after Medicare. This mode also includes a Medicare income surcharge when applicable, by the same table as detailed healthcare. It counts everyone who is retired and 65 or over as having Medicare. For coverage and costs by person, use **Detailed healthcare** and resolve any missing coverage or return information.

The surcharge of a year follows the tax return of two years earlier. If someone has Medicare in the first or second plan year, enter the filing status, tax year and income of the past return that year uses, in either healthcare mode. The rows are at the end of **Spending and healthcare**. The first plan year uses the return for the year before the opening year, and the second uses the opening year's return. Use the status on each return. The household filing profile applies to the opening year of the plan. A plan with a past return missing has no result, and the message at the top of the sheet names the row to fill in. Enter **0** only if the income was 0.

### One-time expense example

| Expense | Year | Cost in opening-year dollars |
| --- | ---: | ---: |
| Roof replacement | 2032 | $12,000 |

Enter each expense once. The planner adds costs in the same year and adjusts them for inflation. Use the annual budget for ongoing home expenses.

## Earlier v1.3.0 workbook

On **Inputs**, choose a scenario in **B4**, then edit its shaded cells. Column B shows the active values. The sections below follow the rows in v1.3.0.

### Ages, pay and assumptions

**Rows 7–16.**

Name the scenario, enter your age and choose your retirement age. For `Joint`, also enter your spouse’s age. Enter wages before taxes and deductions. Annual wage growth includes inflation: 5% takes $80,000 to $84,000 in the next projected year.

Choose investment profiles for working years and retirement in rows 15–16. Review each profile on **Asset_Allocation**.

### Accounts and savings

**Rows 25–35.**

Enter opening account balances and annual savings. Include each owner's first Roth IRA tax year and the Roth IRA contributions and conversions already available to withdraw.

Choose one type for the opening Roth balance: **1 = Roth IRA**, **2 = workplace Roth**. Use a separate estimate for a mix of both types or inherited accounts. Rows 90–98 set ownership and access details.

Enter 401(k) contributions before tax for the whole household, in row 32. They rise with inflation. Each person saves at most the yearly limit, $25,500 in 2027 and more from age 50. What you asked for above it stays in pay and is taxed. With two wage earners, **Primary share of combined wages** splits the pay, the contributions and the employer match. With one wage earner the plan takes that person to be you. If only your spouse works, enter 2 earners and a primary share of 0%. Enter the match for the whole household in row 33. Each person's saving and match together stay within a second limit, $75,000 in 2027 or pay if that is less. What is above it is not added, and **Projection** shows it as **Match not made** for each person. [Yearly 401(k) limits](model-methods.md#yearly-401k-limits)

Enter each person's opening-year Social Security wages from this employer in rows 38 and 39. They decide whether a catch-up from age 50 is possible in the first plan year. Wages above the threshold, $155,000 for 2027, end it. Enter **0** if there were none. If you leave a row blank, the plan uses that person's current salary and says so beside the row and in the reports. Later years use the plan's own wages. [Catch-ups that must be Roth](model-methods.md#catch-ups-that-must-be-roth)

Enter the household's health savings account (HSA) contributions in row 34. They rise with inflation and stop at a yearly limit, $4,500 for self-only coverage and $9,000 for family coverage in 2027, with $1,000 more from age 55. Row 37 says which coverage you have: **1** is self-only and **2** is family. If you leave it blank, the plan uses family for **Joint**, and self-only for **Single** and, if you own the account, after a death. It says so beside the row and in the reports. Saving ends in the year the account's owner reaches Medicare age. [Yearly HSA limits](model-methods.md#yearly-hsa-limits)

Enter the annual Roth IRA savings target for the people in the plan. It rises with inflation, but available cash, wages, contribution limits and income rules can reduce the amount saved. The model assumes these are the only IRA contributions. Estimate backdoor Roth contributions and tax separately.

### Spending and healthcare budgets

**Rows 36–43.**

| Input | What to include |
| --- | --- |
| Current spending | Working-year living costs, including healthcare. |
| Retirement spending | Living costs. Enter retirement healthcare separately. |
| Mortgage principal and interest | Include it in spending and enter the same payment in row 38. Enter its final year and months paid in rows 39–40. This keeps that payment fixed until it ends. Keep property tax and insurance in ongoing spending. |
| Withdrawal rate | Used for the spending benchmark on Planning Metrics. It does not establish whether each year's bills are covered. |
| Healthcare before and after Medicare | Annual budgets used when detailed healthcare is off. For `Joint`, the model splits each budget evenly and switches each person's share at 65. For `Single`, enter the full budget for one person. |

Leave pay and current spending blank if the plan starts in retirement. Leave retirement spending blank if the plan ends before retirement. Enter **0** for an included period with no spending. Tests through age 100 or 105 still need retirement spending if they reach retirement.

### Benefits, conversions and end age

**Rows 44–53.**

Enter your yearly Social Security, claim age (see [Social Security claim age](#social-security-claim-age)), outside tax-exempt interest, planned Roth conversions, withdrawal order and the taxable income ceiling. Enter the brokerage cost basis from your records and any other taxable income. Choose an end age up to **125**.

Rows 86–89 set how much outside income is available as cash and when other taxable income starts and stops. Count tax-exempt interest once across investment returns and outside income.

**Income_Targeting** compares a conversion in one year. Enter a planned conversion here to see its effect over the full plan. [Withdrawal and conversion rules](model-methods.md#withdrawals-and-taxes)

### Survivor, care and withdrawal settings

**Rows 54–69.**

- **Survivor (Joint only).** Enter your age at the first death in row 54, or **999** to keep a two-person plan. Survivor assumptions start the following year. Set shares of combined Social Security, spending and healthcare in rows 55–57. The Social Security share is a percentage from 0% to 100% of both people's benefits together.
- **Long-term care:** enter start age, annual cost and duration in rows 58–60. Use **999** as the start age to leave it out. The model adds one period of care and adjusts its cost for inflation.
- **Traditional account tax estimate:** row 61 sets the rate used for after-tax net worth.
- **Required withdrawals:** leave row 67 blank for the start age the law sets for the account owner's birth year: 72 if born in 1950 or earlier, 73 if born from 1951 to 1959, and 75 if born in 1960 or later. The age for people born in 1959 is an estimate until the IRS rules are final. Enter a whole age from 72 to 120 only to test another start age; the workbook then says how it differs from the law.
- **Fixed early withdrawals:** rows 68–69 set the 72(t)/SEPP option and rate. Review the [model's withdrawal rules](model-methods.md#withdrawals-and-taxes) before using it.

### One-time expenses

**Rows 75–82.**

Enter a description, calendar year and cost in today's dollars. These entries apply to all scenarios. Bills in the same year are added together and adjusted for inflation until due. Flexible spending cuts do not reduce them.

### Cash and account access

**Rows 86–98.**

| Rows | What to enter |
| --- | --- |
| 86–88 | The cash share of other taxable income and its start and end ages. The full income counts as taxable during those years. Use start age **0** for the first projected year, or the same start and end age for a one-time payment. |
| 89 | The cash share of outside tax-exempt interest. |
| 90–92 | Your share of the opening Roth balance, your share of Roth IRA savings and your spouse's first Roth IRA tax year. The remaining shares belong to your spouse. |
| 93–96 | Each owner's first workplace Roth tax year and confirmed withdrawal age. Use tax year **0** if unknown. Age **126** means **Access unconfirmed**; replace it with the confirmed plan age. |
| 97 | The owner of the combined pre-tax IRA and 401(k) balance. This owner determines withdrawal rules, required distributions and the last conversion age. Conversions go to that owner's Roth IRA. |
| 98 | **1** to include eligible Roth IRA savings, **0** to leave them out. |

The opening Roth balance and its currently available amount use the same owner shares. The model projects whole years and uses age **60** for the age-59½ rule. [Account-access rules and limits](model-methods.md#when-roth-savings-become-available)

### Healthcare by person

**Rows 101–124 and 72.**

Keep row 101 at **0** to use household budgets in rows 42–43. Set it to **1** to enter costs for each person. Use annual costs at opening-year prices.

| Rows | What to enter |
| --- | --- |
| 102–103 | Pre-Medicare coverage code from the table below. |
| 104–105 | Confirmed Medicare start age. Use **126** for someone who will not enroll in the model. |
| 106–107 | Premiums before credits, including each person's share of a joint policy. |
| 108–111 | Basic Medicare or Medicare Advantage premiums, then Medigap and other supplemental premiums. Income surcharges are calculated separately. |
| 112–115 | Out-of-pocket costs after insurance, split into costs eligible for HSA reimbursement and other costs. Keep premiums in the premium rows. |
| 116–117 | **1** after confirming Marketplace-credit eligibility, **0** otherwise. Check employer and government coverage, including Medicaid and Medicare. |
| 118–120 | Annual second-lowest-cost silver-plan quotes for both eligible people, you only and your spouse only. |
| 121 | The HSA owner, used in both healthcare modes. **1** is you and **2** is your spouse. A `Joint` plan accepts a blank only when it has no HSA balance or contribution. |
| 122–123 | Federal adjusted gross income plus tax-exempt interest for the year before the opening year, then the opening year. Enter **0** if it was zero. Leave **-1** when no return is needed; a needed return must be entered. |
| 124 | The share of long-term care costs confirmed eligible for HSA reimbursement, used in both healthcare modes. Enter **0%** to **100%**. At **0%** the HSA pays none of this care. |
| 72 | Your spouse's age in the first year their Marketplace credit applies, for example after employer coverage ends. Leave blank or **0** to start it at retirement. Row 117 must still be **1**. |

| Coverage code | Meaning |
| --- | --- |
| 0 | No coverage entered |
| 1 | Marketplace |
| 2 | Other coverage |
| 3 | COBRA |
| 4 | Marketplace with confirmed Medicare ineligibility after 65 |

For `Single`, use only your coverage and costs. Assign the HSA to yourself in row **121**. Open **Healthcare** and resolve missing coverage or income inputs before running market risk.

### Tax, filing and shared settings

**Rows 126–142.**

| Row | What to enter |
| --- | --- |
| 126 | Your share of combined wages for `Joint`, used for payroll taxes by earner. |
| 127–128 | Unused federal and California capital losses from prior returns, as positive amounts. The California loss applies only to a `CA` scenario. |
| B130 | The year your starting ages and balances apply to. The forecast begins the following year. |
| B131 | Annual investment fee. Use **0** if the returns already include it. The fee is applied after investment growth and affects all scenarios. |
| B132 | Medical inflation, or blank to use general inflation. |
| 136 | State tax jurisdiction. In the highlighted scenario column, choose `CA` for California or `FL` for Florida. The household must live there all year. Column B shows the active choice. |
| 137 | Household filing profile. In the same shaded column, choose `Joint` for Married Filing Jointly or `Single` for one person. Column B shows the active choice. |
| 138–139 | Filing statuses used on the two past returns. Choose `MFJ` or `Single` as actually filed. |
| 140–141 | Tax years of those returns, in the same order as rows 138–139 and the income amounts in rows 122–123. |
| B142 | Medicare return history check. Follow the message if a past return needed by the plan is missing or invalid. |

For `Single`, enter one person’s wages, benefits, spending and account balances. Set wage earners to **1** in row **11**. Choose yourself as the traditional account owner in row **97** and HSA owner in row **121**. Spouse and survivor assumptions apply to `Joint` plans.

**Summary** shows the opening filing status, state and tax rules version. Run market risk again after changing the filing profile or state. Past-return entries apply when someone has Medicare in plan year 1 or 2, in either healthcare mode.

Check the status messages on Inputs before returning to **Summary**.
