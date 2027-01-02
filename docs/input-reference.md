# Inputs reference

Find your input by the section title in [Plan Inputs](#plan-inputs). Use opening-year prices unless a cell says otherwise. After you change an entry, choose **Calculate plan** on **Summary**.

[Workbook guide](model-guide.md#inputs) · [Calculation rules](model-methods.md)

<a id="plan-inputs-in-v140"></a>

## Plan Inputs

Choose the scenario before entering figures. Check the active values as you work. A note that ends in **Shared by all scenarios** marks an entry that applies to every scenario. The **Units** column says what each number is. The **Status** column shows the age behind a birth year. While the results are up to date, it also shows the savings limits of the first plan year. Limits for years after 2027 are the plan's estimates.

| Section | What to enter or review |
| --- | --- |
| Household and plan dates | Set the opening year, your birth year, retirement age and **Plan through age**. Enter a spouse's birth year for **Joint**. The plan uses the age each person reaches in the opening year, so the ages change when you change that year. Enter a [birth month](#birth-month) only if the plan asks for it. In each scenario, use the **State tax jurisdiction** and **Household filing profile** dropdowns. [Available states](model-guide.md#state-choices). |
| Pay and retirement income | Enter wages before taxes and deductions. Set the number of earners for a Joint plan. Enter your own yearly Social Security, your claim age, a whole number from **62 to 70**, and [which age the amount is for](#which-age-the-amount-is-for). In a Joint plan enter the same three for the spouse. For a plan that starts in retirement, leave pay blank. Use one earner for a Single plan and enter spouse information for Joint. |
| Savings and contributions | Enter account balances at the start of the plan. Enter annual contributions and any employer match separately. Choose the health savings account (HSA) owner here. For each person who saves in a 401(k) and is 50 or over in the first plan year, enter their opening-year wages from that employer. Enter your HSA coverage: **1** for self-only or **2** for family. It sets the [yearly HSA limit](model-methods.md#yearly-hsa-limits). |
| Spending and healthcare | Include healthcare in working-year spending. Enter retirement living costs and retirement healthcare budgets separately. Use **0** for a period you model with no spending. Enter past-return information here when someone has Medicare in the first two plan years. Then enter the share of each healthcare budget your HSA can cover, before Medicare and at age 65 or older. At **0%** the HSA pays none of that budget. [How the HSA pays](model-methods.md#what-an-hsa-pays). |
| Review your plan | Resolve any input message, open **Summary** and choose **Calculate plan**. |
| Investment and cost assumptions | Choose the mix for working years and for retirement. [Funds and mixes](#funds-and-mixes). Review growth, inflation, the adviser or account fee and the withdrawal rate used for the spending benchmark. |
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

Any other entry stops the plan. **Calculate plan** gives no new result, and the message at the top of **Plan Inputs** names the row. The plan never picks an age for you. In a **Joint** plan the spouse's claim age has the same limits, and **0** in the spouse's benefit row means no benefit.

### Each person's benefit

Enter one yearly amount for each person, before tax and in opening-year prices, then say [which age it is for](#which-age-the-amount-is-for). Use the figure before the next January increase. If benefits have started, enter the amount before anything is withheld for wages. The plan subtracts for wages itself. Do not subtract first.

- **Joint:** enter the spouse's own benefit in **Spouse Social Security benefit in opening-year dollars**. If the spouse has none, enter **0** there and any age from 62 to 70. Both rows need a number.
- **Single:** the plan does not read the spouse rows.
- **From an earlier version:** earlier workbooks had one amount for the household. If yours held both people's benefits, split it: your part in your row and the spouse's part in the spouse's row. Until you do, the whole amount starts at your claim age. Enter **1** in the basis row of each part that is the amount at the claim age.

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

### Savings and yearly limits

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

### Spending, housing and other income

| Input | What to enter |
| --- | --- |
| **Current annual spending** | Working-year living costs, including healthcare. |
| **Retirement annual spending** | Living costs. Enter retirement healthcare separately. |
| **Fixed non-inflating spending (mortgage P&I)** | Mortgage principal and interest that is already in your spending. The payment stays fixed until it ends. Enter its last year and the months paid in that year in the next two rows. Keep property tax and insurance in ongoing spending. |
| **Safe withdrawal rate** | Used for the spending benchmark on **Planning Metrics**. It does not say whether each year's bills are paid. |
| **Annual wage growth** | The full yearly raise, including inflation: 5% takes $80,000 to $84,000 in the next year. |
| **Other taxable income** | Yearly taxable income apart from wages. The next rows set its cash share and its start and end age. For a one-time payment use the same start and end age. |
| **Tax-exempt (municipal) interest** | Interest from outside the accounts in this plan. Count it once. |

Leave pay and current spending blank if the plan starts in retirement. Leave retirement spending blank if the plan ends before retirement. Tests through age 100 or 105 still need retirement spending if they reach retirement.

### Account access, withdrawals and taxes

Choose the opening Roth account type and identify who owns the balances. Enter the first contribution tax year and any amounts already available for withdrawal. For a workplace plan, enter its confirmed withdrawal age. Use **126** for unconfirmed access. For `Single`, assign the traditional account and health savings account to yourself.

| Input | What to enter |
| --- | --- |
| **Opening Roth type: 1 = Roth IRA, 2 = workplace Roth** | One type for the whole opening balance. Use a separate estimate for a mix of both types or for inherited accounts. |
| **Primary first Roth IRA tax year** and the other first tax years | The first tax year of each owner's Roth account. Use **0** if unknown. |
| **Opening Roth IRA basis accessible today** | Roth IRA contributions and conversions you could withdraw now. |
| **Primary share of opening Roth** and **Primary share of Roth IRA savings** | Your part. The rest belongs to your spouse. |
| **Traditional account owner** | The owner of the combined pre-tax IRA and 401(k) balance. This person's age sets the withdrawal rules, required withdrawals and last conversion age. Conversions go to this person's Roth IRA. |
| **RMD start age** | Leave it blank for the age the law sets for the owner's birth year: 72 if born in 1950 or earlier, 73 if born from 1951 to 1959, and 75 if born in 1960 or later. The age for people born in 1959 is an estimate until the IRS rules are final. Enter a whole age from 72 to 120 only to test another start age. |
| **Use a 72(t)/SEPP election? 1 = yes, 0 = no** | **1** for fixed early withdrawals. Read the [withdrawal rules](model-methods.md#withdrawals-and-taxes) first. |
| **Effective tax rate on the traditional balance** | The rate used only to estimate after-tax net worth. |
| **Opening federal capital loss carryforward** and **Opening California capital loss carryforward** | Unused losses from prior returns, as positive amounts. Only a `CA` scenario uses the California loss. |

The model projects whole years and uses age **60** for the age-59½ rule. [Account-access rules and limits](model-methods.md#when-roth-savings-become-available)

### Detailed healthcare and Medicare returns

Use the annual retirement healthcare budgets for an estimate before and after Medicare. This mode also includes a Medicare income surcharge when applicable, by the same table as detailed healthcare. It counts everyone who is retired and 65 or over as having Medicare. For coverage and costs by person, use **Detailed healthcare** and resolve any missing coverage or return information.

The surcharge of a year follows the tax return of two years earlier. If someone has Medicare in the first or second plan year, enter the filing status, tax year and income of the past return that year uses, in either healthcare mode. The rows are at the end of **Spending and healthcare**. A plan that opens in 2026 needs the 2025 return for 2027 and the 2026 return for 2028. Use the status on each return. The household filing profile applies to the opening year of the plan. A plan with a past return missing has no result, and the message at the top of the sheet names the row to fill in. Enter **0** only if the income was 0. In the two income rows **-1** means not entered. Leave it when no return is needed.

### Detailed healthcare

Keep **Detailed healthcare model?** at **0** to use the two yearly budgets. Set it to **1** to enter costs for each person, at opening-year prices.

| Coverage code | Meaning |
| --- | --- |
| 0 | No coverage entered |
| 1 | Marketplace |
| 2 | Other coverage |
| 3 | COBRA |
| 4 | Marketplace with confirmed Medicare ineligibility after 65 |

| Inputs | What to enter for each person |
| --- | --- |
| Medicare start age | The confirmed age. Use **126** for someone who will not enroll in the model. |
| Premium before Medicare | The premium before credits, with each person's share of a joint policy. |
| Medicare premiums | Basic Medicare or Medicare Advantage premiums. Enter Medigap and other supplemental premiums in their own rows. Income surcharges are calculated separately. |
| Out-of-pocket costs | Costs after insurance, split into those an HSA can pay and the others. Do not repeat premiums here. |
| Marketplace credit | **1** after you confirm eligibility, **0** otherwise. Check employer and government coverage, including Medicaid and Medicare. |
| Marketplace benchmark | Yearly second-lowest-cost silver-plan quotes for both people, you only and your spouse only. |
| **Spouse Marketplace credit starts at age** | Your spouse's age in the first year of their credit, for example after employer coverage ends. Leave it blank or **0** to start at retirement. |

### Survivor and long-term care

- **After a first death.** In a `Joint` plan enter your age at the first death, or **999** to keep both people. The plan treats you as the survivor, from the next year. Set the survivor's shares of both Social Security benefits, spending and healthcare.
- **Long-term care.** Enter the start age, yearly cost and number of years. Use **999** as the start age to leave it out. The plan adds one period of care and adjusts its cost for inflation.
- **HSA-qualified share of long-term care** is the part of this care your HSA can pay. At **0%** it pays none.

### One-time expense example

| Expense | Year | Cost in opening-year dollars |
| --- | ---: | ---: |
| Roof replacement | 2032 | $12,000 |

Enter each expense once. The planner adds costs in the same year and adjusts them for inflation. Use the annual budget for ongoing home expenses.

## Funds and mixes

The plan invests in funds you choose. Work in this order:

1. On **Asset_Allocation**, choose the funds under **Funds in this plan**.
2. Enter your mixes below them, or plan to use a starter mix.
3. On **Plan Inputs**, choose **Investment mix during working years** and **Investment mix in retirement**.
4. On **Summary**, choose **Calculate plan**.

The funds are examples, not recommendations. [What each fund figure does](model-guide.md#fund_list) · [Where the figures come from](model-methods.md#where-the-fund-figures-come-from)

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
| **Your return before fees** | A yearly return before the fund's fee and before inflation. |
| **Your volatility** | How much yearly returns vary. |
| **Your ordinary income yield** | Interest and other income taxed at ordinary rates, as a share of the price. |
| **Your qualified dividend yield** | Dividends taxed at long-term rates. |
| **Your state-tax answer (Y or N)** | Column Q. **Y** only for a fund of US Treasuries. [Treasury interest and state tax](model-methods.md#treasury-interest-and-state-tax) |

The fund fee and the correlations of a listed fund are fixed. To use a higher fee, enter the listed return less the difference under **Your return before fees**. For a lower fee, add the difference. If you lower the return of `SGOV`, `VBIL` or `VGSH`, enter a yield that is lower by the same amount under **Your ordinary income yield**.

### Your own funds

Use rows 37 to 44 of **Fund_List** for a fund that is not in the list, such as a mutual fund. Then choose it on **Asset_Allocation**.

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

## Move a plan from an earlier version

There is no import. Open both workbooks and enter your plan again by hand in the new one. Then choose **Calculate plan**.

These entries are new or different since v1.7.0:

| Entry | What to do |
| --- | --- |
| Birth years | Enter the year each person was born. Earlier versions asked for the age at the start of the opening year. The plan now uses the age reached in that year, so it can be one year higher. |
| Birth month | Enter it only if the plan asks: a claim before 67 with wages in the year of 67. |
| One earner who is your spouse | Enter 2 earners and a primary share of 0%. |
| Social Security | Each person has a benefit, a claim age and a basis row. Split one household amount into two. Enter **1** as the basis for an amount at the claim age. |
| Claim age | Use a whole number from **62 to 70**. Any other age stops the plan. |
| **RMD start age** | Leave it blank. Do not copy the 75 of an earlier version. |
| Wages of the year before | From age 50, enter each person's wages of the opening year. A blank is estimated from this year's salary. |
| Shares the HSA can pay | Enter the three HSA-qualified shares. They start at **0%**, and then the HSA pays nothing toward these costs. |
| **Health plan coverage for HSA savings** | Enter **1** for self-only or **2** for family. |
| Past tax returns | Enter them if someone is retired and 65 or over in the first two plan years. |

These entries are new or different since v1.8.0:

| Entry | What to do |
| --- | --- |
| Funds | The five asset classes are gone. Choose funds that match what you hold. To keep a class's return, volatility and yields, add it as one of **Your own funds** with a fund fee of 0%, and keep your old yearly fee under **Adviser or account fee (not fund fees)**. Its correlations will differ, so market results change. |
| Mixes | Enter your shares again in the three mixes. The mixes that earlier versions numbered 1 to 3 are now **My mix 1** to **My mix 3**. |
| **Adviser or account fee (not fund fees)** | Each listed fund's own fee now comes off its return. Enter only what you pay on top, or 0%. |
| Correlations | You can no longer enter them one by one. Use **Moves most like** and **How closely** for a fund of your own. |
| Treasury interest | Check the **Y** or **N** of each fund you hold in a taxable account. |

Copy the settings you changed on **Income_Targeting** and **Risk_Settings** too. Do not copy **Tax_Tables**, because the new workbook has its own figures. Then run market risk again if you use it.

The results can differ from the earlier ones, because the plan now applies more rules. Keep the old workbook and its report.

Guides for old workbooks stay with their release, for example [v1.3.0](https://github.com/Jon-275/portfolio-workbench/blob/v1.3.0/docs/input-reference.md) and [v1.7.0](https://github.com/Jon-275/portfolio-workbench/blob/v1.7.0/docs/input-reference.md).
