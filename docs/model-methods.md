# How the model calculates the plan

[Workbook guide](model-guide.md) · [Input reference](input-reference.md) · [Calculation sheets](workbook-schedules.md)

Use this reference to understand a calculation. For steps to use the workbook, follow the workbook guide.

## Withdrawals and taxes

Cash pays taxes first, including prior years’ unpaid tax. It then pays overdue spending and current bills. Remaining cash can fund Roth IRA contributions. Unpaid taxes and bills carry forward and reduce what the household has left after tax. The model assumes zero financing interest on unpaid spending.

On **Cash_Flow**, columns AH–AM separate the opening unpaid bills, repayments, current payments and newly unpaid costs. **Cumulative newly unpaid spending** counts each new bill once. The funding result records the first shortfall even if later income repays it.

Eligible Roth funds can cover a cash need during working years. The model applies each owner's account-access rules and updates the remaining contribution and conversion basis. It tests withdrawals against the available balance and skips a planned conversion when eligible savings cannot cover its costs.

Under **Account access, withdrawals and taxes** on **Plan Inputs**, withdrawal order **1** uses taxable investments first. Order **2** uses traditional savings up to the **Ordinary taxable income ceiling**, then taxable investments. With order **2**, Roth conversions use any room left under that limit. Enter the limit after the standard deduction. The limit does not count the [deduction for people of 65 or over](#senior-deduction), so in 2027 and 2028 a withdrawal or conversion can stop short of it. It rises with inflation. The model counts 85% of Social Security for this withdrawal limit and calculates actual tax from the benefit tax formula.

In the same section, leave **RMD start age** blank to use the age the law sets for the account owner's birth year (72, 73 or 75), or enter an age to test another one. Each required withdrawal is the opening traditional balance divided by the figure for the owner's age in the IRS Uniform Lifetime Table. After the owner dies in a two-person plan, withdrawals continue on the owner's schedule. The workbook does not model the option to delay the first withdrawal to April 1 of the next year, the exception for people who are still working, or the separate table for a spouse more than 10 years younger. It assumes that withdrawals due by the opening year were taken. Amounts the plan does not spend go into the taxable account. To model fixed early withdrawals, use the **72(t)/SEPP election** and set **72(t) payment as % of traditional balance**. The payment stays fixed for at least five years or until age 60, whichever is later. The workbook uses whole ages for the age-59½ rule and pauses Roth conversions during that period.

### Traditional savings before age 60

The workbook uses whole ages. Ordinary withdrawals from traditional savings require the account owner to be at least 60, the plan to be in retirement and any fixed early-withdrawal period to have ended. The model uses its scheduled withdrawals before those conditions are met. Estimate other early distributions and their penalties separately.

A shortfall records spending or taxes the plan could not pay when due. A plan can show a shortfall while traditional savings are still unavailable. [Read the first-shortfall result](model-guide.md#first-shortfall)

## One year, step by step

This section works through one year of the example plan. You need a calculator and no tax knowledge. The household is fictional: one person in Texas who is 35 in 2026 and retires at 60. The year is **2051**, the first year of retirement. **Projection** shows the same figures in a new copy of the workbook.

All amounts are in dollars of 2051. Most are rounded to a cent here. The plan keeps more digits, so your own answer can differ by a cent.

No other money comes in during 2051. There are no wages, Social Security starts at 67, and interest and dividends stay in the account. Savings pay for everything, so three rules tie this year together:

- **Need** = spending + healthcare + tax.
- **Withdrawal** = the need, rounded up to a whole dollar that pays it.
- **Left over** = withdrawal − need. It is saved again.

Do not use these rules as they stand for a year with other income. Wages, benefits and other cash pay bills first, and the withdrawal covers only the rest.

### 1. Add up the bills

| Figure | 2051 | Where it comes from |
| --- | --- | --- |
| Price index | 1.8539440983 | Prices rise 2.5% a year. Start with 1 and multiply by 1.025, 25 times. |
| Spending | $77,865.65 | The retirement spending you enter, $42,000, × the price index |
| Healthcare | $22,247.33 | The yearly budget before Medicare, $12,000, × the price index |
| Need before tax | $100,112.9813 | Spending + healthcare, or $54,000 × the price index. Step 5 needs the four decimals. |

### 2. Choose the withdrawal

The example uses withdrawal order **1**, so the brokerage account pays first. It holds enough, and nothing comes from traditional or Roth savings.

| Figure | 2051 | Where it comes from |
| --- | --- | --- |
| Brokerage account at the start | $1,284,455.89 | The balance at the end of 2050 |
| Withdrawal | $100,113 | The need, rounded up to a whole dollar. Steps 3 to 5 check that it also covers the tax. |
| Stays invested | $1,184,342.89 | Balance at the start − withdrawal |

### 3. Work out the income

The withdrawal is a sale of investments. Part of each dollar sold is money you paid in or income you were already taxed on. This is the **cost basis**, and it is not income again. The rest is a gain.

| Figure | 2051 | Where it comes from |
| --- | --- | --- |
| Cost basis at the start | $857,624.25 | The cost basis at the end of 2050 |
| Cost basis in each dollar sold | 0.66769459 | Cost basis ÷ balance, both at the start |
| Gain on the sale | $33,268.09 | Withdrawal × (1 − cost basis in each dollar sold) |
| Interest | $23,686.86 | 2% of what stays invested |
| Qualified dividends | $9,800.44 | 0.8275% of what stays invested |
| Adjusted gross income | $66,755.39 | Gain + interest + qualified dividends |

The two rates are the yields of the five funds on **Fund_List**, each times the fund’s share of the retirement mix on **Asset_Allocation**. Interest and dividends count as income, but the model leaves them in the account. They do not pay the bills.

### 4. Work out the tax

For 2051, the federal amounts the law indexes rise with your inflation input. The workbook's latest published federal amounts are for 2027, so the indexed ones rise for the 24 years to 2051. Other amounts are fixed by law and stay the same.

| Figure | 2051 | Where it comes from |
| --- | --- | --- |
| Standard deduction | $30,024.85 | $16,600 for a single person in 2027, multiplied by 1.025, 24 times |
| Income after the deduction | $36,730.54 | Adjusted gross income − standard deduction |
| Top of the 0% band | $92,335.46 | $51,050 for a single person in 2027, multiplied by 1.025, 24 times |
| Federal and state tax | $0.00 | See below |

**Why the tax is zero.** The deduction comes off the interest first and covers all of it. What is left, $36,730.54, is gain and dividends. The plan taxes these at long-term rates, and that rate is 0% up to the top of the 0% band, $92,335.46. Texas has no income tax, and there are no wages for payroll tax.

Two more federal taxes do not apply either. The 3.8% net investment income tax starts above $200,000 of income, a fixed amount. The alternative minimum tax starts above an exemption of $168,211.51 in 2051. The income is below both. **Year_Policy** lists the tax amounts of each year.

### 5. Check that it pays

| Figure | 2051 | Where it comes from |
| --- | --- | --- |
| Need | $100,112.9813 | Need before tax + tax |
| Left over | $0.0187 | Withdrawal − need, saved again in the brokerage account |

One dollar less would not do: $100,112 leaves $0.98 of the bills unpaid. The plan asks for whole dollars and saves the change.

### 6. Close the year

The retirement mix returns 6.09783625% a year: the return of each of its five funds after the fund’s own fee, times the fund’s share. The example has no adviser fee, so each dollar grows to 1.0609783625 dollars. Interest and dividends are part of that return.

| Figure | 2051 | Where it comes from |
| --- | --- | --- |
| Brokerage account at the end | $1,256,562.20 | (Stays invested + left over) × 1.0609783625 |
| Traditional savings at the end | $655,646.48 | $617,964.05 at the start × 1.0609783625 |
| Roth savings at the end | $357,882.76 | $337,313.91 at the start × 1.0609783625 |

Other years add more lines, such as wages, benefits, required withdrawals and tax.

## How a withdrawal is found

A withdrawal can raise the tax, and a higher tax raises the need. The plan looks for the smallest withdrawal that pays every bill and tax of the year.

**What it can ask for.** Any withdrawal you are required to take comes first, at its exact amount. Above that the plan can ask for:

- a whole dollar, counting the required withdrawal;
- the exact amount that empties an account, or one of the parts Roth savings are paid out in;
- the cent just before or just after a point where tax or a credit jumps.

**How it searches.** Tax and credits change their rules at known points, such as the top of a tax band. Between two points, the money left after bills and tax follows a line, or a simple curve, that can be solved directly.

1. The plan first tests the year with only the required withdrawal, or none.
2. If that does not pay, it goes up from there, from one point to the next, and solves each stretch for the first amount that pays.
3. It then calculates the whole year for that amount, with every tax and credit the model includes. It does the same for the next smaller amount it can ask for.
4. It accepts the amount if it pays and the smaller one does not.

In 2051 no tax is due, so each dollar withdrawn pays one dollar of bills. The line reaches the need at $100,112.9813, and the next whole dollar is $100,113.

**If nothing pays.** If the year has a Roth conversion, the plan first tries again without it. If still nothing pays, the year has a shortfall, and the plan uses the amount that leaves the least unpaid. This can happen when only an amount between two whole dollars would pay. The shortfall can then be less than a dollar.

**How sure the answer is.** The search goes up in order and passes no point on its list, so the first amount that pays is the smallest it can ask for, as long as the list is complete. A rule missing from the list is noticed only where the plan calculates the whole year. If such a rule changed the result for just a few dollars below the answer, the plan would not see it and the withdrawal could be wrong. The project's tests compare the search with a second, slower one on a set of recorded plan years.

**What "Needs review" means.** The full calculation did not match the line, or the search could not go on. The plan does not guess. It keeps the years before and shows no results from that year on. A message names the year and the check that failed, and **Funding_Detail** holds the details. If this happens in a market run, the run is not saved and the results you had stay in place.

It does not mean that your money runs out. Do not try other inputs just to make the message go away: the result would be for a different plan. [Report the problem](https://github.com/Jon-275/portfolio-workbench/issues/new/choose) with the year and the name of the check, and leave your own figures out. [How the search is built](decisions/engine-architecture.md#the-walk-as-built-p-5)

## When Roth savings become available

The workbook tracks regular Roth IRA contributions, conversion principal and earnings separately for each owner. Conversion principal generally becomes available in the model after five tax years or at age 60. Earnings require the five-year account period and age 60. The workbook uses age 60 for the age-59½ rule because it projects whole years.

Workplace Roth requires verified plan access and a qualified withdrawal. Use a separate estimate for rollovers, an age-55 separation exception or early nonqualified workplace Roth withdrawals. [IRS Roth account comparison](https://www.irs.gov/retirement-plans/ten-differences-between-a-roth-ira-and-a-designated-roth-account) · [IRS IRA distribution guidance](https://www.irs.gov/publications/p590b)

## How income affects Social Security taxes

The workbook uses other adjusted gross income, tax-exempt interest and half of Social Security benefits to estimate how much of the benefit is taxable. Up to 85% of the benefit can count as taxable income. Tax-exempt municipal interest also counts in the income tests for Marketplace credits and Medicare surcharges.

For plans that include a survivor, the workbook uses single-filer rules starting the year after the first death. Under **Survivor and long-term care**, enter the survivor’s shares of combined Social Security, spending and healthcare. A `Single` scenario starts with one person and uses that person’s amounts from the opening year. [State choices](model-guide.md#state-choices)

<a id="social-security-for-two-people"></a>

## Social Security for two people

Each person has their own benefit. It starts in the year that person reaches their own claim age, or in the first plan year if they are already past it. The model counts a full year of benefits in that year.

- **Yearly increases.** From the claim year the benefit follows prices and stays at its previous high if prices fall. Before the claim year the entered amount rises with prices.
- **An amount at full retirement age.** If you say that an amount is for full retirement age, the plan changes it once for the claim age. It falls by 5/9 of 1% for each of the first 36 months before full retirement age and by 5/12 of 1% for each month before those. It rises by 2/3 of 1% for each month after, up to age 70. For someone born in 1960 or later, $40,000 at 67 is $28,000 from 62 and $49,600 from 70. An amount at the claim age is used as entered. [Early and late retirement](https://www.ssa.gov/oact/quickcalc/early_late.html)
- **Full retirement age.** It is 66 and 6 months for births in 1957, 66 and 8 months in 1958, 66 and 10 months in 1959, and 67 from 1960. Someone born earlier is 70 or over in the first year of any plan, so they enter the amount at their claim age. The plan counts whole years from the birth year. It takes the claim to be in the month of the birthday. Two details of the law are left out: a person born on January 1 counts with the year before, and a person born on the first of a month reaches an age the month before.
- **After a first death.** From the next year the survivor has the entered share of both benefits together, from the year the primary reaches their claim age. The spouse's benefit ends, so no benefit is paid in the years between. The share also counts a spouse's benefit that they had not claimed yet. Each benefit counts with the change for its own claim age. With benefits of $30,000 and $10,000 and a share of 60%, the survivor has $24,000 a year in opening-year prices.
- **Wages before 67.** Wages can reduce a benefit that starts before 67. See [Wages before full retirement age](#wages-before-full-retirement-age).
- **What the plan leaves out.** It adds no spousal benefit to a low own benefit, and it does not apply Social Security's own rules and limits for a surviving spouse. If the person would receive a spousal benefit, enter the total they expect. [Benefits for a spouse](https://www.ssa.gov/oact/quickcalc/spouse.html)

A `Single` plan has one benefit and reads no spouse row.

<a id="wages-before-full-retirement-age"></a>

### Wages before full retirement age

If you work while you receive a benefit that you claimed before 67, Social Security withholds part of it. The plan tests each person's own wages against their own benefit. It uses the wages before 401(k) and HSA savings.

| Year | What is withheld |
| --- | --- |
| From the claim year to the year before 67 | $1 for each $2 of wages above **$25,560** in 2027 |
| The year of 67 | $1 for each $3 above **$67,920** in 2027. Only the months before the birthday month count, for the wages, the benefit and the limit on what is withheld. |
| After that, or with a claim at 67 or later | Nothing |

The plan rounds the amount down to a whole dollar and never withholds more than the benefit. For example, someone of 62 with a benefit of $40,000 and wages of $95,000 in 2027 has $34,720 withheld and receives $5,280.

- **What the plan uses.** Cash, taxes, Marketplace credits, the Medicare surcharge and the market tests all use the benefit received. **Projection** shows the benefit, the amount withheld and the amount received for each person.
- **Later years.** The two amounts follow the plan's own inflation from 2027, rounded to the nearest $10 a month, and never fall. The law follows national average wages, so later amounts are estimates.
- **After a first death.** The survivor's benefit is tested on all the wages of the household, as the wages are then the primary's.
- **In the year of 67.** The plan spreads the year's wages and benefit evenly over twelve months. A person born on the first of a month reaches an age the month before, which is left out here too.
- **What the plan leaves out.** Benefits withheld are not credited back at full retirement age in this model, so the later benefit is a low estimate. The rule for a first year of retirement, which looks at each month on its own, is also left out.

[How work affects your benefits](https://www.ssa.gov/pubs/EN-05-10069.pdf)

<a id="missouri-and-benefits"></a>

### Missouri and a couple's benefits

A joint Missouri return works out each spouse's tax on that person's own income. The plan splits the taxable part of your Social Security by what each of you receives that year, after any reduction for wages.

For example, you receive $5,000 and your spouse $15,000, and $11,100 of it is taxable. You have a quarter of it, $2,775, and your spouse has $8,325.

- **Age 62.** Missouri does not tax the benefits of a person of 62 or older. Each person's part follows that person's own age.
- **One benefit.** If only one of you receives a benefit, all of the taxable part is that person's.
- **After a first death.** The survivor files alone and has all of it.

Your other shared income, such as interest and dividends, is still split in half. The other states tax a couple's income together, so nothing is split there. California, Kansas and Oregon leave out all taxable Social Security, and Florida and Texas have no income tax.

## Tax rates and healthcare credits

**Tax_Tables** lists published rates and the years they apply. The model estimates later amounts where applicable. The calculation includes federal income tax, payroll tax, the alternative minimum tax and the net investment income tax. The active state selection determines the state tax estimate. The federal estimate includes the additional standard deduction at age 65 and the [temporary deduction for people of 65 or over](#senior-deduction). See the [annual tax review](annual-tax-review.md) for sources and updates. For higher-income Medicare enrollees, the workbook calculates the income surcharge using income from two years earlier. A Roth conversion can raise future Medicare costs.

The household filing profile sets the opening federal filing logic. `Joint` starts with Married Filing Jointly. `Single` starts with one person’s tax, income and account rules. If someone has Medicare in the first two plan years, enter the applicable past return income, tax year and filed status. The opening profile and those past returns are stored separately. [Medicare return inputs](input-reference.md#detailed-healthcare-and-medicare-returns)

The Marketplace estimate uses published 2026 and 2027 contribution percentages and keeps the 2027 percentages for later years. Income for the credit includes items such as traditional withdrawals, Roth conversions, investment gains and tax-exempt interest. A gain can raise that income even when its federal tax rate is zero.

For each coverage year, the Marketplace uses the poverty guideline available when enrollment opens. The workbook uses the published guidelines for 2026 and 2027 coverage. It estimates later guidelines using inflation through the previous year. A price increase during the coverage year first affects the following year’s estimate. [IRS eligibility rules](https://www.irs.gov/affordable-care-act/individuals-and-families/eligibility-for-the-premium-tax-credit)

The direct Roth IRA calculation uses published 2026 and 2027 amounts and estimates later amounts with inflation. [IRS 2026 retirement limits](https://www.irs.gov/pub/irs-drop/n-25-67.pdf) · [IRS 2027 retirement limits](https://www.irs.gov/pub/irs-drop/n-26-66.pdf)

The model treats qualified dividends and capital gains as ordinary income for California tax. It excludes Social Security from California taxable income, adds back HSA contributions, and applies the California exemption credit to tax. It includes the additional state tax on taxable income over $1 million and lists published disability insurance rates on **Tax_Tables**.

For full-year Florida and Texas residents, the model sets state individual income tax and employee state payroll tax to zero. Federal taxes and the federal capital loss carryforward still apply. The California carryforward applies only to California scenarios. Each state has its own policy identifier in the saved results.

Kansas uses its 2026 amounts and rates, which are unchanged for 2027, and does not index them in later years. Oregon indexes its 2026 brackets, standard deduction and exemption credit, and the caps on its subtraction for federal income tax, in later years. Missouri uses its 2027 chart forecast, indexed in later years. Each state's rates and thresholds are in one table on **Tax_Tables**, and every state uses the same inputs. [State choices](model-guide.md#state-choices)

Payroll taxes use wages by earner. Confirm **Primary share of combined wages** under **Other income and housing details**. Under **Account access, withdrawals and taxes**, enter unused federal and California capital losses separately as positive amounts.

### Treasury interest and state tax

States may not tax the interest on US Treasury bills, notes and bonds. **Fund_List** marks each fund **Y** or **N** in **Treasury interest, exempt from state tax?** The two T-bill funds and the short-term Treasury fund are marked Y, because each follows an index of Treasury securities. To change a listed fund's answer, use **Your state-tax answer**. A fund of your own starts at N.

For the funds marked Y in the taxable account, the model leaves their interest out of state income. Selling part of the account lowers that interest in the same proportion as all other interest. Federal tax, the taxation of Social Security, Medicare surcharges and Marketplace credits still count it.

| State | Where the interest is left out | What still uses federal income |
|---|---|---|
| California | California income | Phase-out of the exemption credit |
| Kansas | Kansas income | Nothing |
| Oregon | Oregon income | Limit on the federal tax subtraction, and the exemption credit limit |
| Missouri | Each person's Missouri income, half each for a couple | Each person's lowest and highest share of federal income |
| Florida, Texas | No income tax | Not applicable |

Missouri's federal tax deduction and pension limits then read the lower Missouri income. Missouri splits a couple's tax by whole percents of their income. The exempt interest can move that split and then raise the tax a little. In 3,000 fictional years this happened four times, by $29 at most.

The mark is all or nothing. Y leaves out all of a fund's interest, but the iShares T-bill fund reported 95.14% for 2025. N leaves out none, so state tax is too high for a bond fund that holds some Treasuries, such as a total bond market fund in Kansas, Oregon or Missouri. California allows the exemption only if at least half of a fund's assets qualify at the end of every quarter. In Missouri, expenses of $500 or more that the federal return deducts against the interest reduce the exempt amount. The model leaves that out. Check the fund's yearly tax report.

Sources: [iShares 2025 U.S. government source income](https://www.ishares.com/us/literature/tax-information/2025-ishares-us-government-source-income-information-stamped.pdf), [Kansas 2025 income tax booklet](https://www.ksrevenue.gov/pdf/ip25.pdf), [Oregon Publication 17](https://www.oregon.gov/dor/forms/FormsPubs/publication-or-17_101-431_2025.pdf), [Missouri rule 10-2.155](https://www.law.cornell.edu/regulations/missouri/12-CSR-10-2-155) and [California Revenue and Taxation Code section 17145](https://codes.findlaw.com/ca/revenue-and-taxation-code/rtc-sect-17145/), with [California decision 96-006](https://ota.ca.gov/wp-content/uploads/sites/54/2022/03/96sbe006.pdf).

<a id="senior-deduction"></a>

### Deduction for people of 65 or over, 2025 to 2028

For the tax years 2025 to 2028 each person who is 65 or over by the end of the year can deduct up to **$6,000** more on the federal return. This is on top of the additional standard deduction. The plan starts in 2027, so it uses the deduction in 2027 and 2028 and never after.

| Return | Deduction falls when income is above | Nothing is left at |
| --- | --- | --- |
| Single | **$75,000** | $175,000 |
| Joint | **$150,000** | $250,000 |

Above that income each person's deduction falls by 6% of the difference. These amounts do not follow inflation. For example, a single person of 66 with $60,000 of income in 2027 deducts $6,000 more and pays $3,980 of federal income tax, not $4,700. From 2029 that person pays the higher tax again.

- **Couples.** Each spouse of 65 or over has a deduction of their own on a joint return. After a first death only the survivor counts, with the Single limit.
- **What it lowers.** Only the income that federal income tax is worked out on. Adjusted gross income, Marketplace credits, Medicare surcharges and the alternative minimum tax do not change. Oregon and Missouri let you deduct federal tax, so your tax there can rise a little.
- **What raises the cost of income.** A withdrawal or a Roth conversion that takes your income above the limit also takes away part of the deduction. With withdrawal order **2**, a withdrawal or conversion that fills a tax bracket does not count this deduction, so it can stop up to that much short of the bracket's end.
- **Social Security number.** The law asks for a valid number for each person who has the deduction. The plan assumes one.
- **Losses carried forward.** The plan follows the statute, which lets the standard deduction alone keep more of a loss for later years. The draft 2026 Schedule D worksheet has no line for the new deduction. It would keep $5,000 of a loss in one case in which the plan keeps $3,700. Check this against the final worksheet.

[Section 151 of the tax code, with the deduction for seniors](https://www.law.cornell.edu/uscode/text/26/151)

### Yearly 401(k) limits

401(k) saving before tax stops at a yearly limit for each person. In 2027 it is:

| Age reached in the year | Limit |
| --- | --- |
| Under 50 | $25,500 |
| 50 to 59, and 64 or over | $34,000, with a catch-up of $8,500 |
| 60 to 63 | $37,250, with a catch-up of $11,750 |

If you ask to save $30,750, a person of 40 saves $25,500. The other $5,250 stays in pay and is taxed like the rest of it. It then pays that year's costs or is saved in the brokerage account.

With two wage earners each person has a limit of their own, by their own age. **Primary share of combined wages** splits the pay, the amount you ask to save and the employer match. With one wage earner, and for a survivor, all of it belongs to one person. With one wage earner the plan takes that person to be you. If only your spouse works, enter 2 earners and a primary share of 0%.

**A second limit covers your saving and the employer match together.** It is $75,000 for each person in 2027, or the person's pay if that is less. A catch-up does not count toward it. If you save $25,500 and enter a match of $60,000, the employer adds $49,500. The other $10,500 is not made: it does not become pay or cash, and **Projection** shows it for each person.

**From 2028 the limits are an estimate.** The plan raises the 2027 limits and each catch-up by your inflation rate, or by the inflation of each market trial. It rounds each increase down to a multiple of $500, or $1,000 for the second limit and $5,000 for the wage threshold below, as the law does, and never lowers an amount. Actual limits are published each fall for the next year.

**Projection** shows what each person asked for above the limit and whether their saving is within it. A person who earns less than the amount asked for saves no more than their pay, and the difference does not count as above the limit.

Missouri taxes each spouse of a joint return on their own income. The plan starts from each person's own pay, less their own 401(k) saving. Health savings account contributions come off the pay of the account's owner. Taxable Social Security belongs to the person who receives it: see [Missouri and a couple's benefits](#missouri-and-benefits).

#### Catch-ups that must be Roth

From age 50 the law lets you save a catch-up before tax only if your wages from this employer were not above a threshold in the year before. Above it, the catch-up must be Roth. The threshold is $155,000 for 2027. Wages of exactly $155,000 are not above it. The plan has no Roth 401(k) saving, so such a catch-up is not made. The money stays in pay, is taxed once, and then pays that year's costs or is saved in the brokerage account.

A person of 55 with wages of $160,000 in 2026 who asks to save $40,000 in 2027 saves $25,500. The other $14,500 stays in pay. **Projection** shows **Catch-up must be Roth**. With wages of $150,000 in 2026 the same person saves $34,000.

Only a person's own wages count, not those of the household. For the first plan year you enter last year's wages. If you leave them blank, the plan uses that person's current salary. It then shows a notice, and the status ends in **(wages estimated)**. Enter 0 if there were no such wages. Every later year uses the plan's own wages of the year before.

### Yearly HSA limits

While you work, the plan saves what you ask for to the health savings account (HSA), up to a limit set by your health plan coverage and the age of the account's owner. The plan assumes you have an HSA-eligible health plan all year. These are the 2027 limits.

| Coverage | Under 55 | 55 or over |
| --- | --- | --- |
| Self-only | $4,500 | $5,500 |
| Family | $9,000 | $10,000 |

If you ask to save $6,000 with self-only coverage at age 40, the plan saves $4,500. The other $1,500 stays in pay and is taxed like the rest of it. It then pays that year's costs or is saved in the brokerage account. **Projection** shows the amount not saved and the reason.

**You enter the coverage once and it holds in every year.** If you leave it blank, the plan uses family coverage for `Joint` while both people are living, and self-only coverage for `Single` and for a survivor. That is an estimate. The plan shows a notice, and the status ends in **(coverage assumed)**. It never changes coverage you enter.

**Saving stops at Medicare age.** With detailed healthcare this is the owner's Medicare start age that you enter, and **126** means never. With yearly budgets it is 65. The plan saves nothing in the year the owner reaches that age, although the law allows a part of the limit for the months before Medicare starts.

**A survivor does not add to an account that came from the spouse.** If the spouse owned the HSA, saving ends with their death. If you own it, you can go on saving after your spouse's death.

**From 2028 the limits are an estimate.** The plan raises the self-only and family limits by your inflation rate, or by the inflation of each market trial, and never lowers them. It rounds each increase down to a multiple of $50. The law rounds to the nearest $50, so the plan's limit can be $50 below the official one. The extra $1,000 from age 55 does not rise with inflation.

### Medicare income surcharges

People with Medicare pay more when their income of two years earlier is high. The plan assumes each of them has both Part B and Part D. The plan uses the published 2027 table for 2027. A tier starts just above its income limit: at exactly $112,000 a single person pays no surcharge, and one cent more puts that person in tier 1. The last tier is the exception and starts at its limit, $500,000 for a single person.

**From 2028 the surcharges are an estimate.** The plan raises the 2027 income limits and amounts by your inflation rate. It rounds each limit to the nearest $1,000, keeps the first four at or above the minimum in the law and never lowers the last one. For a couple, the first four limits are twice the single limits and the last is 1.5 times. Actual figures are published each fall for the next year. Surcharge amounts usually grow faster than prices, so later surcharges may be too low.

Each year tests the income and filing status of the tax return two years earlier. For the first two plan years you enter those returns. From the third year on, the plan uses its own adjusted gross income plus tax-exempt interest. After a first death the survivor is therefore tested on the couple's limits for two more years. With yearly healthcare budgets, everyone who is retired and 65 or over counts as having Medicare.

A past return that is needed and missing is never estimated. The plan has no result until you enter it. **Projection** shows each person's tier, the income tested and where that income comes from.

### What an HSA pays

In a retired year the health savings account (HSA) pays only the care that you mark as eligible, up to its balance. The rest is paid from income and other withdrawals. In a working year your spending already includes healthcare, so the HSA pays nothing.

With yearly household budgets, the eligible amount has three parts:

- **The budget.** Each person's healthcare budget times the HSA-qualified share for that person's age, before 65 or from 65. `Joint` uses the average of both people, and a survivor's part uses the survivor share.
- **Long-term care.** The year's care cost times the HSA-qualified share of long-term care.
- **Medicare income surcharges**, in full, from the year the HSA owner turns 65.

**At 0% the HSA pays none of that cost.** The shares start at 0%, so enter them if you plan to use an HSA. A note beside the shares and on the reports tells you when your plan has HSA money and all three are 0%. Detailed healthcare uses the eligible costs you enter for each person instead of the two budget shares.

If the spouse who owns the HSA dies first, the account becomes the survivor's. From the next year the survivor's age decides whether it can pay Medicare costs. **Healthcare** then shows **HSA treated as the surviving spouse's** while the account holds money. The model assumes the spouse is the account's beneficiary. The extra medical reserve in the market tests is never eligible. [IRS Publication 969](https://www.irs.gov/publications/p969)

## Investment mix and account values

Each account uses the mix chosen for working years or retirement. A fund's return is the entered return less its fund fee. Your own fund takes its correlations from the listed fund it moves most like, multiplied by how closely it follows that fund. The portfolio return weights accounts by their opening balances. Taxable returns include interest and qualified dividends; their yields also determine taxable income. The market trials use the volatility and correlations shown on **Asset_Allocation**. [Review investment assumptions](model-guide.md#asset_allocation)

For taxable investments, enter the cost basis from your brokerage records. When the model sells part of the account, it assigns that same share of the opening basis to the sale. New deposits and reinvested income on the remaining investments add to the closing basis. If it sells the entire account and deposits new money that year, the new deposit starts with its own cost basis.

The workbook applies investment returns after deposits and withdrawals. It uses **Effective tax rate on the traditional balance** under **Account access, withdrawals and taxes** to estimate after-tax net worth.

### Where the fund figures come from

**Expected returns are assumptions.** They are set by type of fund, before the fund's fee, and no source stands behind them. They are not forecasts or measured averages. Replace them if you disagree.

| Type of fund | Starting return a year |
| --- | ---: |
| US, developed-market, emerging-market, international and global stocks | 7.5% |
| US property (real estate investment trusts) | 6.5% |
| US bonds and hedged global bonds | 4.75% |
| Treasury bills and short-term Treasuries | 3.5% |

The return the plan uses is `(1 + return) × (1 − fund fee) − 1`. The adviser or account fee then comes off once for each account.

**Most other figures are measured.** They come from each fund's filings with the US Securities and Exchange Commission. **Fund_List** gives the address of each fund's annual report and prospectus.

| Figure | How it is worked out |
| --- | --- |
| Fund fee | From the newest prospectus, up to November 2026 |
| Volatility and correlations | From monthly returns after fund fees, October 2019 to July 2026. Volatility is scaled to a year. |
| Yields | Income paid over the fund's last fiscal year, divided by the mean of its opening and closing price. Capital-gain distributions are left out. |
| Benchmark returns | From the annual report, for periods that end with the fund's fiscal year. For comparison only. |

Keep these limits in mind:

- **The period is short.** It holds no crisis as long as that of 2008. A worse market than any in these months is possible.
- **Some history is borrowed.** Newer funds use the months of a similar fund before their own start: `DFAC` from `AVUS`, `BKLC` from `IVV`, `BKAG` from `AGG` and `VBIL` from `SGOV`. The figures of `SGOV` start in June 2020, so they miss the fall of March 2020, and so do those of `VBIL`.
- **Similar funds add little diversification.** The correlation of two total-market funds is close to 1. Holding both does not spread the risk.
- **A short-term Treasury fund uses the return of Treasury bills.** This is probably low for `VGSH`.
- **The correlations of your own fund are estimates.** They come from the listed fund it moves most like.
- **Three yields are lowered.** `SGOV`, `VBIL` and `VGSH` paid more in their last year than the starting return after the fund fee. Their listed yield stops there, so the plan never taxes more interest than the fund earns. The **Yield note** on **Fund_List** gives what each paid.
- **Some dividends are taxed too high.** The reports of `SPTM`, `SPYM`, `SPDW`, `SPEM` and `SPGM` do not say how much of their dividends is qualified, so all of it counts as ordinary income. The qualified share of `AVUS` comes from the fund company's website.
- **Capital-gain distributions, the foreign tax credit and the deduction for property-fund dividends are left out.**

The S&P 500 returned 10.0% a year with dividends from 1928 to 2025, and 3-month Treasury bills returned 3.4%. The starting returns are not taken from these figures. Source: [Aswath Damodaran, New York University](https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datahistory.html).

## How the Monte Carlo simulation works

Monte Carlo means running the same plan through many different sequences of market returns. One **path** is a year-by-year market sequence for the whole plan. The workbook tests each random path twice: once with fixed spending and once with the spending-cut rule.

### From inputs to results

1. **Read the assumptions.** The workbook uses the selected scenario, each account's investment mix, asset returns, volatility and correlations. Risk_Settings sets the path count, seed, spending cuts and inflation options.
2. **Generate repeatable random draws.** The seed and trial number set the random-number sequence. The same version, inputs and settings reproduce the same sampled markets.
3. **Build annual asset returns.** The run turns the draws into yearly returns for each fund in the plan. The correlations link their movements. Asset growth uses a lognormal distribution. Each account uses its working-year or retirement mix and the plan's fee assumptions.
4. **Build the price path.** If variable inflation is on, a separate draw changes inflation around the entered rate, with persistence and bounds. Each path's prices feed spending, healthcare and indexed tax calculations. Inflation varies independently of the asset draws.
5. **Calculate the household's cash flow.** For each path the run calculates each year's income, account access, healthcare, withdrawals, taxes, bills and balances. It uses the base plan's annual rules. A trial can run short before its end age even if its ending portfolio is positive.
6. **Compare spending policies.** Fixed and flexible spending use the same markets and inflation. The flexible policy applies the spending-cut rule when its trigger is met. The workbook saves both outcomes; it can reuse a fixed result after proving that the flexible policy would change nothing.
7. **Check and summarize.** The runner checks the trial balances before saving a complete batch. **Risk_Data** calculates the statistics shown on **Summary** and **Risk Results**. Failed or incomplete runs do not become current report results.

### How the success rate is calculated

```text
Fixed-spending success rate = successful random fixed-spending paths / random path count
```

For example, 950 successful paths out of 1,000 gives **95%**. This is an illustration, not the example plan's result. Success means every bill and tax was paid on time through the end age. Even one cent unpaid counts as a shortfall, including a bill repaid later. Flexible spending has its own success rate. The 33 stress outcomes are separate from these rates.

The balance chart calculates percentiles at each age. Its shaded band can use different paths at different ages. The low, median and high funding examples instead follow three complete fixed-spending paths, ranked by ending balance in today's dollars. [Result definitions](risk-analysis.md#read-the-summary)

### Trace one path in the workbook

Start with a completed run whose results are current. On **Path_Ledger**, enter path code **1** in **B3**, then choose **View path** on **Summary**. The sheet shows that path's balances, shortfalls and spending cuts year by year. Enter **1001** and choose **View path** again to compare its flexible-spending partner under the same markets. The base plan's own schedules are not changed by viewing a path. [Trial inspection details](macro-runner.md#inspect-a-trial)

The simulation uses fixed return, volatility and correlation assumptions rather than historical crisis replays. It does not estimate the chance that its assumptions are correct. More paths reduce sampling variation; they do not remove these limits.

<details>
<summary>Random-number and return formulas</summary>

The run uses the `xoshiro128**` generator, with each trial's starting state derived from the seed and trial number. Each projected year uses six independent normal draws, generated from uniform draws by the Box–Muller method. Five feed the funds in rows 6 to 10 of **Asset_Allocation**; the sixth feeds optional inflation variation. A plan with funds in rows 11 to 15 takes five more from a second stream.

The run applies a Cholesky factor of the correlation matrix to the draws of the funds. It then calculates each asset return as:

```text
return = (1 + entered return) × exp(log shift + log scale × correlated draw) − 1
```

The scale uses annual volatility and the market-variation multiplier. Under **compound growth**, the entered gross return anchors the median and the log shift is zero. Under **simple annual average**, the log shift is minus half the log variance so the entered gross return anchors the mean. Account returns apply the sampled change in the account's asset mix to its base gross return.

The source defines the exact scale calculations: [random draws](../tools/risk_engine/generator.py), [independent comparison](../tools/risk_engine/native_paths.py), [return parameters](../tools/risk_engine/paths.py) and the [workbook's VBA](../tools/vba/engine/EnginePaths.bas).

</details>

## Market returns and inflation

The base plan and market trials use each account’s investment mix, including the HSA, and the fee under **Investment and cost assumptions** on **Plan Inputs**. Enter expected returns before inflation. The change in buying power is `(1 + return after fees) / (1 + inflation) - 1`. Enter annual wage growth including inflation.

The **Investment return convention** on **Risk_Settings** selects compound growth or a simple annual average. The model lets returns on different assets move together. It uses a lognormal distribution and keeps expected returns, volatility and correlations fixed throughout the plan. Only the listed stress tests impose a particular sequence of losses. The model does not replay historical crises.

Choose **Vary annual inflation?** to let inflation change around your expected rate. You can set how much it varies, how long a change tends to last and its upper and lower limits. The model varies inflation independently of investment returns. A market loss does not automatically trigger higher inflation.

Each path updates living costs, medical prices, indexed tax parameters, Social Security and purchasing-power measures from its own price sequence. Fixed-dollar costs and tax thresholds that do not rise with inflation stay fixed. After Social Security starts, the model uses annual price changes and keeps benefits at their previous high if prices fall. Actual benefit adjustments use quarterly CPI-W figures.

In the future-dollar view, the balance band uses separately calculated nominal percentiles. A representative path’s amounts use that path’s prices at the relevant age. The base plan continues to use its expected inflation rate.


## Longer-retirement comparisons

The tests through age 100 and 105 keep spending fixed, so the spending cut stays at zero in the extra years.
