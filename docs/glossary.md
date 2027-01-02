# Glossary

Terms used in the guides and the report. [Symbols of the equations](model-methods.md#symbols)

Jump to: [Accounts and withdrawals](#accounts-and-withdrawals) · [Taxes and healthcare](#taxes-and-healthcare) · [Investments and market risk](#investments-and-market-risk) · [Workbook terms](#workbook-terms)

## Accounts and withdrawals

| Term | Plain-language meaning |
| --- | --- |
| <a id="ira"></a>**IRA** | Individual Retirement Arrangement: a tax-advantaged retirement account, either traditional (pre-tax) or Roth. |
| <a id="roth"></a>**Roth** | A retirement account funded with after-tax dollars whose qualified withdrawals are tax-free. |
| <a id="rmd"></a>**RMD** | Required Minimum Distribution: the minimum yearly withdrawal the IRS requires from pre-tax accounts starting in your 70s. |
| <a id="sepp"></a>**SEPP** | Substantially Equal Periodic Payments: IRS rule 72(t) scheduled withdrawals from pre-tax accounts before age 59.5 without early-withdrawal penalty. |
| <a id="qcd"></a>**QCD** | Qualified Charitable Distribution: a direct transfer from an IRA to charity after age 70.5 that can count toward an RMD. The workbook does not model it. |
| <a id="cost-basis"></a>**Cost basis** | What you paid for an investment, plus income you were already taxed on. Only the value above it is a gain. |
| <a id="taxable-account"></a>**Taxable account** | An ordinary brokerage account. You pay tax each year on its interest and dividends, and on the gain when you sell. |
| <a id="workplace-roth"></a>**Workplace Roth** | A Roth account in an employer plan, such as a Roth 401(k). Its rules for withdrawals differ from those of a Roth IRA. |
| <a id="capital-loss-carryforward"></a>**Capital loss carryforward** | Losses on sales that were larger than you could use. They lower the tax on later gains. |
| <a id="traditional-savings"></a>**Traditional savings** | Pre-tax IRA and 401(k) savings. Withdrawals are taxed as income. |
| <a id="roth-conversion"></a>**Roth conversion** | A move of traditional savings to a Roth IRA. The amount is taxed as income in that year. |
| <a id="hsa"></a>**HSA** | Health Savings Account: a tax-advantaged account paired with an eligible high-deductible health plan for medical costs. |
| <a id="fra"></a>**FRA** | Full Retirement Age: the Social Security claiming age at which you receive 100% of your primary benefit. |

## Taxes and healthcare

| Term | Plain-language meaning |
| --- | --- |
| <a id="irs"></a>**IRS** | Internal Revenue Service: the US federal tax agency that publishes annual tax brackets, standard deductions and RMD tables. |
| <a id="us"></a>**US** | United States. Federal tax, Social Security and Medicare rules apply in every state the workbook covers. |
| <a id="ca"></a>**CA** | California, one of the six states the workbook covers. Each state has a two-letter code in row 9 of Plan Inputs. |
| <a id="agi"></a>**AGI** | Adjusted Gross Income: income after certain adjustments and before the standard deduction. |
| <a id="magi"></a>**MAGI** | Modified Adjusted Gross Income: AGI plus certain add-backs used in the tests for Roth saving, the Marketplace credit and the Medicare surcharge. |
| <a id="niit"></a>**NIIT** | Net Investment Income Tax: the 3.8% federal surtax on investment income above statutory MAGI thresholds. |
| <a id="sdi"></a>**SDI** | State Disability Insurance: California payroll tax withheld from covered wage income. |
| <a id="aca"></a>**ACA** | Affordable Care Act: federal health-insurance marketplace rules and income-based premium tax credits before Medicare eligibility at 65. |
| <a id="cobra"></a>**COBRA** | Federal continuation coverage allowing temporary retention of an employer health plan after leaving work. |
| <a id="irmaa"></a>**IRMAA** | Income-Related Monthly Adjustment Amount: the Medicare income surcharge on Part B and Part D premiums. It depends on the income of two years earlier. |
| <a id="benchmark-plan"></a>**Benchmark plan** | The second-lowest-cost silver Marketplace plan. Its price sets the size of the credit. |
| <a id="marketplace-credit"></a>**Marketplace credit** | A federal tax credit that lowers the price of health insurance bought on the Marketplace. It depends on income. |
| <a id="medigap"></a>**Medigap** | Insurance that pays costs that basic Medicare leaves to you. |

## Investments and market risk

| Term | Plain-language meaning |
| --- | --- |
| <a id="etf"></a>**ETF** | Exchange-Traded Fund: a fund whose shares trade on a stock exchange. Every listed fund on **Fund_List** is one. |
| <a id="reit"></a>**REIT** | Real Estate Investment Trust: a company that owns property and pays out most of its income. A property fund holds many of them. |
| <a id="expected-return"></a>**Expected return** | The growth a plan assumes for an investment each year, including inflation. It is an assumption, not a promise. |
| <a id="fund-fee"></a>**Fund fee** | The yearly cost a fund takes from its own assets, also called the expense ratio. |
| <a id="yield"></a>**Yield** | The income a fund pays in a year as a share of its price. It is part of the return. |
| <a id="volatility"></a>**Volatility** | How much yearly returns vary around their usual level. A higher figure means larger gains and losses. |
| <a id="correlation"></a>**Correlation** | How closely two investments move together. At 1 they move as one, and near 0 they move on their own. |
| <a id="cpi"></a>**CPI** | Consumer Price Index: a measure of inflation used to adjust spending, tax brackets and real-dollar views. |
| <a id="cola"></a>**COLA** | Cost-of-Living Adjustment: an annual inflation update applied to Social Security or pension benefits. |
| <a id="tips"></a>**TIPS** | Treasury Inflation-Protected Securities: US government bonds whose principal adjusts with inflation. |
| <a id="paired-paths"></a>**Paired paths** | Two runs of the plan under the same markets: one with fixed spending and one with the spending-cut rule. |
| <a id="sequence-of-returns"></a>**Sequence of returns** | The order of good and bad years. Losses early in retirement do more harm than the same losses later. |

## Workbook terms

| Term | Plain-language meaning |
| --- | --- |
| <a id="real-dollars"></a>**Today's dollars** | Amounts at opening-year prices, also called real dollars. |
| <a id="nominal-dollars"></a>**Future dollars** | Amounts at the prices of each year, also called nominal dollars. |
| <a id="plan"></a>**Plan** | The result for one set of entries. |
| <a id="scenario"></a>**Scenario** | One of the three columns of entries on Plan Inputs. |
| <a id="market-trial"></a>**Market trial** or **path** | One random sequence of yearly returns for the whole plan. |
| <a id="stress-test"></a>**Stress test** | A fixed case, such as high inflation, that is tested apart from the random paths. |
| <a id="percentile"></a>**Percentile** | A place in a sorted list. At the 10th percentile, about 10% of results are lower. |
| <a id="random-seed"></a>**Random seed** | A number that fixes the random draws. The same seed gives the same paths again. |
| <a id="primary"></a>**Primary** | The workbook's word for you, the first person of the plan. |
| <a id="first-shortfall"></a>**First shortfall** | The first year of a plan or market path in which any amount of spending or tax is unpaid when due. |
| <a id="needs-review"></a>**Needs review** | The plan could not confirm its own result for a year and stopped there. It is not a shortfall. |
| <a id="out-of-date"></a>**Out of date** | An entry changed after the last calculation. The old results are not shown on Summary. |
| <a id="not-calculated-yet"></a>**Not calculated yet** | The workbook holds no results for the plan. |
| <a id="vba"></a>**VBA** | Visual Basic for Applications: the built-in Excel macro language that runs the plan and the market-risk simulation on Mac. |
| <a id="pdf"></a>**PDF** | Portable Document Format: the fixed-layout six-page report exported from the Summary sheet. |
