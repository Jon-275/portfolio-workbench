# Test market risk

**Goal:** see how often your plan pays every bill when yearly returns change.

## Before you start

- Complete **Plan Inputs**, choose **Calculate plan** and read the base result first. Market risk works the same way for all [six states](model-guide.md#state-choices).
- The plan needs at least one year after the opening year.
- Use desktop Excel for Mac with macros on, and close other workbooks.
- Check the volatility and returns of your funds. The result depends on them. [Choose funds and a mix](use-cases/choose-funds.md)

<a id="run-the-analysis"></a>

New to a term? See the [glossary](glossary.md).

## Steps

1. On **Risk_Settings**, set **Paired market paths** (B29) to **100** for a first run. Use **1,000** for a final report.
2. Set the spending cut you could accept: the trigger in B6, the cut in B7 and the flexible share in B8. [All settings](#risk_settings)
3. On **Summary**, choose **Calculate plan**. Wait until the line under the title says **Up to date with the inputs.**
4. Choose **Run market risk** and watch the status bar. The page does not redraw until the run ends. [How long a run takes](#measured-runtime)
5. Wait for **Risk results are current.** before you read or print the results.

<a id="read-the-summary"></a>

## What you should see

Start with the base result on page 1. Then read the market results on pages 1, 3 and 4 together.

| Result | Meaning |
| --- | --- |
| Success rate | Read the count with the percentage. The example report shows 996 of 1,000 random fixed-spending paths paying every bill and tax on time through age 95 under the example assumptions. Any unpaid amount counts as a shortfall. Flexible spending and the separate stresses have their own results. |
| Middle 80% of balances | At each age, about 10% of balances fall below the chart band and 10% above it. Different paths can set its edges at different ages. The solid line is the simulated median. The dashed line is the base projection. Balances are before estimated tax on traditional savings. |
| Low, median and high paths | Three complete fixed-spending paths near the 10th, 50th and 90th percentiles of ending balances in today's dollars. Their identities stay the same in either dollar view. |
| First shortfall | The age and unpaid amount in the first year bills or taxes were not paid on time. A positive ending portfolio can still have an earlier shortfall. |
| Fixed and flexible spending | Results under the same markets, with and without the spending-cut rule. In the example report, 514 of 1,000 flexible paths needed cuts. Across all 1,000 paths, the median was one year with a cut. |

The example report's chart shows a simulated median of **$2,784,481** at age 95. The representative middle path on page 3 ends at **$2,786,906**. The chart takes the median across paths at a given age. Page 3 follows one complete path selected by its ending balance.

The success rate is a share of random paths, not the chance that your plan works. With $`n`$ paths, of which $`m`$ pay every bill, the rate is

$`\hat p = \dfrac{m}{n}`$

The number of paths limits how exact it is. A rough measure of that random error is $`\sqrt{\hat p\,(1-\hat p)/n}`$. For 950 of 1,000 paths it is about 0.7 percentage points. The workbook does not show this figure. More paths reduce this error only. They do not test whether the returns, volatility and other assumptions are right.

## If it differs

- **Market risk has not been run** stays on the page: the run has not finished, or it stopped. [Find the message](macro-runner.md#what-the-messages-mean)
- **Risk results are out of date. Run market risk to update them.** You changed the plan or a risk setting after the run. Calculate the plan first if it is out of date too.
- A run that you cancel, or that stops before it writes, keeps the market results you had.
- A risk setting that is not accepted is named under **Last run status** on **Risk_Settings**.
- The run asks for a birth month, though the plan does not: a test to age 100 or 105 reaches the year a person with wages turns 67. [Birth month](input-reference.md#birth-month)
- The result changed after you changed the order of the funds: the order decides which random numbers each fund gets.

## Next

[Compare, print and save](use-cases/compare-and-save.md) the report. If many paths fall short, [test a change](use-cases/fix-a-shortfall.md). [How the market trials work](model-methods.md#how-the-monte-carlo-simulation-works)

<a id="returns-and-annual-prices"></a>

## Risk_Settings

| Setting | What it does |
| --- | --- |
| **Early retirement stress years**, B5 | For how many years from retirement each early-loss return applies. |
| **Balance that triggers cuts**, B6 | A cut applies in a retirement year when the opening portfolio is below this share of the base plan's opening balance for that year. |
| **Cut to the flexible budget**, B7, and **Flexible share of living costs**, B8 | How much of the living costs without the mortgage can be cut. B10 shows the combined effect. |
| **Investment return convention**, B9 | **1** reads each return as compound growth, **2** as a simple yearly average. [What changes](model-methods.md#market-returns-and-inflation) |
| **Early-loss tests**, B14 to B26 | Thirteen yearly returns to test, from lowest to highest. |
| **Paired market paths**, B29 | 1 to 1,000. Each pair uses the same markets for fixed and flexible spending. |
| **Random seed**, B30 | Keep it unchanged when you compare plans. Keep B9, B29 and B32 to B36 the same too. |
| **Market variation multiplier**, B31 | Scales every fund's volatility. **1** uses it as entered. **0** repeats the expected returns in every path. |
| **Vary annual inflation?**, B32, and B33 to B36 | Lets inflation change from year to year, within limits. [How it works](model-methods.md#market-returns-and-inflation) |

Each run also includes 33 stress outcomes: 100 pairs give 233 outcomes, and 1,000 give 2,033.

### Spending flexibility

A 15% cut to a 30% flexible share reduces eligible living costs by **4.5%** when the rule applies. Mortgage payments, healthcare and one-time bills remain due. The rule is checked in each retirement year, so cuts can recur. It compares the path's balance with the base plan's for the same year, with all four kinds of account included. [How the balances compare](model-methods.md#market-returns-and-inflation)

Use a cut you could sustain. Read the number of paths and years that need cuts together with the success rate. The median number of years includes paths with no cuts.

## Measured runtime

The time a run takes depends on your Mac, your plan and the number of pairs. Try **100** pairs first.

The table shows how long a run of 1,000 pairs and the 33 stresses took for twelve test plans: one single person and one couple in each state. The Mac has an Apple M5 Pro and 24 GB of memory, and ran Excel for Mac 16.118.1 with little other work. Your Mac may differ. It takes longer when it is busy.

The table is from version 1.8.0, with five investments. With ten funds, later runs on the same Mac took about 29 seconds for a Texas single person and at most about 113 seconds for a Missouri couple.

| State | Single | Joint |
| --- | ---: | ---: |
| Texas | 26 seconds | 27 seconds |
| Florida | 27 seconds | 27 seconds |
| Kansas | 32 seconds | 34 seconds |
| Oregon | 41 seconds | 42 seconds |
| California | 40 seconds | 41 seconds |
| Missouri | 46 seconds | 105 seconds |

## Inflation, longevity and medical tests

Page 4 shows separate tests, each starting from the base plan:

| Test | Change |
| --- | --- |
| Inflation at 4% or 5% | Use that annual inflation rate and the model's linked price adjustments. |
| Plan through age 100 or 105 | Extend the selected end age to at least that age. These tests keep spending fixed. |
| Higher inflation and weaker returns | Use 5% inflation, returns two percentage points lower and an end age of at least 105. |
| Medical budget of $18,000 or $25,000 | Add a reserve when the household's annual retirement medical costs fall below that amount at opening-year prices. |

The two percentage points come off each fund's return after its fee.

**Medical tests** use the entered survivor share, and the amount grows with healthcare inflation. Medicare surcharges count toward the minimum and long-term care does not. The extra reserve cannot be paid from the HSA in the model.

**Early-loss tests** replace the return of stock and property funds, and of your own funds marked **Y**, for the chosen number of years from retirement. The listed return stands in place of the return after the fund fee, and the adviser fee still applies. Other funds and later years keep the plan's assumptions. If no account holds such a fund in retirement, the results say that the tests change nothing. That is not a pass.

These tests do not give the chance of high inflation, medical costs or a long life.

<a id="repeat-and-inspect-a-run"></a>
<a id="funding_paths"></a>
<a id="follow-one-path"></a>

## Risk Results

This tab stands after **Annual Detail**. It has the funding outcomes, early-loss tests and balances by age, in the **Dollar view** of **Summary**. For the values behind the chart, find **Fixed-spending balances by age**.

To see one path year by year, take its code from the row **Path code** and enter it in **B3** on **Path_Ledger**. Then choose **View path** on **Summary**. The codes show only while the market results are up to date. [Codes of other paths](macro-runner.md#inspect-a-trial)
