# Market risk

Use market risk to test whether the plan pays its bills when returns change. Market risk works the same way for all [six states](model-guide.md#state-choices). Complete **Plan Inputs** for the active scenario, choose **Calculate plan** and read the base result on **Summary**.

[Workbook guide](model-guide.md) · [How the Monte Carlo simulation works](model-methods.md#how-the-monte-carlo-simulation-works) · [Return assumptions](model-methods.md#market-returns-and-inflation)

<a id="returns-and-annual-prices"></a>

## Risk_Settings

Review the funds and mixes on **Asset_Allocation**, then set the following on **Risk_Settings**:

| Setting | What it does |
| --- | --- |
| **Balance that triggers cuts**, B6 | Compares the year's opening portfolio with the base plan's opening balance for that year. |
| **Cut to the flexible budget**, B7, and **Flexible share of living costs**, B8 | Set how much of non-mortgage living costs can be cut. B10 shows the combined effect. |
| **Paired market paths**, B29 | Use **100** for comparisons or **1,000** for a final report. Each pair uses the same markets for fixed and flexible spending. |
| **Random seed**, B30 | Keep it unchanged when comparing plans under the same sampled markets. Keep the pair count, return convention and inflation settings consistent too. |
| **Investment return convention**, B9, and the inflation settings, B32 to B36 | Review the return convention and whether inflation varies by year. [How these assumptions work](model-methods.md#market-returns-and-inflation) |

You can choose 1–1,000 pairs. Each run also includes 33 stress outcomes: 100 pairs give 233 outcomes; 1,000 give 2,033.

### Spending flexibility

A 15% cut to a 30% flexible share reduces eligible living costs by **4.5%** when the rule applies. Mortgage payments, healthcare and one-time bills remain due. The rule is checked each year, so cuts can recur.

Use a cut you could sustain. Read the number of paths and years needing cuts alongside the success rate. The median number of years includes paths with no cuts.

## Run the analysis

The download has no market results. Summary and Risk Results show **Market risk has not been run** until you run it.

1. Use desktop Excel for Mac with macros on. Close other workbooks.
2. On **Summary**, choose **Calculate plan**. Wait until the line under the title says **Up to date with the inputs.** The plan needs at least one year after the opening year.
3. Choose **Run market risk** and watch the status bar. The page does not redraw until the run ends.
4. Wait for **Risk results are current.** before reading or printing the results.

If a run stops, a message says why. Read it before you close it, because the workbook does not store it. A run that you cancel, or that stops before it writes, keeps the market results you had. A risk setting that is not accepted is also named under **Last run status** on **Risk_Settings**. [What the messages mean](macro-runner.md#what-the-messages-mean)

**Risk results are out of date. Run market risk to update them.** means that you changed the plan or the risk settings after the run. **Last run status** on **Risk_Settings** then says **Out of date. Choose Run market risk.** Calculate the plan first if it is out of date too. Changing the dollar view does not require a new run.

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

## Read the Summary

Start with the base result on page 1. When the saved run is current, read market results on pages 1, 3 and 4 together.

| Result | Meaning |
| --- | --- |
| Success rate | Read the count with the percentage. The example report shows 996 of 1,000 random fixed-spending paths paying every bill and tax on time through age 95 under the example assumptions. Any unpaid amount counts as a shortfall. Flexible spending and the separate stresses have their own results. |
| Middle 80% of balances | At each age, about 10% of balances fall below the chart band and 10% above it. Different paths can set its edges at different ages. The solid line is the simulated median. The dashed line is the base projection. Balances are before estimated tax on traditional savings. |
| Low, median and high paths | Three complete fixed-spending paths near the 10th, 50th and 90th percentiles of ending balances in today's dollars. Their identities stay the same in either dollar view. |
| First shortfall | The age and unpaid amount in the first year bills or taxes were not paid on time. A positive ending portfolio can still have an earlier shortfall. |
| Fixed and flexible spending | Results under the same markets, with and without the spending-cut rule. In the example report, 514 of 1,000 flexible paths needed cuts. Across all 1,000 paths, the median was one year with a cut. |

The example report's chart shows a simulated median of **$2,784,481** at age 95. The representative middle path on page 3 ends at **$2,786,906**. The chart takes the median across paths at a given age. Page 3 follows one complete path selected by its ending balance. For chart values by age in your workbook, open **Risk Results** and find **Fixed-spending balances by age**.

More paths reduce sampling variation. The results still depend on the plan's assumptions. To repeat a run, keep the workbook version, inputs, settings, path count and seed the same.

## Inflation, longevity and medical tests

Page 4 shows separate tests, each starting from the base plan:

| Test | Change |
| --- | --- |
| Inflation at 4% or 5% | Use that annual inflation rate and the model's linked price adjustments. |
| Plan through age 100 or 105 | Extend the selected end age to at least that age. These tests keep spending fixed. |
| Higher inflation and weaker returns | Use 5% inflation, returns two percentage points lower and an end age of at least 105. |
| Medical budget of $18,000 or $25,000 | Add a reserve when the household's annual retirement medical costs fall below that amount at opening-year prices. |

A test to a later age can reach the year someone with wages turns 67 when the plan itself does not. If they claim Social Security before 67, the market run stops until you enter their birth month, and the message names the row. The plan keeps its result. [Birth month](input-reference.md#birth-month)

Medical tests use the entered survivor share. Long-term care is outside the medical minimum. The extra reserve cannot be paid from the HSA in the model.

Early-loss tests apply each listed return to stock and property funds, and to your own funds marked **Y**, for the selected years from retirement. Other funds and later years keep the plan's assumptions. If no account holds such a fund in retirement, the results say that the tests change nothing. That is not a pass. These tests do not assign probabilities to inflation, medical costs or lifespan. The end age is a planning horizon.

## Risk Results

This tab stands after **Annual Detail**. Use it for funding outcomes, early-loss tests and balances by age. For a shortfall, check income, HSA payments, available withdrawals and unpaid tax and spending in that year.

<a id="repeat-and-inspect-a-run"></a>

<a id="funding_paths"></a>

## Follow one path

**Path code** on **Risk Results** gives the codes of the low, median and high paths. To see one of them year by year, enter its code on **Path_Ledger** in **B3**, then choose **View path** on **Summary**. The codes show only while the market results are up to date.

Summary's dollar view also applies to **Risk Results** and **Annual Detail**. Input decision records keep opening-year amounts. [Print the report](model-guide.md#print-your-plan)

To inspect an individual trial or check saved data, use the [calculation-sheet guide](workbook-schedules.md#path_ledger) and [runner reference](macro-runner.md#inspect-a-trial).
