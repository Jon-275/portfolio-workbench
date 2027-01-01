# Try the example

**Goal:** read a finished fictional plan, change one entry and see what it does.

## Before you start

You need desktop Excel for Mac. Windows is unverified. [Download the workbook](https://github.com/Jon-275/portfolio-workbench/releases/latest/download/portfolioworkbench-model.xlsm), or first [view the example report](https://github.com/Jon-275/portfolio-workbench/releases/latest/download/retirement-plan-example.pdf).

The example is one person in Texas who retires at 60. The download has the base plan worked out. It has no market results, so **Summary** shows **Market risk has not been run**.

PortfolioWorkbench is an educational planning tool, not financial, tax, investment or legal advice. Results are estimates based on the figures you enter and do not predict or guarantee what will happen. Funds are listed as examples, not recommendations. Consider speaking with a qualified professional before making decisions.

<a id="start-here-save-a-copy"></a>
<a id="read-the-first-result"></a>
<a id="change-one-entry-and-calculate"></a>

## Steps

1. Open the workbook. If Excel asks about macros, choose **Enable Macros**. The buttons that calculate need them. [What works without macros](use-cases/fix-a-problem.md#macros-are-off)
2. Save a private copy. Keep the `.xlsm` format.
3. On **Start Here**, choose **Open Plan Inputs**. Confirm that **Scenario to view or edit (1–3)** shows **1** and **Example plan · `TX` · Single**.
4. Open **Summary**. The line under the title says **Up to date with the inputs.** Write down whether the plan covers its costs, and the estimated portfolio.
5. On **Plan Inputs**, change **Retirement age** (row 16) from **60** to **65** in the **Example plan** column. Change nothing else.
6. Go back to **Summary**. The line now says **Out of date. Choose Calculate plan.** The results are blank, so you cannot mistake the old ones for new ones.
7. Choose **Calculate plan**. The buttons are on the right of the page.
8. Compare the new result with the one you wrote down.
9. To go back, enter **60** again and choose **Calculate plan**. Or close the practice copy without saving.

## What you should see

After step 7 the line says **Up to date with the inputs.** again. Five more working years give a larger estimated portfolio at the last age.

## If it differs

- The buttons do nothing: macros are off. [Turn them on](use-cases/fix-a-problem.md#macros-are-off)
- The page does not react to a change: [set calculation to automatic](macro-runner.md#manual-calculation).
- A message appears: [find what it means](use-cases/fix-a-problem.md).

## Next

- [See what investing early changes](investing-early.md), a second lesson with one savings entry.
- Change **Investment mix in retirement** (row 57) to **My mix 3**, which holds more in Treasury bills. [Choose funds and a mix](use-cases/choose-funds.md)
- [Check that the workbook fits your case](use-cases/check-fit.md), then [enter your own plan](use-cases/plan-for-one.md).

## Optional market risk

1. On **Summary**, check that the plan is up to date.
2. On **Risk_Settings**, set **Paired market paths** to **100** for a practice run.
3. Close other workbooks. On **Summary**, choose **Run market risk**.
4. Wait for **Risk results are current.** [How to read them](risk-analysis.md#what-you-should-see)
