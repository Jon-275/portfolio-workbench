# Try the example

Open the fictional Texas Single plan and see what changes when you retire five years later. The download has the base plan worked out. It has no market results, so Summary shows **Market risk has not been run**. Start with the base plan. Run market risk later if you want to test other markets.

[Download for Excel for Mac](https://github.com/Jon-275/portfolio-workbench/releases/latest/download/portfolioworkbench-model.xlsm) · [View the example report](https://github.com/Jon-275/portfolio-workbench/releases/latest/download/retirement-plan-example.pdf)

PortfolioWorkbench is an educational planning tool, not financial, tax, investment or legal advice. Results are estimates based on the figures you enter and do not predict or guarantee what will happen. Funds are listed as examples, not recommendations. Consider speaking with a qualified professional before making decisions.

## Start Here: save a copy

1. Open the workbook in desktop Excel for Mac. Windows is unverified.
2. If Excel asks about macros, choose **Enable Macros**. The buttons that calculate need them. [What works without macros](#macros-are-off)
3. Save a private copy. Keep the `.xlsm` format.

## Read the first result

1. On **Start Here**, choose **Open Plan Inputs**.
2. Confirm that **Scenario to view or edit (1–3)** shows **1** and **Example plan · `TX` · Single**.
3. Open **Summary**. The line under the title says **Up to date with the inputs.**
4. Write down whether the base plan covers spending and taxes through the end age, and the estimated portfolio.

## Change one entry and calculate

The workbook does not work out a new plan by itself. You change an entry, then choose **Calculate plan**.

1. On **Plan Inputs**, change **Retirement age** from **60** to **65** in the **Example plan** column. Change nothing else.
2. Go back to **Summary**. The line under the title now says **Out of date. Choose Calculate plan.** The results are blank, so you cannot mistake the old ones for new ones.
3. Choose **Calculate plan**. The buttons are on the right of the page.
4. Wait until the line says **Up to date with the inputs.** Then [compare the result](model-guide.md#compare-one-choice) with the one you wrote down.
5. To go back, enter **60** again and choose **Calculate plan**. Or close the practice copy without saving.

For a second practice, change one savings contribution. [Investing early lesson](investing-early.md)

To see how the investments matter, change **Investment mix in retirement** to **My mix 3**, which holds more in Treasury bills. [Funds and mixes](input-reference.md#funds-and-mixes)

Before you enter your own figures, check the [state and filing choices](model-guide.md#state-choices). You can use any of the three scenarios and rename it. If a plan has a shortfall, look for the first year with an unpaid cost. [Read the first shortfall](model-guide.md#first-shortfall)

## Optional market risk

1. On **Summary**, check that the plan is up to date.
2. On **Risk_Settings**, set **Paired market paths** to **100** for a practice run.
3. Close other workbooks. On **Summary**, choose **Run market risk**.
4. Wait for **Risk results are current.** [How to run and read it](risk-analysis.md#run-the-analysis)

## Save the report

On **Summary**, choose a **Dollar view**. Use **Today’s dollars** to compare with your current budget. Use **Future dollars** to see amounts at each year's projected prices.

Select only the **Summary** sheet. Choose **File → Print → Active Sheets** and check that the preview has six pages before you print or save a PDF.

Save a report before you change a plan. A new calculation replaces the old results. For your own plan, save another private copy and review every input. [Workbook guide](model-guide.md)

## If something does not work

### An entry needs attention

**Summary** says **An entry needs attention. Choose Calculate plan to see which one.** The message names the entry where it can. The top of **Plan Inputs** also says what most entries need. Correct the entry and choose **Calculate plan** again.

### Results are out of date

Choose **Calculate plan**. If the page does not react when you change an entry, Excel may be set to manual calculation. Set it to **Automatic**. [Manual calculation](macro-runner.md#manual-calculation)

### Macros are off

You can still open every sheet and read the saved results of the example. You can also type entries, and **Summary** then says that its results are out of date. The buttons do not run, so you get no new results.

To calculate, close the workbook, open it again and choose **Enable Macros**. Do this only for a workbook you trust. If Excel does not ask, look at **Excel → Preferences → Security**: with **Disable all macros without notification** it never asks. Choose **Disable all macros with notification**, then open the workbook again.

### A run stopped

Read the message before you close it. It says why the run stopped. [What the messages mean](macro-runner.md#what-the-messages-mean)

### Printing

The [print guide](model-guide.md#print-your-plan) explains the sheet selection and page preview.

[Ask for help](https://github.com/Jon-275/portfolio-workbench/issues/new/choose) with the planner version or download date, Excel and macOS versions, steps and exact message. Use fictional figures and keep your personal workbook and report private.
