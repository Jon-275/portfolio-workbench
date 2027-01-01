# Buttons and messages

Look up what a button on **Summary** does, or what a message means. To get from a problem to a result, start from [fix a problem](use-cases/fix-a-problem.md).

## The four buttons

Four buttons on the right of **Summary** do the calculating. They need desktop Excel for Mac with macros on. Nothing is calculated until you choose one.

| Button | What it does | What it needs |
| --- | --- | --- |
| **Calculate plan** | Updates the plan and the Roth conversion comparison. | Entries the plan accepts. |
| **Run market risk** | Runs the market paths and stress tests. | A plan that is up to date. |
| **Cancel** | Asks a running calculation to stop. | A calculation that is running. |
| **View path** | Shows one market path year by year on **Path_Ledger**. | Market results that are up to date. |

Choose **Calculate plan** after any change to your entries. The market results are then out of date too, so choose **Run market risk** if you use them. [Test market risk](risk-analysis.md)

A run shows its progress in the status bar at the bottom of the window. The page does not redraw until the run ends. After a run, Excel can show the word **Calculate** there: the results are already calculated, and nothing is left for you to do. If a plan run ends with nothing to report, no message appears and the line under the title of **Summary** says **Up to date with the inputs.**

## What Cancel keeps

Choose **Cancel** once and wait. The run stops at its next safe point. Once the plan calculation has started, it finishes, and Cancel stops the comparison that follows.

| You cancel | What you keep |
| --- | --- |
| The plan calculation, before it starts | The results you had. The message says **Calculation cancelled. The prior results are unchanged.** |
| The conversion comparison, which follows the plan | The new plan. Only the comparison is not updated. The message says **Comparison cancelled.** |
| Market risk | The market results you had. The message says **No cells changed. Any previous batch remains in place.** |

Results you keep can still be out of date. The line under the title of **Summary** says so.

## What the messages mean

A run that stops shows a message. Read it before you close it, because the workbook does not store it.

| The message says | What to do |
| --- | --- |
| **Calculation stopped.** and the name of an entry | Correct that entry and choose **Calculate plan** again. |
| **Calculate the plan before the market results.** | Choose **Calculate plan**, then **Run market risk**. |
| **Calculate the plan and market results before requesting a path.** | Choose **Calculate plan** if the plan is out of date. Then choose **Run market risk**, then **View path**. |
| **Choose a plan with at least one projected year through age 125.** | Set **Plan through age** to a later year than the opening year. |
| **The inputs changed during the run. Calculate again.** | Choose **Calculate plan** again and do not edit while it runs. |
| **The plan changed.** or **The market assumptions changed.** | An entry changed during a market run. Choose **Calculate plan**, then **Run market risk**. |
| **First review on path** or **Failed on** a path, with its number | The market run stopped and kept the results you had. [Report it](https://github.com/Jon-275/portfolio-workbench/issues/new/choose) with the whole message. Leave your own figures out. |
| **Comparison stopped.** and a reason | The new plan is kept. Only the Roth conversion comparison is not updated. Correct what the reason names and choose **Calculate plan** again. |
| **The results could not be written** | Choose the button again. Do not use results that are marked as not current. |
| **A calculation is already running. Use Cancel to stop it.** | Wait, or choose **Cancel**. |
| **The workbook cannot calculate this case.** | The market run met a path it has no rule for and kept the results you had. Report it as in the row above. |
| **The plan needs review.** | [Read what a review means](use-cases/fix-a-problem.md#needs-review). |
| **This is a fault in the workbook, not in your entries.** | No results were changed. [Report it](https://github.com/Jon-275/portfolio-workbench/issues/new/choose) with the code in the message. Leave your own figures out. |

A run that stops before it writes changes no result.

## Macros off

The buttons do not run. You can read and print saved results only. [Turn macros on](use-cases/fix-a-problem.md#macros-are-off)

## Manual calculation

Keep Excel's calculation set to **Automatic**. Excel can switch to manual when another open workbook uses it. The line under the title can then be late: it can say that the results are up to date after you changed an entry.

**Calculate plan** still works in manual mode. It reads your present entries and brings the line up to date. So after a change, always choose **Calculate plan** before you read a result. Then set the mode back to **Automatic**.

## Inspect a trial

On **Path_Ledger**, enter a path code in **B3**, then choose **View path** on **Summary**. The sheet shows that path year by year: age, year, opening and closing balances, any shortfall and any spending cut. Check **Displayed code** and **View status** before using the figures. The low, median and high paths have their codes on **Risk Results**, in the row **Path code**. Saved results for every trial start in row 8 of **Risk_Trials**, a [hidden sheet](workbook-schedules.md#hidden-sheets).

- For a random fixed-spending path, add **1,000** to select its flexible partner.
- For early-loss tests **2001–2013**, add **100** for the flexible partner.
- The seven inflation, longevity and medical tests, **2201–2207**, use fixed spending.

Both paired records are saved even when their outcomes match. On **Risk_Trials**, columns **I–J** show years with cuts and the total cut in today's dollars.

## How Excel verifies a run

Each random path has a fixed-spending result and a flexible-spending result. The two use the same returns and inflation. If the balance is never low enough to trigger a cut, Excel uses the fixed result for both. Otherwise it calculates the flexible result separately.

A trial that needs review stops the run before the report is updated. After the last trial, Excel calculates the three ranked funding paths again and compares each with its saved record. **View path** recalculates the selected path from the current inputs and shows it only when it matches the saved trial. [Yearly and detail sheets](workbook-schedules.md)

Excel ranks the fixed random paths by ending portfolio in today's dollars. It breaks ties by first shortfall age, largest unpaid balance and trial number. It selects complete funding histories at the 10th, 50th and 90th percentiles. At one pair, all three examples use the same path.

The runner checks that the assumptions still match before it replaces the saved results. It keeps the earlier batch until the workbook accepts the complete new one. It restores sheet protection and Excel's calculation, event, display and cancellation settings when the run ends. [VBA source](../tools/vba/engine/EngineRunner.bas)
