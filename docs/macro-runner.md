# The buttons on Summary

Four buttons on the right of **Summary** do the calculating. They need desktop Excel for Mac with macros on. Nothing is calculated until you choose one.

| Button | What it does | What it needs |
| --- | --- | --- |
| **Calculate plan** | Updates the plan and the Roth conversion comparison. | Entries the plan accepts. |
| **Run market risk** | Runs the market paths and stress tests. | A plan that is up to date. |
| **Cancel** | Asks a running calculation to stop. | A calculation that is running. |
| **View path** | Shows one market path year by year on **Path_Ledger**. | Market results that are up to date. |

Choose **Calculate plan** after any change to your entries. The market results are then out of date too, so choose **Run market risk** if you use them. [Market risk guide](risk-analysis.md)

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
| **Calculate the plan and market results before requesting a path.** | Choose **Run market risk**, then **View path**. |
| **The inputs changed during the run. Calculate again.** | Choose **Calculate plan** again and do not edit while it runs. |
| **The plan changed.** or **The market assumptions changed.** | An entry changed during a market run. Choose **Calculate plan**, then **Run market risk**. |
| **First review on path** or **Failed on** a path, with its number | The market run stopped at that path and kept the results you had. [Report it](https://github.com/Jon-275/portfolio-workbench/issues/new/choose) with the whole message. Leave your own figures out. |
| **The results could not be written** | Choose the button again. Do not use results that are marked as not current. |
| **A calculation is already running. Use Cancel to stop it.** | Wait, or choose **Cancel**. |
| **The plan needs review.** | [Read what a review means](model-guide.md#needs-review). |
| **This is a fault in the workbook, not in your entries.** | No results were changed. [Report it](https://github.com/Jon-275/portfolio-workbench/issues/new/choose) with the code in the message. Leave your own figures out. |

A run that stops before it writes changes no result.

## Macros off

With macros off you can read and print the saved results. If you change an entry, the results on **Summary** go blank and stay blank, because the buttons do not run. Put the old entry back, or open the workbook again and choose **Enable Macros**.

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

A trial that needs review stops the run before the report is updated. After the last trial, Excel calculates the three ranked funding paths again and compares each with its saved record. **View path** recalculates the selected path from the current inputs and shows it only when it matches the saved trial. [Workbook schedules](workbook-schedules.md)

Excel ranks the fixed random paths by ending portfolio in today's dollars. It breaks ties by first shortfall age, largest unpaid balance and trial number. It selects complete funding histories at the 10th, 50th and 90th percentiles. At one pair, all three examples use the same path.

The runner checks that the assumptions still match before it replaces the saved results. It keeps the earlier batch until the workbook accepts the complete new one. It restores sheet protection and Excel's calculation, event, display and cancellation settings when the run ends. [VBA source](../tools/vba/engine/EngineRunner.bas)

## Saved results and maintainer checks

The trial ranges below belong to **Risk_Trials**. The funding ranges point to **Funding_Path_Data**. Both sheets are hidden, and so is **Risk_Data**.

| Data | Saved values | Saved IDs |
| --- | --- | --- |
| Trial outcomes and annual balances | `RiskTrialResults` | `RiskTrialIDs` |
| Three ranked funding histories | `RiskPathResults` | `RiskPathTrials` |

On **Risk_Data**, Z1 gives the report status. Z6 through Z11 hold the run state, completion time, assumptions, message, pair count and seed. Each saved trial includes up to 126 annual balances in each dollar view. Each of the three funding examples stores 38 values per year, including the opening year.

The release workbook ships with empty market results. From the repository root, use these commands to run the market analysis on it with the independent runner, compare representative saved trials with the independent calculation and check how the report handles incomplete results. They require the project dependencies and LibreOffice. Desktop Excel checks cover the macro itself, including refresh, cancellation and recovery. [Test instructions](../tests/README.md)

```sh
run=$(mktemp -d)/release-run.xlsx
python3 tests/release_example_run.py workbook/portfolioworkbench-model.xlsm "$run"
python3 tests/native_capture_acceptance.py "$run" --codes pairs
python3 tests/native_integrity_acceptance.py
```
