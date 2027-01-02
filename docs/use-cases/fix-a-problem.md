# Fix a problem

**Goal:** get from a message, a blank page or a button that does nothing to a current result.

## Before you start

Read the whole message before you close it. The workbook does not store it.

New to a term? See the [glossary](../glossary.md).

## Steps

1. Look at the line under the title of **Summary** and find what you see here.

   | What you see | What to do |
   | --- | --- |
   | The results are blank | An entry changed. Choose **Calculate plan**. |
   | **An entry needs attention. Choose Calculate plan to see which one.** | Choose the button. The message names the entry where it can. The top of **Plan Inputs** also says what most entries need. |
   | **Needs review from** and a year | [Read what a review means](#needs-review). Do not change entries to clear it. |
   | **Check tax inputs** | The message covers several entries. First check that row 78 is 0 when row 28 is 0. |
   | **Check cash and Roth inputs** | The message covers several entries. First check that row 77 is not more than row 30. |
   | The buttons do nothing | [Turn macros on](#macros-are-off). |
   | The page does not react to a change | Set Excel's calculation to **Automatic**. [Manual calculation](../macro-runner.md#manual-calculation) |
   | **Risk results are out of date. Run market risk to update them.** | Choose **Calculate plan**, then **Run market risk**. |
   | A run stopped with a message | [Find the message](../macro-runner.md#what-the-messages-mean). |
   | A message about a fund or a mix | [Find the message](../input-reference.md#if-a-fund-or-a-mix-cannot-be-used). |
   | A first shortfall | This is a result, not a fault. [Fix a shortfall](fix-a-shortfall.md) |

2. Correct the entry or setting, then choose **Calculate plan**.
3. Read the line under the title again.

## What you should see

**Up to date with the inputs.** The results are for the entries you see.

## If it differs

[Ask for help](https://github.com/Jon-275/portfolio-workbench/issues/new/choose). Give the workbook version or download date, your Excel and macOS versions, your steps and the exact message. Use fictional figures, and keep your personal workbook and report private.

## Next

[Try the example](../getting-started.md) in a fresh copy. If the example works, the cause is an entry in your own plan.

## Needs review

**Needs review** is not a shortfall, and it does not mean that your money runs out. The plan could not confirm the withdrawal of one year, so it stopped there.

- The year-by-year sheets keep the years before it. They do not show later years.
- The Roth conversion comparison and market risk do not run.
- **Funding_Detail** names the year and the check that failed.

Do not change your entries just to clear the message. You would get the result of a different plan. Report the year and the name of the check, without your own figures. [How a withdrawal is found](../model-methods.md#how-a-withdrawal-is-found)

## Macros are off

You can open every sheet and read the saved results. If you change an entry, the results on **Summary** go blank and stay blank, because the buttons do not run.

To calculate, close the workbook, open it again and choose **Enable Macros**. Do this only for a workbook you trust. If Excel does not ask, look at **Excel → Preferences → Security**. With **Disable all macros without notification** it never asks. Choose **Disable all macros with notification**, then open the workbook again.
