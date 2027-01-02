# CP6 walkthrough in Excel for Mac

On 26 December, four scripted sessions used separate copies of the same fictional plan. All 40 commands finished and each session closed its copy. The scripts called the engine directly. On 27 December the buttons, the boxes and the links were clicked in a later build, which holds the corrections named below. A result that says typed or clicked belongs to that build, and every other one to the first. The owner tried the steps that need a hand on the workbook during a run and reported that they work correctly. The macro prompt and the workbook with macros off were seen last, on 27 December in a build of the release branch. That completes the record.

| Setting | Value |
| --- | --- |
| Dates | 26 and 27 December 2026 |
| First build, SHA-256 | `c33fdb54fd82e7ddbdf0ccbc133e78d3faf4d6e41303488a5d087ed448d10eb5` |
| Commit it was built from | `131ea733ef07a560e5600f2fbab78af6170e5448` |
| Clicked build, SHA-256 | `2da18b8d879369a1b8b40b157df71c32fb9703ba3025fc487fd4ff80376d9a95` |
| Commit it was built from | `5c7cd368` |
| Macro prompt build, SHA-256 | `6ebf2ff7d0969701b97bbd711536f7454dfe51f8de9bbc355efcb8d827492bd4` |
| Commit it was built from | `a45d8c21a655c0bf76f2a1ff08655e02985a05c5` |
| Excel and macOS | Excel 16.118.1 on macOS 27.3.1 |

## Steps

| Step | What to see | Result |
| --- | --- | --- |
| 1. Open the workbook. Read the macro prompt. Open it first with macros off, then with macros on. | With macros off every sheet can be read and no button runs. With macros on, **Start Here** leads to **Summary**. | With macros on, **Start Here** leads to **Summary** and the buttons run. With macros off, **Summary** shows the plan and its results, and **Calculate plan** runs nothing. The words are [below](#the-macro-prompt-and-macros-off). |
| 2. Choose **Calculate plan** on **Summary**. | The line under the title says "Up to date with the inputs." The base plan takes about a second. | The plan and conversion comparison completed together in 0.7, 0.6 and 0.6 seconds. The example covered spending and taxes through age 95. |
| 3. Raise the yearly spending, then calculate. Do the same with one law figure on **Tax_Tables**. | The line says "Out of date. Choose Calculate plan." and the old answer is hidden. Calculating clears it. | Raising spending by $100 hid the old answer. Recalculation updated it. Restoring spending recovered the original balance. Changing a law figure marked results out of date and restoring it cleared the warning. |
| 4. Type 13 as birth month. | "Check this input" refuses it and asks for a whole month from 1 to 12. | Typed in the cell, 13 was refused by a box titled "Check this input": "Enter a whole month from 1 to 12, or leave it blank unless you claim Social Security before 67 and have wages in the year you reach 67." After the box closed the cell was blank again. A script that wrote 13 into the cell was refused by the run, which named row 13. |
| 5. Leave needed entries blank or wrong, one at a time, and calculate. | The message names the entry and its row on **Plan Inputs**. No old figure shows as current. | Seven refusals hid the old answer. Three named the row directly. Four returned a general engine message with more detail on Plan Inputs. Clicked with row 25 blank, **Calculate plan** showed a box that fits the screen: "Calculation stopped. Enter 1 or 2 on Plan Inputs row 25, or leave it blank if there is no benefit." With 1 entered again, the results were current again. |
| 6. Look at **Plan Inputs**, **Tax_Tables** and the tab colors. | Notes and notices can be read in full, the index links land on their sections, and the colors match the [guide](../model-guide.md#sheets-and-tab-colors). | The notes fit in the captured views. At 100% zoom, use B5 to reach the index in J. The four long tax notes fit. Three index links were clicked: savings and account access land on their headings, and one-time expenses lands on the last row of its table, with the whole table in view. |
| 7. Run 100 pairs and 33 stresses, then view path 1. | The market results are current, and **Path_Ledger** shows code 1. | 233 outcomes in 4.7 seconds. Viewing path 1 took 0.4 seconds. Both statuses were current. |
| 8. Run 1,000 pairs and 33 stresses. | The run ends with current results. The [limits](../decisions/engine-architecture.md#market-run-times-in-excel-for-mac) are 30 seconds for Texas Single and 2 minutes for every other case. | 2,033 outcomes in 28.9 seconds for the Texas example. The plan covered costs on 996 of 1,000 fixed paths. Clicked in the later build, the run gave the same 996. |
| 9. Start the market run again and choose **Cancel**. | See the fourth case below. | The owner did this by hand, because the tool that clicked the other buttons could not click while Excel was calculating. The owner reported that it works correctly. The time it took to stop was not noted. |
| 10. Save, close and open again. | Plan, market results and the path shown are still current. | All five readings matched after reopening the 2.8 MB copy from the 100-pair run. |
| 11. Preview the printed **Summary**. | Six pages, with nothing cut off. | The six consecutive Summary pages fit without clipping. The extracted preview kept the workbook page numbers 38–43 of 3,896. Verify numbering separately in the release PDF. |

## Other observations

- In manual calculation, a changed value could leave the old status showing until Calculate plan ran. The run left Excel in manual mode.
- The spending and account decisions section fit on page six. Summary buttons, Risk Results links and the chart axis title were visible at the tested window size.
- Four faults of display were found and corrected. All four were seen right in the clicked build.
  - The status bar showed the word FALSE after a run. It now says Ready.
  - After a click on **Calculate plan**, Excel showed **Conversion Detail**, and after **Run market risk** it showed **Risk_Data**. It now stays on **Summary**. The scripts did not show this fault, because Excel moves only when a run is started from its button.
  - The saved assumption records in Risk_Trials and Funding_Path_Data wrapped into narrow rows. They now show one line.
  - One row of the table of balances on Risk_Data was 409 points high after a market run. It is now 16.
- After a run Excel can show the word Calculate beside Ready. Every cell of all sheets but Risk_Trials and Funding_Path_Data was read before and after one more recalculation, and none changed. Those two sheets were not compared.

## Four cases, followed with the guides alone

A reader who has only the guides and the workbook should be able to say why each result is what it is.

### A withdrawal of $732, not $731

A couple in Oregon, both 66 in 2027, has $199,250 of other income, spends $161,383 a year and holds $760 of traditional savings. The withdrawal itself can cost the plan a tax credit.

**Funding_Detail** shows for 2027 a request of $732, a next lower request of $731 and the status Funded. The [guide](../model-methods.md#how-a-withdrawal-is-found) says what that means: the plan accepts an amount when it pays every bill and tax of the year and the next smaller one does not. In 2028 the status is Unfunded and the kind of request is exhaustion: the plan drew the last $29.79 and it was not enough.

**Funding_Detail** does not show by how much $731 falls short. The project's tests hold that figure: 53 cents.

An earlier form of this case compared savings of $750 and $760 with spending of $160,063. Since the deduction for people aged 65 or over was added, neither plan needs a withdrawal in 2027, so it no longer shows the difference.

Observed in Excel — Excel showed Funded for 2027 with $732 requested and $731 as the next lower amount. In 2028 it showed Unfunded with $29.79 available. Clearing the prior return status stopped the calculation and identified row 47. Restoring it made the results current.

### A claim age of 45

The entry is refused. The text asks for a whole Social Security claim age from 62 to 70. It says what to enter if you have claimed already, if you are over 70 and have not claimed, and if you have no benefit. No result is calculated from the refused entry.

Observed in Excel — The engine refused 45 and named row 22 with the 62–70 range. The prior answer disappeared.

### Savings above the legal limit

The example's person is 36 in 2027 and asks to save $60,000 a year, which is $61,500 in 2027 dollars. **Projection** shows that $25,500 is saved and $36,000 is above the limit. The [guide](../model-methods.md#yearly-401k-limits) says what happens to the $36,000: it stays in pay, is taxed, and then pays that year's costs or is saved in the brokerage account.

Observed in Excel — Projection showed $25,500 in J6 and $36,000 in CI6. The note beside the entry fit on Plan Inputs row 32.

### A market run that is canceled

The message says "No cells changed. Any previous batch remains in place." Results that were current before the run are still current. Results that were out of date stay out of date.

Observed in Excel — The owner canceled a run by hand and reported that it works correctly. The words of the message were not noted.

## Steps the owner did by hand

The owner did these on 27 December in the clicked build and reported that they work correctly. The words of the messages were not noted.

1. A second click on **Run market risk** while it runs.
2. **Cancel** during a run.
3. Living costs of $43,000 typed on **Plan Inputs** after a market run was started. **Summary** hid the old figures and said "Results are out of date. Calculate." at the top and "Out of date. Choose Calculate plan." under the title. The owner first read the page as blank, because those two lines are small. After **Calculate plan** and a new market run, the plan and the market results were current, with 995 of 1,000 fixed paths covering their costs.

## The macro prompt and macros off

Excel asks only when **Excel → Preferences → Security** is set to **Disable all macros with notification**. Set to enable all macros, as this Mac was before, it opens the workbook without a prompt.

The prompt says "This workbook contains macros. Do you want to disable macros before opening the file?" Below that: "Macros may contain viruses that could be harmful to your computer. If this file is from a trusted source, click Enable Macros. If you do not fully trust the source, click Disable Macros." Its buttons are **Disable Macros** and **Enable Macros**, the name **Start Here** uses.

After **Disable Macros** the workbook opened on its saved results. **Summary** showed the plan, its chart and "Up to date with the inputs." A click on **Calculate plan** changed nothing, and Excel said "Cannot run the macro ''macro-prompt-test.xlsm'!CalculatePlan'. The macro may not be available in this workbook or all macros may be disabled." The words before the exclamation mark are the name of the file. The owner saw the message first, and the same steps were then repeated to note its words. The copy was closed without saving and its hash did not change.

The calculation setting is under **Excel → Preferences → Calculation**. In the Visual Basic Editor, **Debug → Compile VBAProject** ended without an error in the clicked build.

## Figures of the milestone

| Figure | Value |
| --- | --- |
| File size and formula cells | 1,200,974 bytes and 28,623 formula cells across 27 sheets |
| Tests skipped, by reason | Pending full qualification. The 40 scripted commands above cover only this walkthrough. |
| Market runs over the limit | None in this walkthrough. The separate [twelve-case timing table](../decisions/engine-architecture.md#market-run-times-in-excel-for-mac) covers all six states. |

The Excel receipts listed as out of date in the [maintainer guide of v1.8.0](https://github.com/Jon-275/portfolio-workbench/blob/v1.8.0/tests/README.md) are renewed in the release qualification, not here.
