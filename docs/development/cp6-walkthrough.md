# CP6 walkthrough in Excel for Mac

Four scripted sessions used separate copies of the same fictional plan. All 40 commands finished and each session closed its copy. The scripts called the engine directly. The observations below apply only to the build identified here. The interactive checks are still open, so this is a partial record.

| Setting | Value |
| --- | --- |
| Date | 26 December 2026 |
| Workbook SHA-256 | `c33fdb54fd82e7ddbdf0ccbc133e78d3faf4d6e41303488a5d087ed448d10eb5` |
| Commit it was built from | `131ea733ef07a560e5600f2fbab78af6170e5448` |
| Excel and macOS | Excel 16.118.1 on macOS 27.3.1 |

## Steps

| Step | What to see | Result |
| --- | --- | --- |
| 1. Open the workbook. Read the macro prompt. Open it first with macros off, then with macros on. | With macros off every sheet can be read and no button runs. With macros on, **Start Here** leads to **Summary**. | Open. Record the prompt and both button behaviors during interactive opening. |
| 2. Choose **Calculate plan** on **Summary**. | The line under the title says "Up to date with the inputs." The base plan takes about a second. | The plan and conversion comparison completed together in 0.7, 0.6 and 0.6 seconds. The example covered spending and taxes through age 95. |
| 3. Raise the yearly spending, then calculate. Do the same with one law figure on **Tax_Tables**. | The line says "Out of date. Choose Calculate plan." and the old answer is hidden. Calculating clears it. | Raising spending by $100 hid the old answer. Recalculation updated it. Restoring spending recovered the original balance. Changing a law figure marked results out of date and restoring it cleared the warning. |
| 4. Type 13 as birth month. | "Check this input" refuses it and asks for a whole month from 1 to 12. | The engine refused 13 and named row 13. The entry validation dialog still needs a keyboard check. |
| 5. Leave needed entries blank or wrong, one at a time, and calculate. | The message names the entry and its row on **Plan Inputs**. No old figure shows as current. | Seven refusals hid the old answer. Three named the row directly. Four returned a general engine message with more detail on Plan Inputs. Check the user-facing dialog separately. |
| 6. Look at **Plan Inputs**, **Tax_Tables** and the tab colors. | Notes and notices can be read in full, the index links land on their sections, and the colors match the [guide](../model-guide.md#sheets-and-tab-colors). | The notes fit in the captured views. At 100% zoom, use B5 to reach the index in J. The four long tax notes fit. Link destinations still need confirmation. |
| 7. Run 100 pairs and 33 stresses, then view path 1. | The market results are current, and **Path_Ledger** shows code 1. | 233 outcomes in 4.7 seconds. Viewing path 1 took 0.4 seconds. Both statuses were current. |
| 8. Run 1,000 pairs and 33 stresses. | The run ends with current results. The [limits](../decisions/engine-architecture.md#market-run-times-in-excel-for-mac) are 30 seconds for Texas Single and 2 minutes for every other case. | 2,033 outcomes in 28.9 seconds for the Texas example. The plan covered costs on 996 of 1,000 fixed paths. |
| 9. Start the market run again and choose **Cancel**. | See the fourth case below. | Open. Check the Cancel button and preservation of the prior completed batch. |
| 10. Save, close and open again. | Plan, market results and the path shown are still current. | All five readings matched after reopening the 2.8 MB copy from the 100-pair run. |
| 11. Preview the printed **Summary**. | Six pages, with nothing cut off. | The six consecutive Summary pages fit without clipping. The extracted preview kept the workbook page numbers 38–43 of 3,896. Verify numbering separately in the release PDF. |

## Other observations

- In manual calculation, a changed value could leave the old status showing until Calculate plan ran. The run left Excel in manual mode.
- The spending and account decisions section fit on page six. Summary buttons, Risk Results links and the chart axis title were visible at the tested window size.
- The saved assumption records in Risk_Trials and Funding_Path_Data wrapped into narrow rows. The status bar could display the word FALSE. Check these two display issues on the corrected build.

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

Observed in Excel — Open. Confirm that canceling keeps the previous batch and its status.

## Interactive checks still open

Record the macro prompt and the names of the security and calculation settings. Check typed input validation, the actual refusal dialog, cancellation and editing during a run. Verify compilation in the VBA editor. Use a disposable copy and leave the security settings unchanged.

## Figures of the milestone

| Figure | Value |
| --- | --- |
| File size and formula cells | 1,200,974 bytes and 28,623 formula cells across 27 sheets |
| Tests skipped, by reason | No scripted steps skipped. Report suite exclusions by reason in the final qualification record. |
| Market runs over the limit | None in this walkthrough. The separate [twelve-case timing table](../decisions/engine-architecture.md#market-run-times-in-excel-for-mac) covers all six states. |

The Excel receipts listed as out of date in the [maintainer guide](../../tests/README.md) are renewed in the release qualification, not here.
