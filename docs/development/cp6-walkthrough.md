# CP6 walkthrough in Excel for Mac

This page records one walk through the v1.8.0 workbook in Excel for Mac, from opening the file to printing it. All plans are fictional. **To fill in** marks a result that has not been recorded yet. The page is a receipt only when none is left.

| Setting | Value |
| --- | --- |
| Date | **To fill in** |
| Workbook SHA-256 | **To fill in** |
| Commit it was built from | **To fill in** |
| Excel and macOS | **To fill in** |

## Steps

| Step | What to see | Result |
| --- | --- | --- |
| 1. Open the workbook. Read the macro prompt. Open it first with macros off, then with macros on. | With macros off every sheet can be read and no button runs. With macros on, **Start Here** leads to **Summary**. | **To fill in**, with the exact words of the prompt |
| 2. Choose **Calculate plan** on **Summary**. | The line under the title says "Up to date with the inputs." The base plan takes about a second. | **To fill in**, with the seconds |
| 3. Raise the yearly spending, then calculate. Do the same with one law figure on **Tax_Tables**. | The line says "Out of date. Choose Calculate plan." and the old answer is hidden. Calculating clears it. | **To fill in** |
| 4. Type 13 as birth month. | "Check this input" refuses it and asks for a whole month from 1 to 12. | **To fill in** |
| 5. Leave needed entries blank or wrong, one at a time, and calculate. | The message names the entry and its row on **Plan Inputs**. No old figure shows as current. | **To fill in** |
| 6. Look at **Plan Inputs**, **Tax_Tables** and the tab colors. | Notes and notices can be read in full, the index links land on their sections, and the colors match the [guide](../model-guide.md#sheets-and-tab-colors). | **To fill in** |
| 7. Run 100 market paths, then view path 1. | The market results are current, and **Path_Ledger** shows code 1. | **To fill in**, with the seconds |
| 8. Run 1,000 paths and 33 stresses. | The run ends with current results. The [limits](../decisions/engine-architecture.md#market-run-times-in-excel-for-mac) are 30 seconds for Texas Single and 2 minutes for every other case. | **To fill in**, with the seconds of each case timed |
| 9. Start the market run again and choose **Cancel**. | See the fourth case below. | **To fill in** |
| 10. Save, close and open again. | Plan, market results and the path shown are still current. | **To fill in**, with the file size |
| 11. Preview the printed **Summary**. | Six pages, with nothing cut off. | **To fill in** |

## Four cases, followed with the guides alone

A reader who has only the guides and the workbook should be able to say why each result is what it is.

### A withdrawal of $732, not $731

A couple in Oregon, both 66 in 2027, has $199,250 of other income, spends $161,383 a year and holds $760 of traditional savings. The withdrawal itself can cost the plan a tax credit.

**Funding_Detail** shows for 2027 a request of $732, a next lower request of $731 and the status Funded. The [guide](../model-methods.md#how-a-withdrawal-is-found) says what that means: the plan accepts an amount when it pays every bill and tax of the year and the next smaller one does not. In 2028 the status is Unfunded and the kind of request is exhaustion: the plan drew the last $29.79 and it was not enough.

**Funding_Detail** does not show by how much $731 falls short. The project's tests hold that figure: 53 cents.

An earlier form of this case compared savings of $750 and $760 with spending of $160,063. Since the deduction for people aged 65 or over was added, neither plan needs a withdrawal in 2027, so it no longer shows the difference.

Result in Excel: **To fill in**

### A claim age of 45

The entry is refused. The text asks for a whole Social Security claim age from 62 to 70. It says what to enter if you have claimed already, if you are over 70 and have not claimed, and if you have no benefit. No result is calculated from the refused entry.

Result in Excel: **To fill in**

### Savings above the legal limit

The example's person is 36 in 2027 and asks to save $60,000 a year, which is $61,500 in 2027 dollars. **Projection** shows that $25,500 is saved and $36,000 is above the limit. The [guide](../model-methods.md#yearly-401k-limits) says what happens to the $36,000: it stays in pay, is taxed, and then pays that year's costs or is saved in the brokerage account.

Result in Excel: **To fill in**

### A market run that is canceled

The message says "No cells changed. Any previous batch remains in place." Results that were current before the run are still current. Results that were out of date stay out of date.

Result in Excel: **To fill in**

## Figures of the milestone

| Figure | Value |
| --- | --- |
| File size and formula cells | **To fill in** |
| Tests skipped, by reason | **To fill in** |
| Market runs over the limit | **To fill in**, each case by name |

The Excel receipts listed as out of date in the [maintainer guide](../../tests/README.md) are renewed in the release qualification, not here.
