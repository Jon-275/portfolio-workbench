**Summary now says on its first page whether the result is up to date.** The line under the title says that the result is up to date, out of date, not calculated yet or needs review from a given year, or that an entry needs attention. It prints with the page.

**The last page of Summary says how to read the results.** Three lines say that withdrawals are before tax, that the base plan earns the expected return of your investment mix every year, and what the plan leaves out.

**Messages say what happened in words.** If a check inside the calculation fails, the message names the check and the year and says that no results were changed. A message about an entry names the cell you typed in on Plan Inputs, not the hidden sheet behind it. If the plan is not complete, the message repeats what Plan Inputs asks for. Market risk now says that it needs a plan with at least one year after the opening year.

No figure changes.

For maintainers: the Python reader now refuses a Medicare start age outside 0 to 126 when healthcare is priced by person, as the workbook already did. It is the only refusal that changes in this milestone. `test_summary_assumptions` holds the texts. The message a run keeps for the tests is as before.
