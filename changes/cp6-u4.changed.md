**The guides describe the workbook as it now works.** You change an entry, then choose **Calculate plan**, and the guides give this as a step of its own. They explain the line under the title of **Summary**, which says whether the results are up to date, out of date, not calculated yet or in need of review. They say what each button does, what **Cancel** keeps, what each message asks of you, and what still works with macros off or with manual calculation.

The input guide follows **Plan Inputs** as it is now, with the savings limits, the wages of the year before and the claim ages the plan accepts. It also lists what to enter differently in a plan from an earlier version, since there is no import. The guides to the detailed sheets add **Year_Policy**, **Funding_Detail** and **Engine_State**.

No figure of the workbook changes. The guides no longer give a time for a market run.

For maintainers: `test_docs_guides` compares the labels, messages, sheets and figures of the guides with the built workbook and the Python engine. `test_docs_figures` now covers every section of seven guides.
