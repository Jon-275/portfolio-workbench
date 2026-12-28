**The workbook has fewer tabs, in a clearer order.** You see 20 of them. **Summary** is the second tab, before **Plan Inputs**. **Appendix** comes right after **Plan Inputs** and has a link to every tab you can see after it.

**The sheets that only hold data are hidden.** They are **Report_Data**, **Risk_Data**, **Funding_Path_Data**, **Risk_Trials** and **Engine_State**, next to **Inputs**, which was hidden before. The calculation still uses them. To look at one, choose Unhide from the menu of any tab.

**Funding_Paths is gone.** To follow the low, median or high market path year by year, take its **Path code** from **Risk Results**, enter it on **Path_Ledger** and choose **View path** on **Summary**.

**Tax_Tables no longer shows figures that no plan used:** the older table of 2026 Medicare surcharges, joint and single, and three older poverty guideline amounts.

No result, tax amount or rule changes.

For maintainers: `tests/tab_cleanup.py` names every removed cell and `test_tab_cleanup` holds the build to it.

- Removed cells that held something: Funding_Paths 15,165 (15,121 formulas and 44 values), Risk_Data 765, Report_Data 395, Tax_Tables 58, Inputs 20, Cash_Flow 15 titles and headers whose columns moved left, and one link on Risk Results. Engine_State has 171 formulas fewer, because 39 cleared figures left the list of entries of the base plan and 45 left that of the market run.
- The build has 26 sheets and 12,185 formula cells. Before this change it had 27 and 28,623.
- Both engines lost the six yearly sums of the older surcharge table. No rule read them.
- A result saved by an earlier v1.8.0 build reads as out of date, because the list of entries is shorter. Calculate again.
- Messages of the engine about market results name them in words, not by a hidden sheet. Two messages about a damaged file, for example with calculation switched off on one sheet by code, still name that sheet.
