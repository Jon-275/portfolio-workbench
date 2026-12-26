**Risk Results and Risk_Settings now say when their results are out of date.** When the plan is out of date, not calculated or needs review, the line under the title of Risk Results and the last run status on Risk_Settings say so. Both were blank before. When only the market results are out of date, the last run status says **Out of date. Choose Run market risk.** Before, it said "complete". It also says when a run is incomplete or cannot be used.

**The sheets that keep the last market run now say so when it is old.** Risk_Trials and Funding_Path_Data show the same line as Risk Results above their tables, and their rows turn gray when they are out of date. The rows stay. Funding_Paths shows that line too: before, it always said to run market risk, also when the plan had to be calculated first.

No figure changes.

For maintainers: the state comes from `Risk_Data!Z1` alone. Risk Results B3, Risk_Settings A43 and A44, Risk_Trials A3, Funding_Path_Data A3 and Funding_Paths A2 are named in `test_cp6_scope`, with the look of the first four sheets: the new line, the gray rule of the stored rows, and no gray on a line that names a state. The message of the last run shows for a current run only. The review census of `product_review` now counts the line on Summary as a kind of its own, these five texts as banners, and the two legal limits on Plan Inputs.
