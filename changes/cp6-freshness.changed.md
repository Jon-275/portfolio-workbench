**Risk Results and Risk_Settings now say when their results are out of date.** When the plan is out of date, not calculated or needs review, the line under the title of Risk Results and the last run status on Risk_Settings say so. Both were blank before. When only the market results are out of date, the last run status says **Out of date. Choose Run market risk.** Before, it said "complete". It also says when a run is incomplete or cannot be used.

No figure changes.

For maintainers: the state comes from `Risk_Data!Z1` alone. Risk Results B3 and Risk_Settings A43 and A44 are named in `test_cp6_scope`. The review census of `product_review` now counts the line on Summary as a kind of its own, these two texts as banners, and the two legal limits on Plan Inputs.
