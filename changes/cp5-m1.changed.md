**People of 65 or over now have the federal deduction for 2025 to 2028.** The plan starts in 2027, so it applies in 2027 and 2028. Each person who is 65 or over by the end of the year can deduct up to $6,000 more. The amount falls by 6% of income above $75,000 on a Single return or $150,000 on a Joint return. A single person of 66 with $60,000 of income in 2027 pays $3,980 of federal income tax, not $4,700. From 2029 the tax is as before.

**Only the federal income tax changes directly.** Marketplace credits, Medicare surcharges and the alternative minimum tax use income before this deduction. Oregon and Missouri let you deduct federal tax, so your tax there can rise a little.

**A withdrawal or Roth conversion that takes your income above the limit costs more.** It takes away part of the deduction. With withdrawal order 2, a withdrawal or conversion that fills a tax bracket does not count the deduction, so it can stop short of the bracket's end.

The plan assumes a valid Social Security number for each person who has the deduction. A loss carried forward follows the statute. The draft 2026 Schedule D worksheet gives another figure in one case: it keeps $5,000 of a loss where the plan keeps $3,700. We will check the final worksheet.

Plans in which nobody is 65 or over by the end of 2028 do not change, and neither do the example's results. **Projection** and **Year_Policy** show the deduction, how many people have it and the figures used.

For maintainers: both engines read the figures from the block on **Tax_Tables**. `test_policy_m1` holds the rule in a plan, `test_m1_end_state` the recorded plans and `test_combined_households` six households where several rules meet. The private copies of the deduction in the Missouri quote are gone. The replay of the v1.7.0 workbook has no such deduction.
