**If you use yearly healthcare budgets and are retired and 65 or over in the first two plan years, you must now enter two past years' income.** Medicare sets each year's surcharge from the tax return of two years earlier. Before, yearly budgets did not ask for those returns and showed no surcharge in the first two years, however high your income was. For example, a single person of 67 with an income of $140,500 in 2025 now pays $1,189.20 in 2027.

For each return, enter the filing status, the tax year and the income on **Plan Inputs**, at the end of **Spending and healthcare**. The first plan year uses the return for the year before the opening year, and the second uses the opening year's return. If only one of those years needs a return, the plan asks for that one.

**Until you do, the plan has no result.** The message at the top of **Plan Inputs** says what is missing and where, such as "Enter Medicare income for the return before the opening year on Plan Inputs row 49". The plan never guesses a missing income. If your income was 0, enter **0**.

**A survivor is tested on the couple's income limits for two more years.** The return of two years earlier was still a joint one. Yearly budgets used the single person's limits from the first year after the death.

**Projection** has two new columns: the income each year's surcharge is tested on, and whether it is from an entered return or from the plan.

For maintainers: `test_policy_h5b` holds the rule in both engines and in the checks of the workbook. A recorded plan that is now refused stays in every comparison with a confirmed income of 0, which gives its earlier figures.
