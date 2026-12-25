**Medicare income surcharges now follow the published 2027 table.** Earlier versions raised the 2026 figures by your inflation rate, so the income limits and amounts for 2027 were not the published ones. With costs by person, a single person with an income of $140,500 in 2025 pays $1,189.20 in 2027; the plan used to show $2,956.92. Yearly healthcare budgets now use the same table and the same rules.

**A tier starts just above its income limit.** A single person with an income of exactly $112,000 pays no surcharge, and one cent more starts tier 1. The last tier is the exception: it starts at exactly $500,000, or $750,000 for a couple.

**After 2027 the surcharges are an estimate.** The plan raises the 2027 income limits and amounts by your inflation rate, or by the inflation of each market trial. It rounds the limits to the nearest $1,000, never lowers the last one and keeps the others at or above the minimum in the law. Surcharge amounts usually grow faster than prices, so later surcharges may be too low. The official figures come out each fall for the next year.

**Market results can change for any plan with Medicare years.** This can happen even when your base plan pays no surcharge, because market trials with high returns can have incomes that do.

**A surcharge figure that cannot be used stops the plan.** The message names the cell on **Tax_Tables**, for example when it is blank or when an income limit is not above the one before it.

**One 2026 figure is corrected.** On **Tax_Tables**, the tier 4 Part B amount for 2026 is $446.30 a month, not $446.40. No plan year uses the 2026 table now.

**Projection** has two new columns with each person's surcharge tier, and a dash means no surcharge. With yearly budgets the plan still assumes no surcharge in the first two years, because that mode does not ask for past tax returns.

For maintainers: both engines take the floors and amounts from the `medicare_surcharge` block and write the year's table to `Year_Policy`. `test_policy_h5a` holds the rule in both engines, and the policy movement chain names every plan that moved.
