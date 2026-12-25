**With yearly healthcare budgets, your health savings account (HSA) now pays only the costs you mark as eligible.** Earlier versions let it pay every healthcare cost in retirement. Two rows under **Spending and healthcare** on **Plan Inputs** now set the share of each budget it can pay, one for before Medicare and one for age 65 or older. The existing share for long-term care now also applies with yearly budgets. The HSA can pay a Medicare income surcharge from the year its owner turns 65.

**These shares start at 0%, and at 0% the HSA pays nothing toward that cost.** A plan from an earlier version that relied on its HSA can therefore run short of cash earlier, until you enter the shares that fit your costs. A blank share stops the plan, and the message names the row.

If the spouse who owns the HSA dies first, the account is now treated as the survivor's from the next year, with yearly budgets and with detailed healthcare. The **Healthcare** sheet says so while the account holds money. Earlier versions stopped using the account in a detailed plan and asked you to confirm who owned it.

For maintainers: both engines take the eligible amount from two new columns of `Healthcare`, the budget part and the long-term care part. `test_policy_c1` holds the rule in both engines, and the policy movement chain names every plan that moved.
