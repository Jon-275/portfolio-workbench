# Engine architecture

The rules that the workbook's VBA engine and the independent Python engine share. VBA comments cite the headings of this record, so a heading keeps its name.

For maintainers. [Maintainer tasks](../../tests/README.md) · [How the plan works, for users](../model-methods.md) · [Test reference](../maintain/test-reference.md)

The [v1.8.0 edition](https://github.com/Jon-275/portfolio-workbench/blob/v1.8.0/docs/decisions/engine-architecture.md) keeps the measurements, trials and rejected options behind these rules.

## Symbols

| Symbol | Meaning |
| --- | --- |
| $`w`$ | Total withdrawal of a year: the mandatory part and the discretionary part |
| $`M`$ | Mandatory withdrawal: a required distribution or a 72(t) payment |
| $`C`$ | Capacity: the largest total withdrawal. $`M \le w \le C`$ |
| $`m(w)`$ | Cash margin of the full quote at $`w`$: cash available less tax and spending |
| $`\hat m(w)`$ | Margin that the current piece predicts at $`w`$ |
| $`\tau`$ | Paying allowance, the double `1e-9` |
| $`G`$ | Scale of the year: the largest of capacity, cash income and required spending |
| $`\varepsilon`$ | Reprice threshold: $`\varepsilon=\max(10^{-6},\ 8\,\text{ulp}(G))`$ |
| $`\text{ulp}(x)`$ | Distance from $`\lvert x\rvert`$ to the next double |

## Owner decisions

| ID | Decision |
| --- | --- |
| A2 | The withdrawal is calculated interval by interval. The chosen one is priced in full before it is posted. |
| A7, A13 | There are two engines: VBA in the workbook, and Python as the independent check. There is no formula model. |
| A8 | Withdrawal requests are whole dollars of the total withdrawal, with the exceptions under [legal requests](#what-is-a-legal-request). A request pays when $`m(w)\ge-\tau`$. No other tolerance applies. |
| A9 | The VBA engine is checked in headless LibreOffice on every pull request that can change it. Excel for Mac remains the authority for what only Excel does. |
| A10 | The Python engine writes the example values on the owner's Mac. They cover the base plan. Market results ship empty. |
| A11 | The plan is calculated on request. A banner marks old results. |
| A12 | The workbook needs macros. |
| A14 | Guides and code comments explain the method. No sheet does. |
| A6 | 1,000 pairs and 33 stresses take at most 35 s for Texas Single and at most 120 s for the slowest state, in Excel for Mac. |
| Money cap | Both engines refuse a money entry above $`10^{12}`$ dollars in size. Exactly $`10^{12}`$ is accepted. |
| Oregon | Indexed amounts start from the Department of Revenue's 2026 figures. |
| Benefits | A Social Security claim age below 62 is refused. The benefit shown is the cash received. |
| Blank wages | A blank wage for the year before the plan takes this year's salary. The status says that it is an estimate. |
| Funds | A plan holds up to ten funds. Each has its own return, volatility and correlations. |
| Platform | Excel for Mac is the tested platform. Excel for Windows is untested. |

### Oregon indexing basis (unit OR-1)

The amount of a later year is the 2026 figure times the plan's tax index $`X`$, then rounded:

$`a_t = \text{round}\bigl(a_{2026}\,X_t + 10^{-9}\bigr)`$

| Amount | 2026 figure | Rounding |
| --- | --- | --- |
| Standard deduction | 2,900 Single, 5,800 Joint | Down to 5 dollars |
| Exemption credit | 260 | Nearest dollar, half up |
| Single chart floors | 4,550 and 11,400. The floor at 125,000 is fixed | Down to 50 dollars |
| Federal tax subtraction caps | 8,750, 7,000, 5,250, 3,500, 1,750 and 0 | Down to 50 dollars |

- The guard of $`10^{-9}`$ dollars gives a typed rate its decimal meaning: $`5{,}800\times1.025`$ is 5,945.
- A floor never falls below 2026 and stops at 125,000 for each filer.
- ORS 316.085(3)(b) names no rule for a tie. Half up is the project's choice.
- Oregon law indexes from older base years by the CPI, so a published figure can differ. With the index $`X`$, the deduction is low by less than $`5X`$, a floor by less than $`16.53X+50`$ and a cap by less than $`15.22X+50`$. The credit is within $`0.5X`$ for each filer.

### Oregon chart bases (unit OR-2)

The Department of Revenue prints whole-dollar bases. With $`F_j`$ the floor and $`\rho_j`$ the rate of band $`j`$, the base $`b_j`$ and the tax $`T`$ are

$`b_{j+1} = b_j + \text{round}\bigl(\rho_j\,(F_{j+1}-F_j) + 10^{-9}\bigr)`$

$`T(y) = b_j + \rho_j\,(y-F_j)\quad\text{for } F_j < y \le F_{j+1}`$

In 2026 the bases are 216, 678 and 10,618 for Single and 432, 1,357 and 21,237 for Joint. The band below a floor owns the floor. At a floor the tax steps by at most half a dollar for each band.

The rule gives 20 of the 26 figures printed on the charts of 2024 to 2026. The other six are on the 2025 estimate charts, which are printed to ten dollars. Two approximations remain:

- Form OR-40 uses a table in steps of 100 dollars for income under 50,000. The plan uses the chart. The two differ by at most $`50\times0.0875+0.50=4.875`$ dollars.
- Form OR-40 starts its top band again at 50,000. The two differ there by at most 0.50 dollars.

## Layers

| Layer | Where | Written by |
| --- | --- | --- |
| Entries | **Plan Inputs**, **Inputs**, **Asset_Allocation**, **Fund_List**, **Risk_Settings**, **Income_Targeting** | The user. Checks and links are formulas |
| Law | **Tax_Tables** | Maintainers. Data only, each with its source and year |
| Engine | VBA modules | Code. It holds the method and no rate or threshold |
| Ledgers | **Projection**, **Cash_Flow**, **Healthcare**, **Roth_Access**, **Checks**, **Year_Policy**, **Funding_Detail**, **Conversion Detail**, **Risk_Data**, **Funding_Path_Data**, **Path_Ledger** | The engine. Values only |
| Reports | **Summary**, **Annual Detail**, **Risk Results**, charts | Formulas that read the ledgers |
| Check | `tools/risk_engine` | The same calculation in Python, from the same entries |

```mermaid
flowchart LR
  E["Entries and law"] --> V["VBA engine"]
  E --> P["Python engine"]
  V --> L["Ledgers"]
  L --> R["Reports"]
  L --> C{"Equal, bit for bit?"}
  P --> C
```

The seven base ledgers have 468 columns. `contracts/ledger_fields.json` lists them.

## Engine modules

The same steps exist in VBA and Python. Both are written by hand, and neither is generated from the other.

| Step | VBA modules in `tools/vba/engine/` | Runs in |
| --- | --- | --- |
| Read the sheets | `EngineSheetRead`, `EngineFunds`, `EngineViewRead` | Excel |
| Hold the entries | `EngineInputs`, `EnginePlan` | Kernel |
| Work out the facts of each year | `EngineFacts`, `EngineSocialSecurity` | Kernel |
| Index the law | `EnginePolicy`, `EngineStatePolicy` | Kernel |
| Price one transaction | `EngineQuote`, `EngineState`, `EngineSchedule`, `EngineDecimal` | Kernel |
| Choose the withdrawal | `EngineLegal`, `EngineWalk`, `EngineFunding` | Kernel |
| Open and close a year | `EngineYear`, `EngineSettle` | Kernel |
| Run the plan | `EngineKernel`, `EngineLedger` | Kernel |
| Run the market trials | `EngineRandom`, `EnginePaths`, `EngineMarket` | Kernel |
| Prepare the market results for the sheets | `EngineMarketRows`, `EngineMarketNotice` | Excel |
| Compare conversions | `EngineConversion` | Kernel |
| Prepare the comparison for its sheet | `EngineCompare` | Excel |
| Control a run | `EngineRunner` | Excel |
| Write the results | `EngineWriter` | Excel |
| Shared constants and arithmetic | `EngineTypes`, `EngineFactFields`, `EngineLedgerFields`, `EngineMath` | Kernel |

Rules:

1. Law is data in **Tax_Tables**, and both engines read it there. A blank stops the run. It is never read as zero.
2. Indexed law follows the inflation of the path. An amount that the law fixes in dollars does not.
3. A quote is a pure function of the year's facts. It changes nothing but its own results.
4. Each rule that depends on the withdrawal is declared once, as a [schedule](#schedule-format).
5. One direction a year: opening, facts and law, withdrawal, full quote, settlement, closing.
6. The kernel reads and writes no sheet. The same source runs in Excel and in LibreOffice.
7. A result is complete or is not written.

### Packaging and hosts

- `tools/vba_modules.py` lists each module, its file and where it may run.
- `tools/package_macro.py` puts the engine modules into the workbook and compares each with its source. The `MarketRiskRunner` module of v1.7 is not part of it.
- There is no sheet code and no workbook code. Each button calls a macro in a standard module.
- The harness modules in `tools/vba/harness/` are for tests and are never in the product workbook.
- Do not name a parameter `Scale`. It is a statement keyword, and Excel for Mac does not compile it.
- Keep a private procedure name different from every public one. A host can resolve a public call to a private procedure of another module.

## Run states and invariants

The plan and the market results each have a state.

| State | Meaning | What the user sees |
| --- | --- | --- |
| `none` | No result has been written | "Calculate the plan." |
| `current` | The stored context equals the live context | The figures |
| `stale` | An entry, a law figure or the engine changed after the run | "Results are out of date. Calculate." |
| `review` | A year could not be settled. The years before it are written | "Needs review from" and the year |
| `invalid` | The entries cannot be used | "An entry needs attention. Choose Calculate plan to see which one." |

```mermaid
stateDiagram-v2
  [*] --> none
  none --> current: run completed
  none --> review: a year stopped
  current --> stale: entry or law changed
  stale --> current: run completed, or edit undone
  stale --> review: a year stopped, or edit undone
  review --> stale: entry changed
```

The entries become `invalid` from any state, and return to the state that the contexts show. During a run the sheets hold the earlier result. A failed or canceled run leaves that result and its state as they were.

Invariants:

1. A run that fails or is canceled before the write changes no cell.
2. A half-finished write is never shown as current. [The write](#the-write-is-not-atomic)
3. `current` needs a stored context equal to the live one. Only a completed run or the release build sets it. The release build does so for the base plan alone.
4. Market results are `current` only when the plan is `current` with the same entries.
5. Each year posts one transaction. For every account and owner, the opening balance plus the flows equals the closing balance.
6. A path that ends in review makes the batch incomplete. The batch is not counted and does not replace an earlier one.
7. A path view writes to **Path_Ledger** only.
8. One run at a time. A second request is refused as busy.

### What the dialog says

- A run keeps its message as it was raised. Only the dialog rewords it, so a change of wording never changes a comparison.
- `EngineSettle` stops a run when the figures of a year do not agree, with a code from `S2` to `S12g`. The dialog names the year, the check and the code, and says that the fault is in the workbook.
- A code counts only as a word of its own. `Tax_Tables!S4` is not a code.
- For an entry, the dialog names the cell on **Plan Inputs** that the person can change, in the column of the scenario in use.
- While **Scenario to view or edit** (`Plan Inputs!B4`) is not 1, 2 or 3, a selected value has no column to follow. The dialog then asks for a scenario in place of the sentence that names the value. An entry of every scenario is still named by its own cell.
- A function that rewords never raises an error. If it fails, the first text is shown.

### The engine skeleton

`EngineRunner` owns a run: the buttons, the claim, cancellation, the check of the context before the write, and Excel's settings. `EngineWriter` alone assigns cells. `EngineTest_Run` runs with a planned fault and shows no dialog. Only a test calls it.

| Stage | Planned fault |
| --- | --- |
| `READ` | The run stops after the entries are read |
| `COMPUTE` | One path stops with an error. The base plan is path 0 |
| `CANCEL` | Cancel is requested before a path |
| `REVIEW` | One path returns "Needs review" |
| `WRITE` | The write stops after a number of sheets, and the earlier results are restored |
| `RESTORE` | The write stops, and the restore fails too |
| `BUSY` | A second request arrives during a run |
| `ABANDON` | The write stops and nothing is put back |

After a failed write the writer restores the earlier values, then the context, and reads every cell back. It says "restored" only when each cell holds what it held.

### The run-state cases

`tests/engine_state_cases.py` holds 18 cases on a small fixture workbook with a stub in place of the calculation. A LibreOffice driver and an Excel driver run the same cases. Each saved copy is compared whole with an earlier one: every cell except the named ones, and the protection of every sheet. `UNTESTED` in the same file names the 16 items that no case shows. The fixture is described in `tests/engine_fixture_workbook.py`.

### The context marks each kind of cell

The context is a text with one segment for each entry and law figure. The engine compares it before and after a run and stores it with the result.

| Kind | Segment |
| --- | --- |
| Blank | `b` |
| Logical value | `l1` or `l0` |
| Number, or a date | `n` and the number with 15 significant digits |
| Text | `t`, its length, a colon and the text |
| Calculation error | The context is an error, and no result is current |

- Before the kind, a segment holds `f` for a formula or `v` for a typed value.
- The kind comes before the value, so the logical value `TRUE` and the text `TRUE` differ. The length before a text keeps one segment from passing for two.
- The logical test comes before the number test, because LibreOffice holds a logical value as a number.
- The product splits the context into eight cells. No segment is split.
- A number that needs more than 15 significant digits makes the context an error, so the state is `invalid`. [Precision at Calculate](#precision-at-calculate) names its cell.
- The decimal separator follows the user's locale, so results saved in one locale can show as out of date in another.

### Kernel base, audit and review checks

`EngineSettle` checks each year before it is kept. A gap may be at most 4 units in the last place of the year's largest amount.

| Code | Identity |
| --- | --- |
| S1 | One transaction a year |
| S2 | The three account draws are from 0 to their access and add to the request, or to $`M`$ |
| S3 | The Roth layers add to the Roth draw |
| S4 | Tax paid + tax carried = opening payable + tax of the year |
| S5 | Spending paid + spending unpaid = spending due |
| S6 | Cash available = tax + spending + Roth saving + deposit + any negative rest |
| S7 | Closing basis = basis kept + deposit + dividends + interest, or 0 when the account is empty |
| S8 | No account balance falls below zero by more than the gap |
| S9 | Balance, basis, tax and shortfall are finite |
| S10 | In the harness, a fresh price of the posted request gives the same values |
| S11 | Shortfall = tax carried + spending unpaid |
| S12 | The mandatory withdrawal is counted once: in the draw, in income, in cash, in the conversion room and in saving |

Two rules are read here and nowhere else:

- Only the loss that lowers taxable income after the standard deduction is used up. The rest carries forward.
- The HSA pays at most the qualified cost. In a working year that cost is 0.

[How the plan works](../model-methods.md#one-year-step-by-step) gives the formulas of a year, the limits on saving, the Medicare surcharge and Social Security.

### The write is not atomic

Excel has no transaction across sheets. The writer therefore works in this order:

1. Keep the earlier values and context in memory.
2. Clear the stored context. From here no result can show as current.
3. Write the ledgers and read each cell back.
4. Write the new context.
5. If a step fails, restore the values and then the context. If the restore fails, the context stays clear.

A cancel is read before step 2 only: after the base plan, between market paths and between rows of the conversion comparison.

### Sheet protection

The writer unprotects each ledger sheet before it writes and restores the protection on every exit. Excel for Mac can show a sheet when a macro unprotects it. The writer therefore notes which sheet is shown and shows it again at the end.

## Recalculation trigger (decision A11)

Editing an entry starts no run. The user chooses **Calculate plan**. The banner is a formula over the contexts, so it works without macros.

In Excel for Mac an entry on another sheet can still be undone after a run. The results then show as out of date. Undo on the sheet that the engine writes, and undo in Excel for Windows, are untested.

## Schedule format

A schedule declares one rule that depends on the withdrawal.

| Part | Meaning |
| --- | --- |
| Measure | The income or account amount that the rule reads, such as federal AGI |
| Knots | The values of the measure where the rule changes, in ascending order |
| Pieces | One more than the knots. On each, the rule is $`a+b\,(x-x_0)`$ for the measure $`x`$. The anchor $`x_0`$ of a tax band is its floor |
| Jump | A knot where the two pieces differ by more than $`10^{-6}`$ |
| Owner | The side that the knot itself belongs to |

At a withdrawal $`w`$ a schedule returns its value, the piece that starts just after $`w`$, and the distance to the next change.

- A knot is moved into withdrawals only on the current piece, where every measure is known. The walk therefore goes up piece by piece.
- A piece of the margin is $`\hat m(w_0+x)=v+s\,x+q\,x^2`$. Both roots are used when $`q\ne0`$. A higher degree returns "Needs review".
- Each minimum or maximum of two amounts adds its own change point.
- "Just after" a point means $`10^{-6}`$ dollars beyond it.
- Coincident knots each keep their own rule name.

## Legal requests and the selection rule

Amounts are dollars of the modeled year.

### What is a legal request

The set $`L`$ of requests that a year can make:

$`L = \lbrace M\rbrace \ \cup\ \lbrace n\in\mathbb{Z}: M<n\le C\rbrace \ \cup\ \lbrace e_a\rbrace \ \cup\ \lbrace c_j^-,\,c_j^+\rbrace`$

- $`M`$ is the mandatory withdrawal at its exact amount.
- $`n`$ is a whole dollar of the total withdrawal.
- $`e_a`$ is the amount that empties an account or a layer of Roth savings. It can carry cents.
- $`c_j^-`$ and $`c_j^+`$ are the whole cents on either side of jump $`j`$. Each is computed as $`k/100`$ and never as $`M`$ plus an amount.

A request outside $`[M, C]`$ is left out.

### What is chosen

$`w^{*}=\min\lbrace\,w\in L : m(w)\ge-\tau\,\rbrace`$

If no request pays, the year is unfunded and $`w^{*}`$ is the earliest request with the largest margin.

```mermaid
flowchart TD
  A["Price M in full"] --> B{"Pays?"}
  B -- Yes --> F["Funded"]
  B -- No --> C["Solve the piece for its first paying request"]
  C -- Found --> D["Price that request in full"]
  C -- None --> H
  D --> E{"Full price agrees with the piece?"}
  E -- No --> R["Needs review"]
  E -- Yes --> G{"Pays?"}
  G -- Yes --> K{"The request below fails?"}
  K -- Yes --> F
  K -- No --> N["Move down once, or needs review"]
  G -- No --> H{"Another request up to capacity?"}
  H -- Yes --> C
  H -- No --> U["Unfunded: earliest request with the largest margin"]
```

- A piece that does not pay does not end the walk, because a later jump can raise the margin.
- A paying range that holds no legal request is counted (`between_dollars`). The year is then unfunded, although an amount between two requests would pay.
- Equal margins go to the smaller request.

### Conversion passes

1. The first pass includes the year's conversion. If it pays, it is posted.
2. If it is proven unfunded, a second pass runs without the conversion and is posted, funded or not.
3. After "Needs review" there is no second pass.
4. The conversion comparison keeps the conversion it was asked for and never tries again.

### Margins close to zero

A request pays when $`m(w)\ge-\tau`$, with equality included. Each margin in $`[-\tau,0)`$ that pays is counted, and both engines report the same count. Exact arithmetic in a test uses the exact value of the double `1e-9`.

### Search tolerances

These decide where the walk looks. Only the full quote decides whether a request pays.

| Tolerance | Value | Use |
| --- | --- | --- |
| Piece end | $`\varepsilon`$, as a distance | A request this close to an end is priced, not predicted |
| Agreement | $`\varepsilon`$ | $`\lvert m(w)-\hat m(w)\rvert>\varepsilon`$ returns "Needs review" |
| On a cent | $`\varepsilon`$, as a distance | A jump this close to a whole cent is on that cent |
| Jump | $`\varepsilon`$ | A larger difference at the end of a piece is a real jump |
| Probe offset | $`10^{-6}`$ dollars | The distance for "just after" |

$`\varepsilon`$ is $`10^{-6}`$ while $`G<2^{30}`$ dollars. A change to a value here changes both engines.

### Run-time checks on every walk

- A paying candidate inside a piece must agree with the piece. So must a failing one, except where the piece also predicts a failure and does not rise. That one is compared only if the year ends unfunded.
- The request below the chosen one must not pay. If it pays by at most $`\varepsilon`$, the walk moves down once and counts it. A larger amount, or a second move, returns "Needs review".
- In tests, the full quote halfway along each piece must agree with the piece.

### The walk as built (P-5)

`tools/risk_engine/funding_direct.py` and `EngineWalk` hold these invariants. Code comments cite their numbers.

| ID | Invariant |
| --- | --- |
| I1 | Funded: $`w^{*}`$ is the smallest paying request in $`L`$, and the request below it fails |
| I2 | Unfunded: no request in $`L`$ pays, and the earliest one with the largest full margin is named |
| I4 | A doubt returns "Needs review" with the rule, piece and pass. There is no second method |
| I5 | On a quadratic piece, the first paying request comes from both roots |
| I7 | The same facts give the same choice, bit for bit, and a request is priced once |
| I9 | One pass with the conversion, then one without it only when the first is proven unfunded |
| I10 | A pass makes at most 600 local quotes (`StepBudget`) |
| I11 | Cents are listed only at a real jump of the margin. A declared jump that leaves the margin unchanged is counted (`flat_jumps`) |
| I12 | On a rising piece, a candidate that fails by rounding is a near tie. The next request is priced |
| I13 | A jump within $`\varepsilon`$ of a whole cent in $`[M,C]`$ is on that cent. The cent is priced to find its side |

- A capacity above $`2^{53}`$ cents is refused before anything is priced (`DrawAboveCentLimit`).
- A rule that no schedule declares is seen only where a full price is made. A change over a few dollars below the answer is not seen.

### Exact cents in VBA

Python decides a cent with exact fractions. VBA has only doubles, so `EngineLegal` uses sums of doubles that are exact:

- $`100w=p+e`$ exactly, by Dekker's product with the split factor $`2^{27}+1`$.
- The nearest cent comes from $`\lfloor p\rfloor`$ and the sign of $`(p-\lfloor p\rfloor-\tfrac12)+e`$. A tie takes the even cent.
- $`\lvert100w-k\rvert\le100\,\varepsilon`$ is the sign of a sum of four doubles, found exactly by Shewchuk's expansion.
- $`k/100`$ is one division, rounded once. Python's `int / int` gives the same double.
- "Strictly above $`x`$" and "at or below $`x`$" are exact comparisons, never $`x`$ plus a small number.

A value outside a procedure's range ends with a named fault and never with an answer.

### The walk in VBA

`EngineWalk` follows `funding_direct._Pass` step for step, with the same counters and trace.

- A declared jump is judged once, when a request reaches it or its piece ends.
- A candidate belongs to the piece it lies on, in $`(\text{start},\ \text{end}+\varepsilon]`$.
- A pass ends as selected, in review, refused by VBA alone, or with a fault.
- VBA refuses two cases that Python answers: a piece that starts at its turning point below the paying line (`SignedZero`), and owned brokerage in the walk. No workbook entry reaches either.
- When $`C`$ is within $`\varepsilon`$ below a whole dollar, the search for the best failed request can price that dollar, which is above $`C`$. Both engines do so. No recorded plan chooses it.
- A test can replay recorded prices in place of the quote. No product module can start that mode.

`EngineFunding` runs the passes and settles the year. It prices the request twice and compares the six cash values. A request equal to $`M`$ is posted as 0.

### The year opening in VBA

`EngineYear_Open` prepares a year from the last closing state, as `AnnualModel._advance` does: required distributions, medical costs, Roth access, benefits and the amounts that the walk needs.

- Only a selected request for the next year in order can be posted. A review, refusal or fault never advances the year.
- `EngineSettle_Post` works out the closing state apart from the opening one. `EngineYear_Commit` keeps it only after the checks.
- Roth money becomes available by the five-year and age-60 rules.
- A 72(t) plan stops conversions.
- A missing amount stops the run. Nothing is filled in.
- A new plan or calendar invalidates every earlier quote and result.
- For a savings share $`0<g<1`$ and room $`R`$, the capacity is divided by $`g`$ only when it is at most $`gR`$. This avoids an overflow for a very small share.

### The oracle

`tests/reference/enumerator.py` prices every legal request and takes the smallest that pays. It never reads the walk. `tests/reference/legal_requests.py` builds the jumps and exhaustion points from the rules. The enumerator also sweeps whole cents to find paying ranges with no legal request. It cannot see a paying range that holds no whole cent, or a jump of 0.02 dollars or less.

## Exception register

A shape outside this table returns "Needs review".

| Shape of the margin | Method |
| --- | --- |
| $`M`$ pays, or $`C=M`$ | Price one transaction |
| Straight line | Solve $`\hat m(w)=-\tau`$ |
| Quadratic, in a Marketplace credit band | Solve for both roots. The turning point gives candidates for the best failed request |
| Jump | List the two cents at the jump |
| Tax that does not change with the withdrawal, for owned brokerage | $`\hat m(w)=m(0)+w`$, checked at both ends |

### Jump sources

| Jurisdiction | Jump | Code | Notes |
| --- | --- | --- | --- |
| Federal | Marketplace credit begins at 100% and can end at 400% of the poverty line | `tax.py` | At 100% the margin rises |
| Federal | First Marketplace contribution band | `tax.py` | The other bands meet only if the table's rates do |
| California | Exemption credit steps | `state_plain.py:59-60` for the forecast credit, `california_exemption.py:70-90` for the dated credit | AGI is rounded half up to a dollar first. The value at a step belongs to the higher step |
| Missouri | Chart tax, rounded at each bracket floor | `missouri_shared_quote.py:74` | Up or down by less than a dollar |
| Missouri | Whole-percent share of the owner on a joint return | `missouri_tax.py:125` | |
| Missouri | Tiers of the federal tax deduction | `missouri_tax.py:149` | |
| Oregon | Exemption credit limit | `oregon_shared_quote.py:145` | A whole-dollar limit on federal AGI. The limit belongs to the lower side |
| Oregon | Tiers of the federal tax subtraction | `oregon_shared_quote.py:138` | Doubled on a joint return |
| Oregon | Chart floors | `oregon_shared_quote.py:142-144` | At most half a dollar for each band. The floor belongs to the lower band |
| Kansas, Texas, Florida | None | | |

On a joint return, Oregon's first cap tier and the threshold of the federal net investment income tax are both at 250,000 dollars. The federal rule is continuous there. The jump is Oregon's.

## Parity contract

VBA results equal Python results exactly.

1. **Same computer.** Both engines run on one computer in one job, and every compared value has the same bits.
2. **Across computers** the last bit can differ, because `Log`, `Exp`, `Cos` and `Sin` come from the host. Only values free of them are compared exactly across computers.
3. **Powers** are repeated multiplication in both engines, in the same order.
4. **A tolerance** is a decision. It names the value and the cause.
5. **Transport.** A number travels as four integers: $`x=(-1)^{s}\,(h\cdot2^{26}+l)\cdot2^{e}`$. No decimal text is parsed.
6. **Writers** put the shortest exact text of a number into a cell (`tools/xlsx_values.py`).
7. **A LibreOffice save keeps 15 significant digits.** Both engines therefore read the number from the saved cell.
8. **LibreOffice's `Range.Value2`** returns a number next to a whole number as that whole number, and negative zero as zero. The tests name each value it changes.
9. **Random draws** are compared as 32-bit words.
10. **Margins in the allowance** are counted in both engines, never tolerated by a check.
11. **No compared or shipped value is subnormal.** Excel for Mac stores one as 0. [Excel digits](../development/excel-digits.md) One household is the exception, by the lead ruling of 2026-12-18: `constructed-signed-zero` probes tiny values. They are 84 of the 748,942 compared facts (`Year!exempt` 72, `Year!cash_income` 8, `Year!one_off` 2, `Opening!basis` 2). The Python workbook writers refuse such a value, the separate-returns diagnostic `mfs_workbook.py` included.

### H2: brokerage income on what a sale leaves invested

For an opening value $`V`$, basis $`B`$ and sale $`s`$, the share that stays is

$`k=\dfrac{\max(0,\,V-s)}{V}`$, and $`k=1`$ when $`V=0`$

- Interest and dividends are their amounts without a sale times $`k`$. State-exempt Treasury interest scales in the same way.
- The basis sold is $`\min(B,\ sB/V)`$, or $`B`$ on a full sale. The gain is $`s\,(1-B/V)`$.
- The closing basis is $`\max(0,\ B-\text{basis sold})`$ plus the deposit, dividends and interest.
- The room for a Roth conversion is measured before the sale is known, with the income of no sale.

`annual.reconcile` holds the saved rows to the run that is shown. For a plan saved by v1.7.0, which taxed the whole opening value, it compares the years before the first sale and reports the later ones.

### S3: one state form

Every state is priced through `state_schedules.py` and `EngineState`, in the quote and in the posted year.

- A band is read from its floor: $`T(y)=b_j+\rho_j\,(y-F_j)`$. There is no other chart form.
- Missouri's chart is read on taxable income divided by the year's scale, and the tax is multiplied by the scale.
- A joint Missouri return splits income by a whole percent, half up:

  $`\text{percent}=\Bigl\lfloor\dfrac{100\,A}{A+B}+\tfrac12\Bigr\rfloor`$, held from 0 to 100

  $`A`$ and $`B`$ are the exact values of the shortest decimal text of the owner's and the spouse's income.
- A measure that is not finite is refused, as is a negative withdrawal, conversion or benefit.
- The plain state arithmetic is a test only, in `tests/state_plain.py`. The two differ by at most 4 units in the last place of the largest amount.

`EngineDecimal_OwnerPercent` finds the percent with whole-number arithmetic. Four short routes give the same answer when it is certain:

| Route | Condition | Answer |
| --- | --- | --- |
| Clear share | $`A,B`$ are 0 or from $`10^{-6}`$ to $`10^{15}`$, and the computed share is more than $`2\cdot10^{-9}`$ points from a half percent | The nearest whole percent. The error of the computed share is below $`7\cdot10^{-14}`$ points |
| Opposite signs, or two zeros | $`AB<0`$, or both are 0 | 100 when $`\lvert A\rvert>\lvert B\rvert`$, otherwise 0 |
| One is tiny | The larger is from 1 to $`10^{15}`$, and the smaller is below $`10^{-9}`$ of it | 100 or 0. The share is less than $`2\cdot10^{-7}`$ points from it |
| Near a half percent | $`A,B`$ are from 8 to $`10^{9}`$, and the share is within $`2\cdot10^{-9}`$ points of $`p+\tfrac12`$ | $`p+1`$ when $`(199-2p)\,A\ge(2p+1)\,B`$, otherwise $`p`$. The digits are compared as whole numbers below $`2^{53}`$ |

`tests/test_engine_owner_share.py` checks each route against exact fractions.

### LS: shared log1p and square-root forms

VBA has no `log1p`. Both engines use, with $`y=1+x`$:

$`\log(1+x)=\begin{cases}x & y=1\\[2pt]\dfrac{\log(y)\,x}{y-1} & \text{otherwise}\end{cases}`$

The inflation of a path uses $`(\sigma_\pi\sqrt{1-\psi^2})\,z_t`$, in this order. A $`\log(1+x)`$ that overflows is refused with the message "Account return exceeds the supported numeric range".

## VBA port rules

These rules keep one source text exact in Excel and runnable in LibreOffice.

`tools/vba_lint.py` checks the source text. It lists 13 rules left to review in whole or in part: 2, 3, 5, 8, 9, 10, 12, 13, 14, 16, 17, 19 and 23. Two tests check the header fields of rule 21, not the lint (see [rule 21 headers](#rule-21-headers)). It runs on the thirty-three engine modules and the nine harness modules, 42 in all: 0 findings and 785 review sites (685 in the engine modules, 100 in the harness). The 785 sites include 50 in `EngineKernel`. `--review-sites` prints each place that a person must read.

| # | Rule | How it is checked |
| ---: | --- | --- |
| 1 | Start every module with `Option Explicit`. | Lint |
| 2 | Kernel arithmetic uses `Double` and `Long`. `Boolean` and `String` hold flags and names. A `Variant` from the host is copied into typed arrays first. | Lint and review |
| 3 | No `WorksheetFunction` and no `Declare`. | Lint and review |
| 4 | No `LongLong`. 32-bit Excel and LibreOffice do not have it. | Lint |
| 5 | No whole-number arithmetic that can overflow. Convert one side first, as in `CDbl(half) * 65536#`. Excel raises error 6; LibreOffice does not. | Review, and a run in Excel for Mac |
| 6 | No `IIf`, because it evaluates both branches. Put a test before the division it guards. | Lint and review |
| 7 | No `Round` and no `^`. A power is a repeated multiplication, in the same order as in Python. | Lint |
| 8 | `Mod` and `\` only on `Long` values. The remainder of a `Double` is `x - Int(x / p) * p`. | Review |
| 9 | Round as Python does. `Int` is `math.floor`, `Fix` is `int()` and `-Int(-x)` is a ceiling. Use `CLng` only on a whole value. | Lint and review |
| 10 | A decimal literal is exact in binary, such as `0.5`. Build any other constant from variables or read it from the law. | Lint and review |
| 11 | No hex literal, and no literal of more than 15 significant digits. The VBA editor changes them. | Lint |
| 12 | Never produce infinity. Use a large finite number for "no further change". | Review |
| 13 | Python's `sum()` of floats is compensated: write the same sum. On a tie, `max` and `min` return the first argument. | Review |
| 14 | Hold a 32-bit word in a `Double`. Apply `Xor` to 16-bit halves only. No step reaches $`2^{53}`$. | Review |
| 15 | The kernel touches no sheet. Other modules read a range once with `.Value2` and write it once. | Lint |
| 16 | The kernel never turns a number into text or back. Numbers cross by the exact transport. | Lint and review |
| 17 | Each harness entry point traps its errors, writes a result file and a done file, and shows no dialog. | Review and a test |
| 18 | One ASCII source for both hosts. The test installer adds `Option VBASupport 1`. | Lint |
| 19 | Do not time a single call. `Timer` is too coarse. | Review |
| 20 | Give every array explicit bounds. No `Option Base`. | Lint |
| 21 | Each procedure has a header directly before it: what it does, a `Rule:` line, a `Source:` line and, for a step, a `Python:` line. See [rule 21 headers](#rule-21-headers). | Raw-text scan for the comment line. `test_vba_declarations` and `test_engine_step_names` for the fields. Review for whether the text is true. |
| 22 | The engine opens no file and reads no environment variable. | Lint |
| 23 | Size the yearly arrays for one path. Only the market run keeps output for the whole batch: at most $`2{,}033\times285`$ values and three ranked ledgers. | Review |
| 24 | No chained comparison. VBA reads `a <= b <= c` as `(a <= b) <= c`. | Lint |
| 25 | Only the module that declares a `Public` variable writes it. Others read it with the module name in front. See [storage read without a call](#storage-read-without-a-call). | Lint |
| 26 | A line-end `_` has a space before it. | Lint |

### Storage read without a call

A procedure call in Excel for Mac costs about 0.25 microseconds. The yearly loop therefore reads some storage of other modules directly, with the module name in front.

| Module, the only writer | Storage | Valid when | A direct reader gets otherwise |
| --- | --- | --- | --- |
| `EngineFacts` | `mFact`, `mSavedCells` | The facts are ready | Error 9: the reset erases them |
| `EnginePolicy` | `mPolicy`, `mSurcharge` | The policy is ready | Error 9 |
| `EngineStatePolicy` | `mValue`, `mRows` | The state policy is ready, and for `mRows` a schedule is built | Error 9 |
| `EnginePlan` | `mLawHeld`, `mLaw` | The plan is loaded | "Not held". The reader then takes the guarded procedure, which refuses. `LawCell` in the state policy refuses the year itself, with `PS_LAW_MISSING`. |
| `EngineYear` | `mState` | A state is set | Error 9 |
| `EngineYear` | `mOpened`, `mAccess`, `mVector` | A year is open | Error 9 |
| `EngineQuote` | `mF`, `mOut`, `mStateKind` | A facts vector is loaded, and for `mOut` a quote is priced | Error 9. The kind is -1, which is no state. |
| `EngineWalk`, `EngineLegal`, `EngineSchedule`, `EngineState` | The walk's counters, the legal points, the slots and changes, the plain results | After the walk, the reset or the price that makes them | The last figures, or a count of 0. These never had a guard. |

1. Only the owner writes (rule 25).
2. The ready flag and the storage change together. Where the flag is cleared, the storage is erased, so a direct reader stops with an error. One exception: `EngineYear_Open` makes its storage before it sets the flag. If it fails between the two, the kernel stops, and no direct reader runs.
3. Once a year the kernel asks whether the facts, the policy and the state policy are ready. If not, it stops with "Rebuild projection inputs."
4. In a plain quote every slot has no slope and no curvature, and no slot is written again.
5. Code outside the yearly loop uses the guarded procedures, such as `EngineQuote_Fact`. Four procedures also read directly, after a check of their own or of their caller: `EngineKernel_NoPairCuts`, `EngineLedger_PolicyRow`, `EngineLedger_PathInputs` and `SurchargeReturn`.

`tests/test_engine_storage.py` and the lint hold these rules. `tests/conversion_state.py` accepts a direct read in the conversion code only from a module that it reviews.

### Rule 21 headers

Every `Sub`, `Function` and `Property` of the engine and harness modules is directly preceded by a comment block:

- one or more plain lines that say what it does;
- one `Rule:` line: the rule it applies, in plain words;
- one `Source:` line: one or more sources, separated by commas:
  - `law:<id>`, an id in `tests/reference/law.json`;
  - `table:<id>`, a source block of **Tax_Tables**;
  - `record:<anchor>`, a heading of this record;
  - `doc:<path>#<anchor>`, a heading in a file under `docs/`;
- for a step, one `Python:` line: the function or method it follows, as `module:qualname` (for example `risk_engine.tax:TaxTables.for_year`). `contracts/engine_steps.json` lists the steps.

A plain URL is not a source. A law rule cites at least one `law:` or `table:` item. The text is ASCII. For example:

```vba
' Every plan year's facts at full precision, from the loaded plan and its law cells.
' Rule: both engines build the same facts by the same arithmetic, in the same order.
' Source: record:parity-contract
' Python: risk_engine.facts:plan_facts
Public Sub EngineFacts_Build(ByVal onSamples As Boolean)
```

The lint finds a procedure whose line directly before it is not a comment-only line with text. A bare `'` line, code with a comment after it and a blank line each count as no header. It does not read the fields. Two tests do:

- `test_vba_declarations` requires one `Rule:` line and one `Source:` line, and each source must resolve. A header whose first line is a field or is empty does not pass. One limit: the kept Excel receipt holds the text of `ParityCodec` ([Excel digits](../development/excel-digits.md)), so a changed comment there makes the receipt stale.
- `test_engine_step_names` compares each step with the register and imports each Python name. Some headers name `native_bootstrap` or `native_random`, which were removed. `tests/cutover/generator_headers.py` gives the function that replaced each.

What only a person can check:

- Whether the text is true of its procedure, and whether a law rule cites the law. The lint's list of rules left to review does not name rule 21.

All seven source blocks have a rule, so any `table:` id can be cited: `rmd_start_age`, `uniform_lifetime`, `medicare_surcharge`, `contribution_limits`, `social_security_claim_factors`, `earnings_test_exempt` and `senior_deduction`.

- Counts: the 42 linted modules hold 1020 procedures: 1020 have a `Rule:` line, 1020 a `Source:` line and 322 a `Python:` line. 322 are registered steps.

## How the VBA engine is checked (decision A9)

| Where | What runs | When |
| --- | --- | --- |
| Headless LibreOffice | VBA against Python on one computer | Each pull request that can change it. [Pull requests and CI](../maintain/ci.md) |
| Headless LibreOffice | The 62 jobs of the nightly parity | On a schedule, and before a release. [Nightly parity](../maintain/ci.md#nightly-parity) |
| Excel for Mac | Overflow, speed, reading and writing sheets, run states and the shipped workbook | When a change needs it, and for each release. [Check in Excel](../maintain/check-in-excel.md) |

Local Linux checks use native ARM64. Hosted checks run on x86-64. No result of the v1.7 model was recorded on x86-64, so no comparison with it exists there.

### How it runs

`tests/engine_parity.py` installs the modules as the Basic library of a new, temporary profile and starts them with a `macro:///` address. A compile error stops Basic before any handler runs, so the macro first writes a start file. If no start file appears in time, or the run passes its limit, the runner stops the process tree and the test fails.

### Harness results

- Every number crosses by the [exact transport](#parity-contract), in both directions. A test sends 10,000 doubles and requires each line back unchanged.
- Infinity and NaN are refused on both sides.
- A run that compares no value is not a pass.
- A manifest whose field list differs is refused before any value is written.
- In Excel for Mac, `Line Input` ends a piece at LF and keeps a CR before it. The reader splits at LF and drops that CR. A line that ends with CR alone is not split.

### Facts results (K-3)

The facts of 71 fictional households are equal in both engines. `tests/test_engine_facts_export.py` holds the counts. The rules that both engines share:

- A rate step is a rate less the one below it, always in that order.
- Both engines refuse the same entries. The kernel turns no number into text, so VBA can use a more general message.
- An error in one household is reported by name, and the others are still compared.
- `GAPS` in `tests/engine_facts_mutants.py` names the planted errors that no household catches.

### Confirmed payroll results (K-3p)

An optional `Payroll` block gives one row for each confirmed working year, in whole cents. Only tests fill it. The workbook has no payroll entry.

- Each year is used once, in order, and for one state.
- A wage is matched in cents, half up on its shortest decimal text. VBA compares the double with the half-cent bounds.
- A blank is not 0 cents. An amount that is not whole cents below $`10^{15}`$ is refused.

### What LibreOffice cannot show

| Topic | Difference |
| --- | --- |
| Overflow | A `Long` product becomes a `Double`. Excel raises error 6 |
| Protected sheets | A macro can write to a protected sheet |
| Settings | Calculation mode, events, screen updating, the status bar and the cancel key are not compared |
| `Range.Value2` | It can change a number next to a whole number |
| Speed | Excel runs the kernel 22 to 28 times faster |
| Calculation errors | An entry that holds an error is read as a number |

LibreOffice is stricter in two ways: it folds constants to 16 digits and raises Overflow on infinity. Port rules 10 and 12 allow for both.

### S4 Generator

The generator is `xoshiro128**` 1.1. Word $`j`$ (1 to 4) of trial $`t`$ starts from the MurmurHash3 finalizer of

$`\bigl(\text{seed}+(4(t-1)+j)\cdot\texttt{0x9E3779B9}\bigr)\bmod 2^{32}`$

Each output becomes $`U=(\text{output}+0.5)/2^{32}`$. Two uniforms give two normal draws by the Box–Muller method:

$`z_1=\sqrt{-2\ln U_1}\,\cos(2\pi U_2)\qquad z_2=\sqrt{-2\ln U_1}\,\sin(2\pi U_2)`$

- A year uses six words: five draws for funds 1 to 5 and one for inflation.
- Funds 6 to 10 use a second stream with the counters $`4(t+999)+j`$. A plan of five funds or fewer never uses it.
- A pair uses one stream for its fixed and its flexible trial.
- Only random paths use the generator. Stress paths do not.

### Market run times in Excel for Mac

Each time is one whole run of 1,000 pairs and 33 stresses in the full workbook. The runs were made on December 26, 2026 on an Apple M5 Pro with 24 GB of memory, in Excel for Mac 16.118.1 (build 26121929), when a plan held five asset classes in place of funds.

| Case | Limit | Time |
| --- | ---: | ---: |
| Texas Single | 35 s | 26.2, 26.2, 26.3 and 26.6 s |
| Texas Joint | 120 s | 26.8 s |
| Florida Single | 120 s | 26.6 s |
| Florida Joint | 120 s | 27.0 s |
| Kansas Single | 120 s | 31.8, 31.9 and 32.0 s |
| Kansas Joint | 120 s | 33.9 s |
| Oregon Single | 120 s | 40.5 s |
| Oregon Joint | 120 s | 41.7 s |
| California Single | 120 s | 40.3 s |
| California Joint | 120 s | 40.7 s |
| Missouri Single | 120 s | 46.0 s |
| Missouri Joint | 120 s | 104.5 s |

The [guide](../risk-analysis.md#measured-runtime) gives the first time of each case in whole seconds. A busy Mac takes longer.

### Market run times with ten funds

These runs were made on December 31, 2026 on the same Mac, with ten funds.

| Plan | Times | Limit | Result |
| --- | ---: | ---: | --- |
| Texas Single | 28.6 and 29.4 s | 35 s | Met |
| Missouri Joint | 102.4, 107.8, 108.1 and 113.4 s | 120 s | Met |

All 2,033 paths of one Texas and one Missouri plan equal Python's.

## The CP4 gate record

v1.8.0 added entries, ledger columns and law figures to the workbook. `test_new_fields_inactive` compares these counts with the source.

| What | Count | Where it is listed |
| --- | --- | --- |
| Entries declared to the gate | 204 | `tests/cp4_declared_inputs.py`, `tests/cp4_declared_fields.py` |
| Staged inputs | 11 | `STAGED_INPUTS` |
| Staged ledger fields | 64 | `STAGED_FIELDS` and the `staged` map of `contracts/ledger_fields.json` |
| Law source blocks | 7 | `STAGED_BLOCKS` and `tools/law_sources.py` |
| Figures in the blocks | 98 | `tools/law_sources.py` |
| Figures that could not be confirmed | 0 | |
| VBA modules that differ from CP3 | 6 | `MODULES` |
| Formula cells | 15,367 | the authored workbook |
| Formula cells allowed in `build` | 15,367 | `tests/workbook_budget.json` |
| Sheet XML bytes allowed in `build` | 6,700,095 | `tests/workbook_budget.json` |
| Sheet XML bytes allowed in `engine_candidate` | 5,720,074 | `tests/workbook_budget.json` |

Both engines work out every rate step of the six bracket tables, so a blank or a text in one of those rates stops the plan, even where no rule reads the step. The start age of people born in 1959 is provisional: the proposed rule of July 19, 2024 gives age 73.

`tests/workbook_budget.json` sets the size limits. The budget test fails when a figure is above its limit or more than 2% below it. No test holds a time limit.

## Written rows close the display boundary

What a run reads and writes:

- **Entries.** The reader takes each named block once. A block that moved, changed its shape or holds a formula in an entry cell is refused.
- **Failure.** A failed read or a changed law cell retires the old plan, its facts and its results.
- **Funds.** A fund is one row of **Fund_List**. Its return is the entered return after its fee. A listed pair keeps its listed correlation, and a person's own fund takes the figures of the fund it follows. The listed figures are joined as text, seven funds to a cell, in the last hidden column of **Fund_List**. Both contexts hold those cells, so a change to any listed figure marks the results out of date.
- **Expenses.** One-time expenses are added in the order of entry within a year. A missing expense is not an entered 0.
- **State.** The plan uses the state rules that were compiled with the workbook. A changed version or table heading is refused.
- **Cells.** Each ledger cell is empty, a number or a known text code. A missing value stays blank and is never 0.
- **Numbers.** Negative zero is counted, named and written as 0. A subnormal or nonfinite number is refused with its address.
- **Years.** All tax rules are bound before the first year is priced, so a refusal there comes before any review.

### Inputs that v1.8.0 adds

Rows 143 to 153 of **Inputs** hold HSA coverage and shares, the spouse's benefit, the basis of each benefit, birth months and last year's wages.

- A blank stays blank. `input_order.OPTIONAL_BLANKS` lists the rows where a blank is allowed.
- A refusal names the cell on **Plan Inputs** that the person can change.
- A Single plan uses fixed values for the spouse rows. An edit there changes no figure but marks the results as out of date.
- The Plan block has 153 rows. A row outside it is refused.

### Law figures of the source blocks

Seven blocks of **Tax_Tables** hold 98 figures: contribution limits, Medicare surcharges, claim factors, the earnings test, the senior deduction, and the start ages and divisor of required withdrawals. `tools/law_sources.py` lists them.

- A figure is a number or a blank. Anything else stops the run and names the cell.
- A figure that a rule uses must be present and in range. A blank there is refused.
- Each figure is part of the context, so an edit marks the results as out of date.

### Product base transaction

The writer treats seven ledgers, the run details and the context as one transaction.

- Each output must stand on its own sheet, in this workbook, at its exact address. This is checked before the first write, before the context is stored and after calculation.
- A name must be a direct reference. A formula could move it during the write.
- The stored context is written last. The status must then show the expected state.
- A normal result clears the review year and rule. A review records the next decision and keeps the years before it.
- On a failure every range and the context are restored and read back.

### Binary word control on the Calc host

Excel reads the sign and exponent of a number with `LSet`. LibreOffice cannot compile that statement. The tests replace that one statement in a temporary copy, and refuse any other change. Each report owns its storage, because LibreOffice can clear an array that is used again. Product modules are never changed for LibreOffice.

### Recovery after a shorter projection

A shorter plan leaves rows that must become blank. After a run, and after a failed write, every cell is read back, the blank ones included.

### Host and recovery invariants

- The stored context names must be direct and in their place. Otherwise a failed write could look current.
- The message says whether the earlier results came back, and warns when they did not.
- Each negative zero that is written as zero is named with its address.

### Precision at Calculate

Excel can call two numbers equal that differ after the 15th digit. Each entry is therefore checked at every calculation: it must come back unchanged from text with 15 significant digits, or it is refused with its address. No calculated amount is checked this way.
