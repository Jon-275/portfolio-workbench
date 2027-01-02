# Check a change

**Goal:** evidence that a change does what it says and moves nothing else.

[Maintainer tasks](../../tests/README.md)

## Before you start

- [Set up a working copy](set-up.md) and create a branch in its own worktree.
- For a change to tax, funding, market risk or saved state, have the council review the design first. Put the states, the invariants and the verification criteria in the pull request.
- [Build the workbook](build.md) if the change reaches it.

## Steps

1. Find the change in the table below.
2. Write a test that fails without the change.
3. Make the change. A calculation rule changes in both engines: Python in `tools/risk_engine/` and VBA in `tools/vba/engine/`.
4. Run the tests of the row. For LibreOffice tests, set `ENGINE_PARITY_REQUIRE_CALC=1`, so that a missing host is a failure and not a skip.
5. Add a note in `changes/<slug>.<section>.md`. The sections are `breaking`, `added`, `changed`, `fixed` and `security`.

   ```sh
   devloop changelog check
   devloop doctor --check
   ```

6. Commit, then measure the change. The limit is 800 lines, and lines under `tests/` count half. Name the real base branch.

   ```sh
   devloop size --base origin/main
   ```

7. Open the pull request. List each check, its result and every check that did not run.
8. Wait for every reviewer on the latest commit. Answer each thread with `accepted:` or `rejected:` and the reason, then push once.

| Change | Tests without LibreOffice | In LibreOffice or Excel |
| --- | --- | --- |
| Guides | `test_docs_and_glossary`, `test_docs_guides`, `test_docs_worked_year`, `test_docs_figures` | None |
| Tax, benefit or contribution rule | [Policy movement chain](#change-a-calculation-rule), `test_audit_closure`, `test_reference_tables` | The VBA classes of the rule's `test_policy_*` module. A market run in Excel |
| Withdrawals or funding | `test_risk_funding_direct`, `test_engine_funding_years` | `engine_funding`, all seven parts |
| Market paths or ranking | `test_risk_market`, `test_engine_market_parity` | The market parts of `engine_base_calc`. A market run in Excel |
| VBA module | `tools/vba_lint.py`, `test_vba_lint`, `test_vba_declarations`, `test_engine_step_names`, `test_engine_packaging` | The comparison of that module in the [test reference](test-reference.md#the-vba-engine-against-python) |
| Entry, label or layout | `test_plan_inputs_layout`, `test_ordered_inputs`, `test_report_structure`, `test_cp6_scope` | `tests/ordered_inputs_acceptance.py`. A look in Excel |
| Report formula | `test_cutover_phase_6`, `test_cutover_phase_7`, `test_workbook_budget` | `test_engine_cutover` |
| Ledger column or facts field | [Generated files](#change-a-generated-file) | `test_engine_facts_export` |
| Fund list | [Update the fund data](fund-data.md) | `test_fund_parity`, `test_fund_plan` |
| Hosted checks | `test_workbook_ci_scope`, `test_engine_ci_wiring`, `test_ci_results_local` | None |

Run one or more modules like this:

```sh
python -m unittest test_docs_and_glossary test_workbook_ci_scope
ENGINE_PARITY_REQUIRE_CALC=1 python -m unittest test_fund_parity test_fund_plan
```

## What you should see

Every test of the row passes. The pull request names the skipped tests and their count. A change meant to move no figure moves none.

## If it differs

| Finding | What to do |
| --- | --- |
| A plan moves that you did not expect | Stop. Find the cause before you record the movement |
| VBA and Python differ | The report names the plan, year and field. Compare that rule in both engines |
| A test is skipped | Read its reason. Install what it needs, or name it in the pull request |
| A count of tests differs | Record the added or removed tests in `tests/cutover/dispositions.py` |
| The change is over 800 lines and cannot be split | Say why in the pull request and use the label `large-pr-approved` |

## Next

[Check in Excel for Mac](check-in-excel.md) if the workbook changed. [Hosted checks](ci.md) explains what runs on the pull request.

## Before a merge into an integration branch

Hosted checks on an `integration/<version>` branch leave out `engine_funding` and `engine_base_calc`. Run every part of both on your computer first. The commands of each part are in [the workflow](../../.github/workflows/workbook-checks.yml). Run the parts one at a time and report the number that passed and the number that were skipped.

Merge with a merge commit. For a stack of pull requests, move the next one to its new base before you delete the merged branch. Otherwise GitHub closes it.

## Change a calculation rule

Recorded plans show what a rule moves. The rule's author writes down the expected movement before the engine can report it.

```mermaid
flowchart TD
  A["Write the plans, years and figures you expect"] --> B["Change both engines and commit"]
  B --> C["Print what moved"]
  C --> D{"Is every movement expected?"}
  D -- No --> B
  D -- Yes --> E["Compare each year with the independent reference"]
  E --> F["Record the movement"]
```

1. In the rule's test module, type the plans that move, the first year, the cause and the figures of that year.
2. Change the rule in Python and VBA, and commit it.
3. Print the movement. Replace `cp5-m1` with the name of your task.

   ```sh
   python tests/policy_moves.py --show cp5-m1
   ```

4. Compare every year of a moved plan with `tests/reference/`, which prices the law without the engine.
5. Add the task to `UNITS` in `tests/policy_moves.py`, record its movement with `--write` and commit the file. A record is never written over. Name the task's chain test in `ENGINE` in `tests/cutover/audit_chain.py`, and its new tests in a `TaskCount` in `tests/cutover/dispositions.py`.
6. Write the final record again and name what moved in the pull request. Write it on the machine that wrote the other records: the first command prints `True` there. On another machine, stop, because the script refuses to write. It also stops if the old file is still there.

   ```sh
   python -c "import policy_moves; print(policy_moves.by_hex_here())"
   rm tests/golden/policy_final/record.json.gz
   python tests/test_audit_closure.py --write
   python -m unittest test_audit_closure test_policy_m1
   ```

7. Print the figures of the [worked year](../model-methods.md#one-year-step-by-step) and correct any that moved, in the guide and in `tests/worked_year.json`.

   ```sh
   python tests/test_docs_worked_year.py --print
   ```

The reference and the engine must not share a source. Read each figure in the published law, not in another file of this repository.

## Change a generated file

| After a change to | Run |
| --- | --- |
| `contracts/ledger_fields.json` | `python tools/ledger_fields.py`, then `python tests/report_tables.py` |
| `contracts/engine_facts.json` | `python tools/engine_fields.py`, then `python tests/parity_fields.py --write` |
| A VBA procedure or its header | `python tests/test_vba_declarations.py --write` |
| `devloop.toml` or a skill | `devloop sync` |

Check that the committed files are current:

```sh
python tools/ledger_fields.py --check
python tools/engine_fields.py --check
python tools/vba_lint.py
```
