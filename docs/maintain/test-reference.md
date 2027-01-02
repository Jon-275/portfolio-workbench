# Test reference

What each group of tests compares, where the recorded results are, and what no test shows. To choose tests for a change, see [check a change](check-a-change.md).

[Maintainer tasks](../../tests/README.md)

The first lines of each test module say what it holds. The [v1.8.0 guide](https://github.com/Jon-275/portfolio-workbench/blob/v1.8.0/tests/README.md) keeps the history of each record and its measured times.

## How results are compared

| Comparison | Rule |
| --- | --- |
| VBA with Python, on one computer | Every number is equal to its last bit, negative zero included |
| Python with a recorded result, on the kind of computer that recorded it | Equal to the last bit |
| Python with a recorded result, elsewhere | Equal to the cent, or skipped by name with the count |
| A state's yearly figures with the v1.7.0 baseline | Within the greater of $0.0000001 and 8 units in the last place |
| The engine with the law | `tests/reference/` prices the plan from the law and never imports the engine |

## Settings

| Setting | Effect |
| --- | --- |
| `RISK_FRESH_WORKBOOK` | The fresh build that later checks read |
| `RISK_FRESH_RUN` | A completed market run of that build |
| `ENGINE_CANDIDATE` | An engine candidate from elsewhere. Its source hash must match |
| `ENGINE_PARITY_REQUIRE_CALC=1` | A missing LibreOffice is a failure, not a skip |
| `AUDIT_REQUIRE_CALC=1` | The same, for the audit replay |
| `RISK_ALL_STAGES=1` | Every stage of the recorded movements is measured again, as in release qualification |
| `ENGINE_FUNDING_SEED_SHARD=1/4` | One of four parts of the 10,000 generated funding cases |
| `ENGINE_FACTS_ALL_MUTANTS`, `ENGINE_QUOTE_MUTANTS`, `ENGINE_POLICY_MUTANTS`, `ENGINE_MARKET_MUTANTS` | Every planted error of that part is run |
| `ENGINE_FACTS_WORKERS` | Two to four Calc processes for the facts errors. Reserve them first |
| `SHARED_STATE_BASELINE_WORKERS` | More than one Calc process for the six-state baseline |

## Recorded results

Nobody edits a recorded result by hand, and no writer replaces an existing file.

| Record | What it holds | Checked by |
| --- | --- | --- |
| `tests/golden/policy_final` | The results of the present rules for the recorded plans and market paths | `test_audit_closure` |
| `tests/golden/policy_moves` | What each rule change moved, one file for each | `test_policy_*` |
| `tests/golden/python_v170` | 52 fictional households in v1.7.0 | `test_python_baseline` |
| `tests/golden/older_layout_v170` | Three plans on older layouts | `test_risk_older_layout` |
| `tests/golden/python_s1b` to `python_ls` | The engine after each stage of v1.8.0 | `test_risk_*_record` |
| `tests/golden/precision_moves` | What each stage moved | `test_risk_precision_moves` |
| `tests/golden/shared_state_v170` | Yearly figures of the six states, Single and Joint | `test_shared_state_baseline` |
| `tests/golden/price_routes_v170.json` | Six price paths for each of the 52 households | `test_risk_price_routes` |
| `tests/golden/market_draws_v170.json` | Random words and normal draws | `test_risk_market_draws` |
| `tests/audit/v170_cases.json` | The 190 checks and 23 cases of the July 2026 audit | `test_audit_closure`, `test_audit_cases` |
| `tests/engine_expected_moves` | Report cells that differ from v1.7.0 on purpose | `test_engine_written_view` |
| `tests/reference/law.json` | Law figures with their source, date and quote | `test_reference_tables` |

No build can record the six-state baseline again, because the formula model that produced it is gone.

The published v1.7.0 workbook comes from local Git history. `tests/prepare_history.py` fetches that one commit when a shallow clone lacks it.

## Guards on the source

| Guard | Rule |
| --- | --- |
| `test_risk_ledger_fields` | Code names a ledger field through `contracts/ledger_fields.json`. The count of typed sheet coordinates may fall and may not rise |
| `test_risk_no_calculated_reads` | The Python engine prices a plan from its entries, not from a calculated cell |
| `test_risk_cp2_interfaces` | The names and signatures that VBA copies do not change unnoticed |
| `test_cutover_phase_6` | No formula is over 800 characters, and each helper cell is read once |
| `test_cutover_phase_7` | No `IFERROR` shows an error as a result |
| `test_cell_numbers` | No writer stores negative zero or a number too small for a cell |
| `test_cp6_scope` | Each cell, format and VBA module that changed since the last rule change is named |

## The VBA rules

`tools/vba_lint.py` reads the VBA text. It needs neither Excel nor LibreOffice, and a comment cannot hide a finding. What it leaves out is counted:

- **Left to review: 13 rules** (2, 3, 5, 8, 9, 10, 12, 13, 14, 16, 17, 19, 23). `--review-sites` lists each place: 785 sites in the 42 modules today (685 in the thirty-three engine modules, 100 in the nine harness modules).
- **Not in that list: the header fields of rule 21.** `test_vba_declarations` checks the `Rule:` and `Source:` lines, and `test_engine_step_names` checks the `Python:` line. [Rule 21 headers](../decisions/engine-architecture.md#rule-21-headers)
- **Not written: 0 modules.** All thirty-three engine modules and all nine harness modules have a file.

## The VBA engine against Python

`tests/engine_parity.py` runs the VBA modules in headless LibreOffice. Each number crosses as four integers, so no decimal text is rounded.

| Module | What it compares | Needs |
| --- | --- | --- |
| `test_engine_parity` | The transport itself: exact numbers, line ends, refusals and a run that hangs | Python; Calc for part |
| `test_engine_facts_export` | The yearly facts of 71 households: 748,374 values and 86 refused entries (4 tests in Calc; 35 tests that need no Calc) | Python; Calc for 4 |
| `test_engine_payroll_facts` | Confirmed payroll, in whole cents | Python; Calc for 2 |
| `test_engine_quote_parity` | The tax and credit quote for a withdrawal | Python; Calc for 3 |
| `test_engine_state_policy` | Each state's tables and rules for a year | Python; Calc for 2 |
| `test_engine_funding_parity`, `test_engine_funding_years` | The withdrawal search and the funding year | Python; Calc for part |
| `test_engine_opening`, `test_continuous_years` | The opening of a year, and years in sequence | Python and Calc |
| `test_engine_kernel_parity` | A complete plan, its audit and a run that stops for review | Python and Calc |
| `test_engine_ledger_parity`, `test_engine_base_plan_parity` | Every cell a plan writes | Python and Calc |
| `test_engine_conversion_parity`, `test_conversion_matrix` | Roth conversions | Python and Calc |
| `test_engine_market_parity`, `test_market_path_run` | Random draws, returns and market paths | Python; Calc for part |
| `test_social_security`, `test_risk_senior_deduction` | Benefits, the earnings test and the deduction for people aged 65 or over | Python; Calc for part |
| `test_fund_parity`, `test_fund_plan`, `test_fund_width` | Fund choices, mixes and up to ten funds | Python and Calc |
| `test_treasury_state_tax` | State tax without Treasury interest | Python and Calc |
| `test_excel_digits`, `test_excel_digits_mac`, `test_excel_digits_record` | What a cell keeps of a number, and the record of it | Python; Calc for 2 |

Planted errors show that a comparison can fail. Each one names the test that must catch it: `tests/mutants_cp5.json` for the rules, `tests/engine_facts_mutants.py` for facts and `tests/engine_quote_mutants.py` for quotes.

## Run states

A result is `none`, `current`, `stale`, `review` or `invalid`. The plan and the market results each have a state. `tests/engine_state_cases.py` holds 18 cases, and [the engine record](../decisions/engine-architecture.md#run-states-and-invariants) holds their invariants.

| Module | What it shows | Needs |
| --- | --- | --- |
| `test_engine_skeleton` | Only the writer changes a sheet, and only a completed run sets `current` | Python |
| `test_engine_state_calc` | The 18 cases | Calc |
| `test_engine_status_formulas` | The status formulas | Calc |
| `test_engine_context`, `test_plan_guards` | Every entry an engine reads is part of the saved assumptions | Python |
| `test_public_freshness` | No old number looks current | Python; the walk needs Calc |

## The Excel drivers, without Excel

| Module | What it shows | Needs |
| --- | --- | --- |
| `test_engine_state_mac` | The driver sends each step in order and always closes its workbook | Python |
| `test_engine_facts_mac` | The facts receipt is refused for another commit, host or value (17 tests that need no Calc; 2 in Calc) | Python; Calc for 2 |
| `test_engine_funding_mac`, `test_engine_market_mac` | The same for funding and market receipts | Python; Calc for 1 each |
| `test_native_*` | The other drivers and their receipts | Python |

## The workbook and its report

| Module | What it shows |
| --- | --- |
| `test_engine_cutover` | The first open equals Python, and the tests of earlier units are all accounted for |
| `test_ordered_inputs`, `test_plan_inputs_layout` | Each entry has one row, one unit and one rule |
| `test_sheet_layers`, `test_tab_cleanup` | The order, color and links of the sheets |
| `test_report_structure`, `test_summary_assumptions` | The report's pages and what they say about a result |
| `test_engine_release_laws` | The survivor's shares and the Marketplace guideline |
| `test_shared_state_baseline` | The six states against the v1.7.0 figures |
| `test_docs_guides`, `test_docs_figures`, `test_docs_worked_year` | The guides show the workbook's own labels, messages and figures |
| `test_product_name`, `test_product_version` | One name and one version everywhere |

`test_engine_release_laws` compares the survivor's shares (20 figures, exactly) and the Marketplace guideline (149 figures, within 0.0000001).

## What no test shows

- **Excel for Windows** has not been run.
- **Sixteen run states** need a person, such as a real click on **Cancel**. `UNTESTED` in `tests/engine_state_cases.py` names each one, and the Excel receipt carries the list.
- **The v1.7.0 audit replay** covers 167 of the 190 checks from recorded values. The other 23 are Summary cells, which the recorded ledgers do not hold.
- **Report values of the twelve state plans.** No test calculates Annual Detail, Report_Data, Planning Metrics, Asset_Allocation, Income_Targeting and Summary for those plans and compares every value. The example plan is compared in full.
- **Retired tests.** `tests/cutover/dispositions.py` names each test that was removed, the reason and the test that holds its rule now, or says that none does. `NOT_HELD` names two commands that nothing replaces.
- **Reference tables without a second source.** `tests/reference/law.json` marks each figure that was confirmed indirectly or is provisional.
- **A whole-tree comparison** of every check before and after the move to the VBA engine was not made. The counts in `dispositions.py` are the record.
