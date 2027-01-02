"""Keep every original test and script visible as the workbook switches to the engine."""
from __future__ import annotations

import re
from typing import NamedTuple

FIRST_SALE = 'test_risk_reconcile_first_sale.ShippedExampleTests.'
WALK = 'test_risk_reconcile_walk_undone.'
SHOWN = 'test_risk_reconcile_shown_run.'
MATRIX = 'test_risk_shared_state_matrix_inputs.MatchedMatrixInputsTests.'
FILING = 'test_native_filing_bootstrap.FilingBootstrapTest.test_'
# Unit K9-4: tests that kept their subject and lost the part that named the old runner or the trial sheets,
# and three tests of living code that moved out of a module deleted with the old runner. Each is (old, new, why).
TRIAL_MODEL_MOVES = (
    ('test_engine_packaging.EnginePackagingTests.'
     'test_an_engine_module_cannot_take_the_name_of_the_runner_or_of_a_document_module',
     'test_engine_packaging.EnginePackagingTests.test_an_engine_module_cannot_take_the_name_of_a_document_module',
     'There is no old runner whose name could be taken; the document module case is unchanged.'),
    ('test_engine_skeleton.FixtureWorkbook.test_the_fixture_holds_the_runner_and_the_six_engine_modules',
     'test_engine_skeleton.FixtureWorkbook.test_the_fixture_holds_the_engine_modules_and_no_other',
     'The fixture is packaged from the engine modules alone.'),
    ('test_engine_skeleton.Sources.test_the_lint_finds_nothing_alone_or_beside_the_old_runner',
     'test_engine_skeleton.Sources.test_the_lint_finds_nothing_alone_or_with_the_harness',
     'The same lint of the engine sources, without the old runner beside them.'),
    ('test_native_state_filing_authoring.StateFilingAuthoringTests.'
     'test_combined_preview_keeps_live_trials_but_blocks_saved_market_results',
     'test_native_state_filing_authoring.StateFilingAuthoringTests.test_combined_preview_blocks_saved_market_results',
     'The preview has no live trial; the saved results are still blocked.'),
    ('test_report_structure.ReportStructureTests.test_live_and_saved_trial_columns_share_display_units',
     'test_report_structure.ReportStructureTests.test_saved_trial_columns_keep_their_display_units',
     'Row 7, the live trial, has no cell to compare a column with. The eleven saved columns are held to the '
     'number formats those cells had, written in the test.'),
    ('test_retired_sheet_readers.CandidateRulesTest.test_build_refuses_a_candidate_inside_the_repository',
     'test_retired_sheet_readers.CandidateRulesTest.test_the_candidate_is_built_only_under_the_ignored_cache',
     'The build script takes no candidate option; the fixture still writes only under the ignored cache.'),
    ('test_risk_mfs_macro_admission.DiagnosticAdmissionTest.'
     'test_rejects_each_reserved_sheet_or_the_marker_in_all_modes',
     'test_risk_mfs_macro_admission.DiagnosticAdmissionTest.test_rejects_each_reserved_sheet_or_the_marker',
     'The packager has one mode, the engine package, and refuses the same sheets and marker.'),
    ('test_risk_workbook_policy_authoring.WorkbookPolicyAuthoringTests.'
     'test_native_context_binds_state_and_trial_links',
     'test_risk_workbook_policy_authoring.WorkbookPolicyAuthoringTests.test_native_context_binds_the_state',
     'The context still binds the state; there is no Trial_Inputs link to bind.'),
    ('test_vba_lint.RepositorySourceTests.test_the_old_runner_is_excluded_and_its_findings_are_counted',
     'test_vba_lint.RepositorySourceTests.test_no_module_is_excluded_from_the_lint',
     'The one excluded module is deleted, so the lint excludes none.'),
    ('test_native_table_state_runner.PythonReaderStateTests.test_engine_prices_every_table_state',
     'test_state_tax_table.StateTaxTablePlanTests.test_engine_prices_every_table_state',
     'Unchanged: it never read the old runner, and moved out of the module deleted with it.'),
    ('test_native_table_state_runner.StateColumnHeaderTests.test_release_plan_state_tax_headers_are_state_neutral',
     'test_state_tax_table.StateTaxTablePlanTests.test_plan_state_tax_headers_are_state_neutral',
     'It reads the plan the one build route authors and holds the two headers on Projection. The same two '
     'headers on Trial_Projection (AS4 and AT4) are no longer checked: that sheet is gone.'),
    ('test_runner_source_bank.RunnerSourceBankTests.test_later_years_share_only_the_opening_links',
     'test_risk_state_quote_contract.LocalSourceTests.test_later_years_share_only_the_opening_links',
     'The links of the base solver sheet, which stays, with Inputs as the example sheet. The refresh '
     'schedule the old runner derived from them (formula_sources.source_bank) is deleted and not asserted.'),
)
# Unit K9-5: tests that moved out of a module deleted with the formula model, unchanged.
FORMULA_MODEL_MOVES = (
    ('test_nightly_parity_workflow.Registry.test_all_sixteen_suites_are_runnable_and_listed',
     'test_nightly_parity_workflow.Registry.test_all_fifteen_suites_are_runnable_and_listed',
     'Renamed for its count: the nightly registry has 15 suites and 62 jobs without report-equivalence.'),
    ('test_state_rules_equivalence.StateRulesLiteralTests.test_structural_rules_hold_in_every_column',
     'test_state_tax_table.StateTaxTableValueTests.test_structural_rules_hold_in_every_column',
     'Unchanged: it reads the rows of the shared state tax table, which the build still writes, and never read '
     'the formula rules the rest of its module checked.'),
    ('test_risk_california_credit_steps_calc.CaliforniaCreditStepCalcTests.'
     'test_the_credit_falls_by_six_per_exemption_at_each_step',
     'test_risk_state_quote.CaliforniaCreditStepTests.test_the_credit_falls_by_six_per_exemption_at_each_step',
     'Unchanged: it prices the credit steps in Python and never read the recalculated formula of its module.'),
)
MOVES = {
    FILING + 'default_command_remains_on_the_release_bootstrap': (
        FILING + 'default_command_uses_current_engine_fixture',
        'The default filing input now uses the freshly built engine example.'),
    FILING + 'each_base_field_of_the_filing_receipt_is_its_own_reconcile_figure': (
        FILING + 'exact_base_cells',
        'Compare the literal type and exact value in place of the retired reconciliation summary.'),
    FILING + 'the_comparator_writes_the_base_fields_of_the_reconciliation_it_ran': (
        'test_engine_cutover.Cutover.test_shipped_values_equal_python',
        'Read every published position against the full Python written view from the same inputs.'),
    FIRST_SALE + 'test_the_risk_report_states_the_reconciliation_as_the_run_does': (
        FIRST_SALE + 'test_the_risk_report_states_the_engine_run',
        'The report identifies the engine and input digest used for the base plan.'),
    # Unit K-5g: reconcile holds saved rows to the run shown, and the cent rule is a test-side oracle. Each test
    # of the walk-undone module has one successor in the module that replaces it.
    **{WALK + old: (SHOWN + new, reason) for old, new, reason in (
        ('RecordedHouseholdTests.test_every_household_reconciles_and_the_walk_s_moves_are_counted_and_named',
         'RecordedHouseholdTests.test_every_household_reconciles_under_the_cent_rule_and_the_walk_s_moves_are_counted',
         'The 52 households reconcile inside cent_run(); the walk\'s moves are counted beside it, test-side.'),
        ('RecordedHouseholdTests.test_the_old_rule_refused_exactly_six_households',
         'RecordedHouseholdTests.test_formula_rows_held_to_the_walk_are_refused_for_exactly_six_households',
         'The same six households and counts, now through reconcile with no cent rule.'),
        ('RecordedHouseholdTests.test_the_first_shortfall_ages_are_named_where_the_walk_moves_them',
         'RecordedHouseholdTests.test_the_first_shortfall_ages_are_named_where_they_differ',
         'Two ages differ under the cent rule; the two the walk moves are counted beside them.'),
        ('RecordedHouseholdTests.test_the_run_under_the_workbook_s_rule_is_the_stage_s3_record_by_hex',
         'RecordedHouseholdTests.test_the_run_under_the_workbook_s_rule_is_the_stage_s3_record_by_hex',
         'The moved search and cent_run() against the same frozen record.'),
        ('RefusalTests.test_a_workbook_that_differs_from_the_walk_undone_is_refused_whatever_the_walk_shows',
         'RefusalTests.test_a_workbook_that_differs_from_the_run_in_a_held_year_is_refused_naming_the_cell',
         'One run is held and shown; a held cell beyond the tolerance is refused by name.'),
        ('RefusalTests.test_a_recorded_plan_with_one_prefix_cell_moved_is_refused_naming_the_cell',
         'RefusalTests.test_a_recorded_plan_with_one_prefix_cell_moved_is_refused_naming_the_cell',
         'The same plan and cell, reconciled inside cent_run().'),
        ('RefusalTests.test_a_workbook_that_asked_whole_dollars_is_refused',
         'RecordedHouseholdTests.test_rows_the_walk_wrote_reconcile_with_no_difference_in_every_household',
         'Inverted on purpose: rows the walk wrote now reconcile with no difference in all 52 households.'),
        ('RefusalTests.test_a_run_that_is_not_the_plan_s_own_is_refused',
         'RefusalTests.test_a_run_that_is_not_the_plan_s_own_is_refused',
         'The same refusals, with a cent run reconciled outside its block added.'),
        ('RefusalTests.test_inside_a_stage_engine_the_run_is_the_cent_run_and_no_walk_value_moves',
         'RefusalTests.test_inside_a_stage_engine_formula_rows_reconcile_to_that_engine_s_run',
         'The same three stage engines and plans; the receipt has no walk count to be zero.'),
        ('EndedRuleTests.test_each_way_the_rule_can_end_names_the_year_and_the_rule_s_own_reason',
         'EndedRuleTests.test_each_way_the_rule_can_end_names_the_year_and_the_rule_s_own_reason',
         'The same five ends, reported by run() and refused by cent_run().'),
        ('EndedRuleTests.test_no_report_is_made_when_the_rule_ends_in_a_held_year',
         'EndedRuleTests.test_the_block_refuses_a_rule_that_ends_in_a_held_year',
         'An ended cent rule is refused by the cent_run() block, naming the year.'),
        ('EndedRuleTests.test_a_rule_that_ends_at_or_after_the_first_yielding_sale_is_counted_not_refused',
         'EndedRuleTests.test_a_rule_that_ends_at_or_after_the_first_yielding_sale_is_refused_too',
         'cent_run() refuses every ended rule; the counted case is retired by ruling.'),
        ('EndedRuleTests.test_the_three_plans_at_the_money_cap_whose_cent_run_ends_are_pinned',
         'EndedRuleTests.test_the_three_plans_at_the_money_cap_whose_cent_run_ends_are_pinned',
         'The same three rows and years, with the block\'s refusal pinned beside them.'),
        ('LineTests.test_both_forms_of_the_walk_clause_word_for_word',
         'ReceiptTests.test_the_line_word_for_word',
         'The line has no walk clause; the whole line is pinned for four plans.'),
        ('LineTests.test_the_receipt_holds_numbers_text_and_none_only',
         'ReceiptTests.test_the_receipt_holds_numbers_text_and_none_only',
         'The same check on the 19-key receipt.'),
        ('LineTests.test_the_shown_against_workbook_count_is_kept',
         'ReceiptTests.test_the_shown_against_workbook_count_is_kept',
         'The 614 and 551 counts, each from its own run; the 335 counted test-side.'),
        ('ShownResultsTests.test_the_cent_search_runs_once_per_reconciliation_whatever_the_trial_count',
         'ShownResultsTests.test_reconcile_and_the_report_run_no_cent_search',
         'The report and reconcile run no cent search; the test-side control asks 60 requests.'),
        ('ShownResultsTests.test_the_rule_is_set_on_a_copy_and_the_model_runs_the_same_before_and_after',
         'ShownResultsTests.test_reconcile_does_not_change_the_model_and_the_block_restores_the_walk',
         'The model is unchanged by reconcile, and cent_run() leaves the walk in place.'),
        ('ShownResultsTests.test_a_rule_left_on_the_model_would_be_seen',
         'ShownResultsTests.test_a_rule_left_in_place_would_be_seen',
         'A rule left in place moves the next run and cent_run() refuses to start over it.'),
        ('ShownResultsTests.test_the_report_s_figures_do_not_depend_on_the_cent_run',
         'ShownResultsTests.test_the_report_s_figures_do_not_depend_on_the_cent_run',
         'The same figures with every entry to the cent rule refused.'),
        ('OnlyCallerTests.test_only_reconcile_imports_the_transitional_module',
         'IsolationTests.test_tools_import_nothing_from_the_moved_module',
         'No importer is left under tools.'),
        ('OnlyCallerTests.test_the_search_s_names_live_in_the_transitional_module_alone',
         'IsolationTests.test_the_search_s_names_live_in_the_test_side_module_alone',
         'The same names, now in the test-side module and in no tools file.'),
        ('OnlyCallerTests.test_what_k5_deletes_outside_the_module_has_no_other_reader',
         'IsolationTests.test_what_k5g_deleted_has_no_reader_left_and_the_seam_that_stays_is_named',
         'The delete list is carried out; RequestRuleEnded stays and is named.'),
        ('HolderCensusTests.test_every_holder_is_listed_and_names_its_route_to_the_cent_run',
         'HolderCensusTests.test_every_holder_is_listed_and_names_its_route',
         'The same census, with the holders that reconcile to the run shown named.'),
    )},
    MATRIX + 'test_the_walk_count_is_optional_until_cp3_and_a_receipt_without_it_is_named': (
        MATRIX + 'test_no_receipt_carries_a_walk_count',
        'The walk count left the receipt with the reconcile key that fed it.'),
    **{old: (new, reason) for old, new, reason in TRIAL_MODEL_MOVES},
    **{old: (new, reason) for old, new, reason in FORMULA_MODEL_MOVES},
}


def build_modes(source: str) -> list[str]:
    """Take only the options accepted by the public shell dispatcher, excluding private audit labels.

    Since cutover unit K9-4 the script has one route and no dispatcher: it refuses any call but a template
    and a destination, and then it has no mode.
    """
    branches = re.findall(r'^\s*([\w|-]+)\)\s+candidate_mode=\$1;\s*shift\s*;;', source, re.M)
    if not branches and 'candidate_mode' not in source and re.search(r'^if \[\[ \$# -ne 2 \]\]; then$', source, re.M):
        return []
    if len(branches) != 1:
        raise ValueError('Cannot identify the public build dispatcher')
    flags = branches[0].split('|')
    if len(flags) != len(set(flags)) or any(not re.fullmatch('--[a-z-]+-candidate', f) for f in flags):
        raise ValueError('Unexpected or duplicate build mode')
    return flags


def transition(original: set[str], current: set[str]) -> dict:
    """Compare discovered IDs. Changed implementations still need their own numerical evidence.

    A test that is gone is one that moved (``MOVES``) or one that retired with the trial model
    (``TRIAL_MODEL_TESTS``), with the formula model (``FORMULA_MODEL_TESTS``), at the closeout
    (``CLOSEOUT_TESTS``) or with a later task (its record in ``LATER_COUNTS``); any other is refused.
    A test that moved and whose new home retired in a later unit is retired, with both reasons.
    """
    rows = {}
    retired = {test: row for row in (*TRIAL_MODEL_TESTS, *FORMULA_MODEL_TESTS, *CLOSEOUT_TESTS,
                                         *(row for record in LATER_COUNTS for row in record.retired))
               for test in row.tests}
    for key in sorted(original):
        if key in current:
            rows[key] = {'status': 'kept'}
            continue
        if key in retired:
            rows[key] = dict(status='retired', reason=retired[key].reason, held_by=list(retired[key].held_by))
            continue
        if key not in MOVES:
            raise ValueError(f'No replacement for {key}')
        target, reason = MOVES[key]
        if target in retired and target not in current:
            rows[key] = dict(status='retired', reason=f'{reason} Then: {retired[target].reason}',
                             held_by=list(retired[target].held_by))
            continue
        if target not in current or target in original:
            raise ValueError(f'Missing or ambiguous replacement for {key}: {target}')
        rows[key] = dict(status='retargeted', target=target, reason=reason)
    targets = [row['target'] for row in rows.values() if 'target' in row]
    if len(targets) != len(set(targets)):
        raise ValueError('Two report checks were collapsed into a single target')
    return dict(mapping=rows, additions=sorted(current - original - set(targets)))


def compare_inventory(reference: dict, current_ids: set[str], checks: dict, jobs: dict) -> dict:
    """Identify changes behind retained IDs. Publication evidence is assessed separately."""
    prior = reference['checks']
    if not prior.keys() <= reference['mapping'].keys() or not prior or not reference['jobs']:
        raise ValueError('Incomplete original command map')
    original = set(reference['mapping']).difference(reference['publication_rules'])
    result = transition(original, current_ids.union(checks))
    commands = sorted(key for key in prior.keys() & checks.keys() if prior[key] != checks[key])

    def config(source: dict, key: str) -> dict | None:
        """Compare job conditions, strategy, artifacts and environment separately from step content."""
        if key not in source:
            return None
        return {k: v for k, v in source[key].items() if k != 'steps'}

    altered = sorted(key for key in reference['jobs'].keys() | jobs.keys()
                     if config(reference['jobs'], key) != config(jobs, key))
    for key in commands:
        result['mapping'][key] = {'status': 'review', 'reason': 'Command or action changed'}
    return dict(result, entry_accepted=False, changed_commands=commands, changed_jobs=altered,
                publication_rules=reference['publication_rules'])


# Unit K9-3: what became of each command the release workflow ran against the formula model.
# A command is written 'job: command line', as the job's run step has it. Nothing is dropped
# without a row here; test_cutover_phase_3 holds the rows and the counts to the workflow.
# A command that reads the published formula workbook only inside its own script or test has no row:
# those stay until the release replaces that file. They are counted by the text of the files each
# command names, so a file that reaches the workbook only through an import is not found.
# test_cutover_phase_3 holds both lists and the counts to the workflow.
# The seven test modules that name the fixture fresh_formula_workbook(): six read the v1.7.0
# workbook through it, and test_cutover_phase_2 holds its refusal of any other file. Unit K9-3m added
# test_cutover_phase_3m, which reads the v1.7.0 workbook's assumption record on Market_Paths to hold that the
# reader still takes the published layout. Unit K9-5 deleted an eighth, test_risk_workbook, with the
# snapshot writer it tested.
FIXTURE_MODULES = ('test_cutover_phase_2', 'test_cutover_phase_3m', 'test_fund_plan', 'test_macro_runner_contract', 'test_r1_one_model',
                   'test_risk_annual', 'test_risk_payroll_annual_cash', 'test_risk_scenario')
# Other workflow readers of the tracked release or published v1.7.0 record, including history setup.
TRACKED_FILES = (
    'tests/prepare_history.py',
    'tests/reference/test_isolation.py', 'tests/test_audit_closure.py', 'tests/test_california_release_audit.py',
    'tests/test_cutover_phase_3.py',
    'tests/test_engine_chart_cache.py', 'tests/test_engine_fixture.py', 'tests/test_engine_kernel_parity.py',
    'tests/test_engine_product_state.py', 'tests/test_engine_skeleton.py', 'tests/test_engine_written_view.py',
    'tests/test_first_shortfall_year.py', 'tests/test_native_capture_from_inputs.py',
    'tests/test_native_release_receipts.py', 'tests/test_reference_tables.py', 'tests/test_retired_sheet_readers.py',
    'tests/test_risk_ledger_fields.py', 'tests/test_risk_market.py', 'tests/test_risk_reconcile_first_sale.py',
    'tests/test_risk_reconcile_shown_run.py', 'tests/test_risk_shared_state_editable_layout.py',
    'tests/test_six_state_release_matrix.py', 'tests/test_tab_cleanup.py', 'tests/test_tab_cleanup_ledger.py', 'tests/test_workbook_budget.py', 'tests/test_workbook_privacy.py')
# Eight commands run the fixture's modules, 27 run the other files, including seven preparation steps. Unit K9-5
# retired one of the 18, the comparison of report values with the formula draft, and RETIRED has its row. Task
# cp4-l1b took another out: test_reader_refusal_parity copies the build, which has the inputs no rule uses yet.
INSIDE = {'fixture_modules': 8, 'fixture_commands': 8, 'tracked_files': 26, 'tracked_commands': 27, 'commands': 35}
# Figures test_engine_release_laws reads from the Python engine's output and holds to the retired script's
# expectation, by law. A figure the test only implies by arithmetic is not counted.
HELD = {'survivor': 20, 'marketplace': 149}
# The audit's checks: those whose recorded value is held to the frozen v1.7.0 ledger, and those with no frozen value.
AUDIT = {'checks': 190, 'replayed': 167, 'not_replayed': 23}
# The six readiness cases of the retired step: what the script checked, and what test_cutover_phase_3m holds
# on the engine build, each exactly as the script compared it.
READINESS = {'checks': 52, 'held': 50, 'not_held': 2}
# Replacement tests whose Calc leg runs only in the full route, in engine_funding or engine_base_calc. The steps
# they replace ran on integration pull requests too, and each row that names one says so.
FULL_ROUTE_ONLY = ('test_engine_funding_years.YearsInLibreOffice.', 'test_conversion_matrix.LiveMatrix.',
                   'test_market_path_run.RecordInCalc.', 'test_market_path_run.ScenarioInCalc.',
                   'test_market_path_run.SpendingInCalc.', 'test_engine_opening.OpeningInCalc.')


def full_route(job: str, *classes: str) -> str:
    """Say that a row's Calc replacement runs only in the full route, where the retired step ran on integration too."""
    return (f' {" and ".join(classes)} run{"s" if len(classes) == 1 else ""} in Calc only in the full route ({job}); '
            'the retired step ran on integration pull requests too.')


PHASE_2 = ('test_cutover_phase_2.FixturesOnPython.test_phase2_ledger_expectations',
           'test_cutover_phase_2.FixturesOnPython.test_moved_cases_hold_under_the_named_rule',
           'test_cutover_phase_2.FixturesOnPython.test_invalid_inputs_are_refused_by_cell',
           'test_cutover_phase_2.ReportsFromValues.test_report_expectations_from_python_values')
PHASE_REASON = ('Recalculated the formula workbook in Calc. The same cases are priced by the Python engine on the '
                'engine build and their report cells recalculated from those values.')
XLSX = 'release_workbook: python tests/xlsx_acceptance.py "$workbook" tests/phase2-fixtures.json --compact --ledger'
TEXAS = ('test_risk_texas_policy.TexasPolicyTests.test_texas_keeps_federal_wage_tax_and_payroll_for_both_profiles',
         'test_risk_texas_policy.TexasPolicyTests.test_funding_uses_federal_tax_without_a_state_draw',
         'test_risk_florida_policy.FloridaPolicyTests.test_switching_to_florida_leaves_opening_california_losses_dormant',
         'test_reader_refusal_parity.ReaderRefusalCensusTests.test_python_reader_reaches_each_mapped_site',
         'test_engine_funding_years.YearsInLibreOffice.'
         'test_the_vba_years_on_every_recorded_and_constructed_year_and_stress_code',
         'test_conversion_matrix.LiveMatrix.test_chained_matrix')
TEXAS_REASON = ('Built two formula previews and reconciled them in Calc. Texas and Florida owing no state tax for both '
                'profiles, the dormant California loss and the refused state are held on the Python engine, and the '
                'VBA years equal Python. The 30,000 conversion with a Marketplace credit, Texas equal to Florida, has '
                'no test of its own: it is held only by the VBA conversion matching Python.'
                + full_route('engine_funding and engine_base_calc', 'YearsInLibreOffice', 'LiveMatrix'))
# Each command that no longer runs: the tests that hold the same law or behaviour, and why it went.
# What holds the draft the ordered inputs step used to build and reconcile (unit K9-5).
DRAFT_HELD = ('test_cutover_phase_5.Sources.test_draft_holds_no_model',
              'test_engine_cutover.Cutover.test_shipped_values_equal_python',
              'test_cutover_phase_2.FixturesOnPython.test_phase2_ledger_expectations')
RETIRED: dict[str, tuple[tuple[str, ...], str]] = {
    'release_workbook: python -c \'import os; from package_macro import verify_released_project; '
    'verify_released_project(os.environ["RELEASE_WORKBOOK"])\'': (
        ('test_retired_sheet_readers.CandidateWorkbookTest.test_one_runner_and_the_calculate_button',
         'test_engine_packaging.EnginePackagingTests.test_each_engine_module_is_compared_with_its_own_source',
         'test_engine_packaging.EnginePackagingTests.test_a_module_outside_the_list_is_refused'),
        'Compared the formula workbook\'s market runner with its source. The engine workbook has no such runner; '
        'its modules are held to their sources.'),
    'release_workbook: python tests/release_example_run.py "$RELEASE_WORKBOOK" "$RUNNER_TEMP/release-run.xlsx"': (
        ('test_cutover_phase_3.ReleaseJobs.test_pdf_run_tie',),
        'The formula workbook can no longer be run: the run writes the engine\'s sheets. The job reads the run '
        'fresh_workbooks makes of the engine build, and the PDF check ties that run to the build.'),
    'release_workbook: python tests/state_filing_preview_acceptance.py "$RELEASE_RUN" --runtime': (
        (*TEXAS[:3], TEXAS[4],
         'test_engine_facts_export.FactsInLibreOffice.'
         'test_the_vba_facts_equal_python_for_every_value_of_every_household'),
        'Recalculated a run of the formula workbook for California, Florida and Texas, joint and single, and '
        'compared its formula sheets with Python. That run can no longer be made, and the engine build has no '
        'formula sheets to compare. Each state\'s tax, payroll and dormant loss are held on the Python engine and '
        'the VBA years equal Python. Nothing else compares these six combinations with a second calculation.'
        + full_route('engine_funding', 'YearsInLibreOffice')),
    'release_workbook: python tests/native_capture_acceptance.py "$RELEASE_RUN" --codes 1,1001,2205': (
        ('test_market_path_run.RecordInCalc.test_pair_reuse_and_full_recalculation_agree',
         'test_market_thousand.Blocks.test_pair_aligned_execution_and_exact_stress_population'),
        'Recalculated three trials with the formula trial model, which K9-4 removes. The engine\'s saved trial rows '
        'are held to Python.' + full_route('engine_base_calc', 'RecordInCalc')),
    'release_workbook: python tests/native_flexible_policy_acceptance.py "$RELEASE_WORKBOOK"': (
        ('test_risk_paths.SpendingAndReportTests.test_only_flexible_living_spending_is_cut_after_threshold',
         'test_market_path_run.ScenarioInCalc.test_reserve_excludes_care_and_counts_surcharge_once',
         'test_market_path_run.SpendingInCalc.test_baseline_guardrail_reserves_and_replay',
         'test_engine_facts_export.FactsInLibreOffice.'
         'test_the_vba_facts_equal_python_for_every_value_of_every_household'),
        'Recalculated the Market_Paths cut formulas, which K9-4 removes. The strict trigger, no cut while working '
        'and the cut rate are held on the Python rule and the VBA paths. The mortgage and survivor shares of the '
        'living costs a cut applies to have no literal test: they are held only by the VBA facts matching Python.'
        + full_route('engine_base_calc', 'ScenarioInCalc', 'SpendingInCalc')),
    'release_workbook: python tests/native_closing_acceptance.py "$RELEASE_WORKBOOK" --detailed-status': (
        ('test_engine_funding_years.YearExport.test_python_identities_hold_on_every_population',
         'test_engine_kernel_parity.KernelInLibreOffice.'
         'test_the_kernel_every_year_posts_one_transaction_and_balances_close',
         'test_engine_written_view.FormulaBranchTests.test_reconciliation_flags_a_check_more_than_a_cent_off'),
        'Recalculated the Trial_ sheets\' closing formulas, which K9-4 removes. Balances closing and a broken '
        'identity being reported are held on both engines.'),
    XLSX + ' --case full_horizon_to125_dashboard --case late_shortfall_reaches_dashboard '
    '--case report_explains_missing_retirement_age --case invalid_age126 '
    '--case targeting_aca_cliff_preserves_earliest_fundable_branch '
    '--case wage_growth_includes_inflation_and_stops_at_retirement --case hsa_uses_its_own_mix_in_both_stages '
    '--case working_year_cost_uses_roth_ira_basis --case partial_roth_basis_leaves_visible_spending_obligation '
    '--case unpaid_spending_rolls_forward_without_double_counting '
    '--case later_cash_repays_prior_spending_before_deposits '
    '--case confirmed_qualified_workplace_roth_available_while_working': (PHASE_2, PHASE_REASON),
    XLSX + ' --case legacy_medical_surcharge_allows_negative_joint_magi '
    '--case legacy_medical_surcharge_allows_negative_single_magi '
    '--case complete_brokerage_liquidation_removes_its_cost_basis '
    '--case partial_brokerage_sale_retains_only_its_share_of_investment_income '
    '--case liquidated_brokerage_reopens_with_only_the_new_deposit_basis '
    '--case unsold_brokerage_retains_income_and_new_deposits '
    '--case social_security_does_not_fall_after_claim_during_deflation '
    '--case existing_social_security_benefit_keeps_its_opening_level': (PHASE_2, PHASE_REASON),
    'release_workbook: python tests/xlsx_acceptance.py "$workbook" tests/phase3-fixtures.json --compact --ledger': (
        ('test_cutover_phase_2.FixturesOnPython.test_phase3_ledger_expectations',
         'test_cutover_phase_2.ReportsFromValues.test_report_expectations_from_python_values'), PHASE_REASON),
    'release_workbook: python tests/xlsx_acceptance.py "$RELEASE_WORKBOOK" tests/phase2-fixtures.json --compact '
    '--ledger --jobs 1 --case scenario_selector_uses_active_cash_controls': (PHASE_2, PHASE_REASON),
    'published_workbook_calc: python tools/model_plan.py "--test-$mode" workbook/build-template.xlsx '
    '"$build_dir/$mode.json"': (TEXAS, TEXAS_REASON),
    'published_workbook_calc: python tools/author_model.py "$build_dir/$mode.json" '
    '"$build_dir/$mode-authored.xlsx"': (TEXAS, TEXAS_REASON),
    'published_workbook_calc: python tools/package_model.py workbook/build-template.xlsx "$build_dir/$mode.json" '
    '"$build_dir/$mode-authored.xlsx" "$build_dir/$mode.xlsx"': (TEXAS, TEXAS_REASON),
    'published_workbook_calc: python tests/texas_annual_preview_acceptance.py '
    '"$build_dir/texas-annual-preview.xlsx" "$build_dir/state-filing-preview.xlsx"': (TEXAS, TEXAS_REASON),
    "published_workbook_calc: python -m unittest discover -s tests -p 'test_audit_cases.py'": (
        ('test_cutover_phase_3.ReleaseJobs.test_audit_replay_on_frozen_record',
         'test_audit_cases.EngineLegTests.test_the_engine_checks_are_the_six_h2_cells_with_a_correct_value'),
        'Its Calc class recalculated 22 audit cases on the v1.7.0 formula workbook and ran the Python engine on '
        'each recalculated workbook for a receipt. Nothing is recalculated now, and that receipt for each of the 22 '
        'cases is no longer produced. The 23 households are mapped in full on the recorded v1.7.0 ledgers. '
        f'{AUDIT["replayed"]} of the {AUDIT["checks"]} checks have a frozen ledger value and are replayed: the '
        f'recorded value equals the frozen one exactly. The other {AUDIT["not_replayed"]} are Summary cells, which '
        'the recorded ledgers do not hold: they have no frozen value and are not replayed. The Python engine is '
        'held to the audit\'s correct values on the six H2 cells. structure_and_reports still runs the module\'s 45 '
        'tests that need no Calc.'),
    'release_workbook: python tests/survivor_floor_acceptance.py "$RELEASE_WORKBOOK"': (
        ('test_engine_release_laws.SurvivorShare.test_survivor_pays_the_entered_share_of_medical_costs_and_reserve',),
        'Recalculated two survivor households on the formula workbook\'s trial sheets and compared 40 figures. The '
        'same entries are priced by the Python engine on the engine build, on the medical reserve stress, and '
        f'{HELD["survivor"]} figures of its output are held exactly, as the script compared them: the reader\'s '
        'survivor benefit and healthcare share, and at ages 67 and 68 the survivor\'s filing status, Social '
        'Security, medical cost before the reserve and gross medical costs. The other 20 are not held. '
        'Risk_Trials!B3 and C7, the selected trial and its valid flag (4): the engine has no trial selector, and '
        'the test asks for the path by its code. Inputs!D55, D57, B55 and B57 (8): entry cells and the workbook\'s '
        'own selection of them, which need a recalculation; the reader\'s values of rows 55 and 57 are the held '
        'figures. Trial_Healthcare!AH, the medical cash reserve (4): the engine adds the reserve inside the year '
        'and writes gross medical costs only, so the reserve is the difference of two held figures, checked and '
        'not counted. The script\'s second reading of gross medical costs (4) is the same engine figure.'),
    'release_workbook: python tests/aca_inflation_acceptance.py "$RELEASE_WORKBOOK"': (
        ('test_engine_release_laws.MarketplaceGuideline.test_guideline_follows_each_path_s_prior_year_prices',),
        'Recalculated four households on the formula workbook\'s trial sheets under three unequal inflation rates '
        'and compared 181 figures. The same entries and rates are priced by the Python engine on the engine '
        f'build\'s first market path, and {HELD["marketplace"]} figures of its output are held within 0.0000001, as '
        'the script compared them. For each coverage year: the year, the year and value of the price index the '
        'guideline follows, the filing status, the inflation the path\'s prices show, the base and path guidelines, '
        'the credit, the credit funding spending and the credit by the tax rule. The 400% limit is decided on the '
        'script\'s own guideline. The other 32 are not held. Risk_Trials!C7, the trial\'s status (4): the engine has '
        'no trial selector. Trial_Healthcare!M5, N5, O5 and R5, the trial\'s opening row (16): the engine writes no '
        'opening row for a path, and the base plan\'s opening row is held, with its year and price index. The '
        'script\'s second reading of the path guideline (12) is the same engine figure.'),
    'release_workbook: python tests/phase_readiness_acceptance.py "$RELEASE_WORKBOOK"': (
        ('test_cutover_phase_3m.Readiness.test_six_cases_hold_on_the_engine_build',
         'test_cutover_phase_3m.Built.test_entry_rules_for_pay_and_spending'),
        'Recalculated six households on the v1.7.0 formula workbook and read each with that workbook\'s reader: '
        f'{READINESS["checks"]} checks. The same six cases are recalculated on the engine build with the script\'s '
        f'own entries and expected values, and {READINESS["held"]} checks are held exactly, as the script compared '
        'them. Inputs!B71, Inputs!B70 and the market check (now Engine_State!AL3) in each case, and the message at '
        'Risk_Settings!A44 in the three cases with a market message (21): the engine build shows that message '
        'whatever the base status since cutover unit K9-3m. The assumption record read or refused with the '
        'message (6). The engine workbook\'s reader in place of the formula reader: the three selected amounts in '
        'the five cases with a valid plan and the refusal of the sixth (16), a blank or zero saved selection '
        'read as 0 (2), and five refusals of a blank or mistyped entry (5). The other '
        f'{READINESS["not_held"]} are not held: the formula reader refused a changed saved selection at Inputs!B12 '
        '(125 and 0.00000001), and the engine reader reads no saved cell, so those two copies load as entered '
        'and the test counts them. The entry rules run on the engine build unchanged. The script\'s 76 '
        'trial-number cases ran there until unit K9-4 removed the trial selector they entered; TRIAL_MODEL_TESTS '
        'has their test and the engine test that resolves every trial code.'),
    # Unit K9-4: the commands that went with the trial model.
    "structure_and_reports: python -m unittest discover -s tests -p 'test_runner_source_bank.py'": (
        (),
        'Held the old runner\'s refresh of the trial solver\'s linked values to the rows each build mode wrote. '
        'The runner, the trial solver and the build modes are deleted. The test of how a solver sheet links a '
        'value once moved to test_risk_state_quote_contract in unit K9-4 and retired in unit K9-5 with the base '
        'solver sheet it read (FORMULA_MODEL_TESTS). Nothing holds this command now: no sheet links a solver '
        'value, and a test that the files are gone holds no behaviour.'),
    "structure_and_reports: python -m unittest discover -s tests -p 'test_six_state_registry_native_dispatch.py'": (
        ('test_cutover_phase_4.Built.test_sheet_set',
         'test_engine_packaging.EnginePackagingTests.test_engine_package_adds_each_module_as_its_own_source'),
        'Held that the release receipt selected the old runner to verify a packaged workbook. The packager has one '
        'package, the engine modules, and the build is audited as that.'),
    'structure_and_reports: python tests/native_order_acceptance.py "$RISK_FRESH_WORKBOOK"': (
        ('test_cutover_phase_4.Built.test_sheet_set',
         'test_cutover_phase_4.CompletedRun.test_run_is_current_and_figures_hold',
         'test_cutover_phase_3m.Sources.test_refresh_visits_no_sheet_of_the_trial_model'),
        'Walked the order in which the old runner calculated the trial sheets of the fresh build and refused a '
        'read of a cell not yet calculated. The build has no trial sheet and no old runner; the engine prices a '
        'path in VBA and a completed run keeps its figures.'),
    'published_workbook_calc: python tests/single_native_profile_acceptance.py': (
        ('test_engine_release_laws.SurvivorShare.test_survivor_pays_the_entered_share_of_medical_costs_and_reserve',
         'test_engine_funding_years.YearsInLibreOffice.'
         'test_the_vba_years_on_every_recorded_and_constructed_year_and_stress_code'),
        'Built Single and survivor formula previews and compared the trial each showed on its trial sheets with '
        'the Python engine, in the years before the first yielding sale. A preview has no trial sheet now. The '
        'survivor\'s share of costs is held on the Python engine and the VBA years equal Python. The authoring '
        'test of the Single preview retired in unit K9-5 with the preview (FORMULA_MODEL_TESTS). No test prices the script\'s own five households on a market path.'
        + full_route('engine_funding', 'YearsInLibreOffice')),
    'fresh_workbooks: PYTHON_BIN=python bash tools/build_model.sh --ordered-inputs-candidate '
    'workbook/build-template.xlsx "$RUNNER_TEMP/fresh-workbooks/ordered/retirement-model.xlsm"': (
        ('test_cutover_phase_4.Sources.test_one_build_route',
         'test_california_release_audit.CaliforniaReleaseAuditTests.'
         'test_build_projects_flags_and_does_not_publish_a_failed_audit'),
        'Built the ordered formula variant as RISK_FRESH_ORDERED_WORKBOOK. It was open in unit K9-3 for want of '
        'a task. No test or script read that variable any more: only the fixture that named it, with no caller. '
        'The build script has one route and refuses the option.'),
    # Unit K9-5: the commands that went with the formula model.
    "published_workbook_calc: python -m unittest discover -s tests -p 'test_state_rules_equivalence.py'": (
        ('test_state_tax_table.StateTaxTableValueTests.test_structural_rules_hold_in_every_column',
         'test_engine_state_policy.Calc.test_vba_policy_equals_for_year_by_hex'),
        'Recalculated the formula rules that priced a state from the shared table and compared them with the '
        'per-state formulas and with Python. Both sets of formulas are deleted. The test of the table\'s rows '
        'moved to test_state_tax_table, and the year amounts the VBA engine reads from the table equal '
        'Python\'s. FORMULA_MODEL_TESTS names the seven tests and those nothing holds.'),
    'published_workbook_calc: python tests/single_profile_acceptance.py': (
        ('test_engine_release_laws.SurvivorShare.test_survivor_pays_the_entered_share_of_medical_costs_and_reserve',
         'test_risk_facts.ReconciliationTests.test_every_saved_cell_of_the_52_households_is_reproduced_by_hex'),
        'Built a Single and a survivor formula variant of the draft and reconciled their ledgers in Calc with the '
        'Python model. The build option is deleted and the draft has no ledger formula. The survivor\'s filing '
        'status and Social Security are held on the Python engine, and the Python facts equal the saved v1.7.0 '
        'cells of 52 households, 14 of them Single and 2 with a survivor. Not held: the survivor\'s living costs '
        'of 29,400 (0.7 x 42,000) by a literal, the one-person plan\'s own figures, and the two entry messages '
        'of Inputs!B71 as Calc shows them (the reader refuses the same entries by cell).'),
    'input_validation: python tests/irmaa_return_history_acceptance.py': (
        ('test_risk_irmaa_return_history.IrmaaReturnHistoryTest.'
         'test_historical_rows_and_projected_status_have_two_year_lag',
         'test_risk_irmaa_return_history.IrmaaReturnHistoryTest.'
         'test_applicability_uses_each_retired_beneficiary_and_stop_age',
         'test_risk_irmaa_return_history.IrmaaReturnHistoryTest.'
         'test_single_income_needs_one_beneficiary_and_matching_year',
         'test_cutover_phase_2.FixturesOnPython.test_invalid_inputs_are_refused_by_cell'),
        'Built a formula variant with the Medicare return history and reconciled its ledgers in Calc with the '
        'Python model. The build option is deleted and the draft has no ledger formula. The two-year lag of the '
        'return status, who is covered, and the refusal of a history that does not fit are held on the Python '
        'rule, and the reader refuses invalid inputs by cell. Not held: the surcharge of two covered people as '
        'twice one (the surcharge column of Healthcare in the first plan year), the message of Inputs!B142 as '
        'Calc shows it, and the refusal of a forged saved lookback cell, which was a cell of the formula ledger.'),
    'inputs_and_healthcare: python tools/model_plan.py --test-ordered-state-catalog-runtime '
    'workbook/build-template.xlsx "$build_dir/plan.json"': (
        DRAFT_HELD,
        'Authored the draft so that the ordered inputs check could recalculate its formula ledgers and reconcile '
        'them. It was open after unit K9-4. The draft has no ledger formula now, so the check reads the engine '
        'build (RETARGETED) and this step no longer builds a draft. A test builds the draft through the same '
        'three tools, the values the build ships equal Python, and the Python engine prices the phase cases. '
        'Not held: the script\'s own four households (Texas Single and California Joint, each with and without '
        'a 12,000 roof in 2032) and their ending portfolios.'),
    'inputs_and_healthcare: python tools/author_model.py "$build_dir/plan.json" "$build_dir/authored.xlsx"': (
        DRAFT_HELD, 'The second of the three commands that built that draft; see the first.'),
    'inputs_and_healthcare: python tools/package_model.py workbook/build-template.xlsx "$build_dir/plan.json" '
    '"$build_dir/authored.xlsx" "$build_dir/ordered.xlsx"': (
        DRAFT_HELD, 'The third of the three commands that built that draft; see the first.'),
    "engine_base_calc: python -m unittest discover -s tests -p 'test_engine_report_equivalence.py'": (
        (),
        'Recalculated the formula draft in Calc for 13 plans, wrote its ledger into the engine build as values '
        'and compared the saved value of each of the 22,725 report formulas both hold (B13). The draft prices no '
        'ledger after unit K9-5, so the comparison has no second side. Nothing holds this command. Unheld now: '
        'the saved report values of Annual Detail, Report_Data, Planning Metrics, Asset_Allocation, '
        'Income_Targeting and Summary on the 12 state plans, and whether a report formula reads a cell the engine '
        'writes as a value the way it read a formula result (a blank against "", text against a number, -0) on '
        'any plan but the example. Still evaluated: identities on the built example (tests/model_acceptance.py '
        '--release with dashboard_acceptance), 324 Summary cells and 244 chart values of that one plan '
        '(tests/example_pdf_acceptance.py), four cells on four plans against Python (test_engine_shown_verdict) '
        'and 28 amounts on synthetic workbooks (tests/report_formula_acceptance.py). The formula text is compared '
        'by test_retired_sheet_readers with a draft the same source authors: a text check, no longer anchored to '
        'an independent formula model. FORMULA_MODEL_TESTS has its 13 tests.'),
}
# Each test a kept command no longer selects, written 'job: test id'. Unit K9-5 deleted both tests with the
# formula draft they recalculated; FORMULA_MODEL_TESTS has them, and these rows keep their cases.
RETIRED_TESTS: dict[str, tuple[tuple[str, ...], str]] = {
    'release_workbook: test_state_payroll.PayrollCalcTests.test_payroll_matches_the_twin': (
        ('test_state_payroll.OregonTwinTests.test_twin_matches_the_reference_engine',
         'test_risk_florida_policy.FloridaPolicyTests.test_two_earners_keep_each_social_security_wage_cap',
         'test_risk_shared_state_quote.SharedStateQuoteTests.test_oregon_charges_transit_and_capped_paid_leave',
         'test_engine_opening.OpeningInCalc.test_every_opening'),
        'Recalculated the formula workbook\'s payroll column for California and Oregon and compared it with the '
        'Python rule. The rule keeps its own tests, the Python engine charges it by year, and the VBA year\'s '
        'payroll equals Python.' + full_route('engine_funding', 'OpeningInCalc')),
    'release_workbook: test_state_payroll.PayrollCalcTests.test_oregon_caps_paid_leave_and_charges_transit': (
        ('test_state_payroll.OregonTwinTests.test_paid_leave_cap_is_the_social_security_wage_base',
         'test_risk_shared_state_quote.SharedStateQuoteTests.test_oregon_charges_transit_and_capped_paid_leave'),
        'The same recalculation of the formula workbook. The cap and the transit charge are held on the Python '
        'engine.'),
}
# Each command that reads another workbook or runs other selectors than before: the commands that replace it.
RETARGETED: dict[str, tuple[tuple[str, ...], str]] = {
    'inputs_and_healthcare: python tests/ordered_inputs_acceptance.py "$build_dir/ordered.xlsx"': (
        ('inputs_and_healthcare: python tests/ordered_inputs_acceptance.py "$RISK_FRESH_WORKBOOK"',),
        'Unit K9-5: reads the engine build of this commit in place of a draft built in the step. It checks the '
        'entry sheet\'s layout and, recalculated in Calc, that a valid plan is admitted and an invalid entry '
        'is refused. FORMULA_MODEL_CHECKS says what the script no longer reconciles.'),
    'release_workbook: python tests/model_acceptance.py --release "$RELEASE_WORKBOOK"': (
        ('release_workbook: python tests/model_acceptance.py --release "$RISK_FRESH_WORKBOOK"',),
        'Reads the engine build of this commit.'),
    "release_workbook: candidate = Path('workbook/retirement-model.xlsm')": (
        ("release_workbook: candidate = Path(os.environ['RISK_FRESH_WORKBOOK'])",),
        'The matrix commands stage the engine build. They already refused the formula workbook.'),
    'release_workbook: python tests/release_example_run.py "$RELEASE_WORKBOOK" '
    '"$RUNNER_TEMP/release-run-h2-undone.xlsx" --h2-undone': (
        ('release_workbook: python tests/release_example_run.py "$RISK_FRESH_WORKBOOK" '
         '"$RUNNER_TEMP/release-run-h2-undone.xlsx" --h2-undone',),
        'The published PDF was printed from the v1.7.0 workbook. The engine build is run under that workbook\'s '
        'rules (brokerage income before H2, each draw to the cent) for the comparison.'),
    'release_workbook: python tests/native_capture_acceptance.py "$RELEASE_RUN" --codes pairs': (
        ('release_workbook: python tests/native_capture_acceptance.py "$RISK_FRESH_RUN" --codes pairs',),
        'Reads the run of the engine build.'),
    "release_workbook: python -m unittest discover -s tests -p 'test_state_payroll.py'": (
        ("release_workbook: python -m unittest discover -s tests -p 'test_state_payroll.py' -k OregonTwinTests",),
        'Runs the three tests of the Python rule. The two that recalculated a formula workbook are in '
        'RETIRED_TESTS. Unit K9-5 deleted those two and the two that read the formula text of the payroll '
        'column, with the second command that selected them (FORMULA_MODEL_TESTS).'),
    'release_workbook: python tests/one_time_expense_acceptance.py "$RELEASE_WORKBOOK"': (
        ('release_workbook: python tests/one_time_expense_acceptance.py "$RISK_FRESH_WORKBOOK"',),
        'Passes on the engine build of this commit.'),
    'release_workbook: python tests/example_pdf_acceptance.py "$RELEASE_WORKBOOK" '
    'docs/examples/retirement-plan-example.pdf --run "$RELEASE_RUN" --run-h2-undone "$RELEASE_RUN_H2_UNDONE"': (
        ('release_workbook: python tests/example_pdf_acceptance.py "$RISK_FRESH_WORKBOOK" '
         'docs/examples/retirement-plan-example.pdf --run "$RISK_FRESH_RUN" '
         '--run-h2-undone "$RELEASE_RUN_H2_UNDONE"',),
        'Ties the run to the engine build, which opens with market risk not run, on its plan cells and its '
        'assumption record, pair count and seed. The run under the v1.7.0 rules prices the plan by those rules '
        'too, so none of its plan cells is compared with the build: it is tied by the assumption record, the pair '
        'count and the seed only. The PDF is held to that run, because it was printed from the v1.7.0 workbook.'),
    'release_workbook: python tests/workbook_protection_acceptance.py "$RELEASE_WORKBOOK"': (
        ('release_workbook: python tests/workbook_protection_acceptance.py "$RISK_FRESH_WORKBOOK"',),
        'Passes on the engine build: Year_Policy, Funding_Detail, Engine_State and Path_Ledger are protected with '
        'the permissions of every other sheet, and Path_Ledger!B3 is that sheet\'s entry cell in the contract. The '
        'tracked check still holds the tracked workbook\'s protection.'),
}


class LawCase(NamedTuple):
    """One case of a retired law check, and the test of its row that prices it.

    ``words`` are pieces of that test's source that spell the case; with no test, the reason.
    """

    household: str
    states: str
    filing: str
    law_years: str
    test: str | None
    words: tuple[str, ...] | str


# Invariant I14: the case set of each retired payroll and Texas check, the law checks this unit retires
# (test_state_rules_equivalence and the test_risk_mfs_workbook reconcile still run in Calc).
# test_cutover_phase_3 reads each named test's source for the words. Two departures from the design: the sets are
# kept here beside their rows, not in check_map.json, and no source citation is recorded, because neither retired
# check carried one.
PAYROLL, CAPPED = RETIRED_TESTS
QUOTE = RETIRED_TESTS[PAYROLL][0][2]
OWN_PAYROLL = 'The retired check\'s own household: opening at 40, wages of 400,000 with 80% to the primary earner'
TEXAS_CASES = (
    LawCase('A wage earner paid 125,000 with an opening California loss of 12,000: Texas equals Florida',
            'TX and FL', 'Single and MFJ', '2026 and 2027', TEXAS[0],
            ("(2026, 'Single', 18_734, 9_562.50), (2027, 'Single', 18_389.50, 9_562.50)",
             "(2026, 'MFJ', None, 9_562.50), (2027, 'MFJ', None, 9_562.50)", 'opening_ca_loss=12_000',
             'equivalent.evaluate(income, 0, 0, 0)')),
    LawCase('A retiree of 63 paying 60,000 of spending from a traditional account: the same draw in both states',
            'TX and FL', 'Single', '2027', TEXAS[1],
            ("self.texas.for_year(2027, 0, 1, 'Single', 63, 0)", 'required_spending=60_000',
             'solve_funding(florida, income, funding)')),
    LawCase('An opening California loss of 12,000: carried in California, dormant in Florida',
            'CA and FL', 'Single', '2027', TEXAS[2],
            ('opening_ca_loss=12000', "self.fl.for_year(2027, 0, 1, 'Single', 60, 0)", 'before.ca_loss, 18000')),
    LawCase('A state the workbook does not support (the retired check entered NY, the census case enters ZZ)',
            'NY, refused', 'any', 'any', TEXAS[3], ('reader_refusal_census_cases', 'PROBES')),
    LawCase('The retired check\'s own households: wages of 90,000, retiring at 64, an opening California loss of '
            '12,000, on market paths 1 and 1001', 'CA, FL and TX', 'Joint and Single',
            'four plan years from 2026', None,
            'No Python test of this row prices these households by their own figures.'),
    LawCase('A single household retiring at 61 that converts 30,000 with a Marketplace credit: Texas equals Florida',
            'TX and FL', 'Single', '2027, after a 2026 opening', None,
            'No test prices this conversion by its own figures: only the VBA conversion matching Python holds it.'))
LAW_CASES: dict[str, tuple[LawCase, ...]] = {
    PAYROLL: (
        LawCase('Two earners paid 250,000 and 60,000, one above the wage base; one paid 90,000; no wages',
                'OR', 'Joint', '2026 and 2027', RETIRED_TESTS[PAYROLL][0][0],
                ('_EMPLOYEE_PAYROLL_RULES.items()', '(250_000, 60_000), (90_000, 0), (0, 0)', 'state_payroll.OREGON')),
        LawCase('Two earners paid 270,000 and 30,000', 'CA', 'MFJ', '2026 and 2027', RETIRED_TESTS[PAYROLL][0][1],
                ("'MFJ'", '(2026, 18099, 3900), (2027, 18582.60, 4200)', 'california.payroll_taxes(270000, 30000)')),
        LawCase('Two earners paid 250,000 and 40,000', 'OR', 'MFJ', '2027', QUOTE,
                ('OREGON_SHARED_POLICY, 2027', 'employee_payroll(OREGON, 250_000.0, 40_000.0, tax._payroll_wage_cap)')),
        LawCase(OWN_PAYROLL + ', every plan year', 'CA and OR', 'Joint',
                '2026, 2027 and each later year at the indexed wage base', None,
                'No Python test of this row prices this household or a year after 2027.')),
    CAPPED: (
        LawCase('The cap itself: the Social Security wage base of each published year', 'OR', 'any', '2026 and 2027',
                RETIRED_TESTS[CAPPED][0][0], ('_EMPLOYEE_PAYROLL_RULES[2026][0]', '_EMPLOYEE_PAYROLL_RULES[2027][0]')),
        LawCase('Two earners paid 250,000 and 40,000: the cap binds on the first, under the uncapped charge',
                'OR', 'MFJ', '2027', QUOTE,
                ('payroll_taxes(250_000.0, 40_000.0)', 'state, 290_000.0 * (OREGON.all_wages + OREGON.capped_wages)')),
        LawCase(OWN_PAYROLL + ', its first working year', 'OR', 'Joint', 'the first plan year', None,
                'No Python test of this row prices this household.')),
    **{row: TEXAS_CASES for row, (targets, _) in RETIRED.items() if targets is TEXAS},
}
# Distinct cases: those a named test prices, and those none does.
LAW_CASE_COUNTS = (9, 4)

# Commands this unit adds to the workflow.
ADDED = ("structure_and_reports: python -m unittest discover -s tests -p 'test_cutover_phase_3.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_cutover_phase_2.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_engine_release_laws.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_engine_cutover.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_cutover_phase_3m.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_cutover_phase_4.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_cutover_phase_5.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_cutover_phase_6.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_cutover_phase_7.py'",
         # The closeout: every cutover check module in one command. Until then no workflow step ran 45 of them.
         "structure_and_reports: PYTHONPATH=tools:tests python -m unittest discover -s tests/cutover -p 'check_*.py'",
         # Milestone L05: the gate that holds every figure, formula and engine module to CP3 while it stages.
         "release_workbook: python -m unittest discover -s tests -p 'test_cp4_gate.py'",
         # Milestone L05: the visible order of Plan Inputs, its two layout versions and the input rows no rule reads.
         "release_workbook: python -m unittest discover -s tests -p 'test_ordered_inputs.py'",
         # Milestone L05: no reader sees a value of those rows, and the workbook says beside each that it is not used yet.
         "release_workbook: python -m unittest discover -s tests -p 'test_new_inputs_inactive.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_new_fields_inactive.py'",
         # Milestone L06: the independent references the policy units are held to.
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_h6_2.py'",
         # Milestone L06: the policy units, each with its rule and its part of the policy movement chain.
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_h7_a.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_h7_b.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_c1.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_h5a.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_h5b.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_h4_1.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_h4_2.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_h4_3.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_h4_4.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_h4_5.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_h1_1.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_h1_2.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_h1_3.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_h1_4.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_h1_5.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_policy_m1.py'",
         # Milestone L06: the recorded plans with the deduction for people of 65 or over, and six households where the rules meet.
         "release_workbook: python -m unittest discover -s tests -p 'test_m1_end_state.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_combined_households.py'",
         # Milestone L06: the closed audit against a price that is not the engine's, and the final record.
         "release_workbook: python -m unittest discover -s tests -p 'test_audit_closure.py'",
         # Milestone L07: the groups and links of the sheets, and what the milestone may change.
         "release_workbook: python -m unittest discover -s tests -p 'test_sheet_layers.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_cp6_scope.py'",
         # The tab cleanup of v1.8.0: what left the workbook, and what a person sees of it.
         "release_workbook: python -m unittest discover -s tests -p 'test_tab_cleanup.py'",
         # Milestone L07: the worked year and the figures the guides quote.
         "structure_and_reports: python -m unittest discover -s tests -p 'test_docs_worked_year.py'",
         "structure_and_reports: python -m unittest discover -s tests -p 'test_docs_figures.py'",
         # Milestone L07: the headers of the VBA procedures and the register of their steps.
         "structure_and_reports: python -m unittest discover -s tests -p 'test_vba_declarations.py'",
         "structure_and_reports: python -m unittest discover -s tests -p 'test_engine_step_names.py'",
         # Task cp6-speed: the stored numbers the annual loop reads without a call.
         "structure_and_reports: python -m unittest discover -s tests -p 'test_engine_storage.py'",
         # Task cp6-speed: the short calculations of the Missouri owner's percent.
         "structure_and_reports: python -m unittest discover -s tests -p 'test_engine_owner_share.py'",
         # Milestone L07: what Summary says of its result, and what a stopped run says.
         "release_workbook: python -m unittest discover -s tests -p 'test_summary_assumptions.py'",
         # Milestone L07: the units, ages and limits of Plan Inputs.
         "release_workbook: python -m unittest discover -s tests -p 'test_plan_inputs_layout.py'",
         # Milestone L07: the tables, words and figures of the user guides.
         "structure_and_reports: python -m unittest discover -s tests -p 'test_docs_guides.py'",
         # Task product-name: the one name a person meets, and the records that keep the old one.
         "structure_and_reports: python -m unittest discover -s tests -p 'test_product_name.py'",
         # The tab cleanup of v1.8.0: the checks of the ledger are on Checks alone.
         "structure_and_reports: python -m unittest discover -s tests -p 'test_tab_cleanup_ledger.py'",
         # Fund width: one to ten assets in both market engines.
         "structure_and_reports: PYTHONPATH=tools:tests python -m unittest test_fund_width.FundWidth",
         "engine_base_calc: PYTHONPATH=tools:tests python -m unittest test_fund_width.FundWidthInLibreOffice",
         # Fund list: the figures of the listed funds and the sheet that shows them.
         "structure_and_reports: python -m unittest discover -s tests -p 'test_fund_data.py'",
         # Fund plan: the funds a plan takes, in both engines and on the sheet.
         "structure_and_reports: python -m unittest discover -s tests -p 'test_funds.py'",
         "structure_and_reports: PYTHONPATH=tools:tests python -m unittest test_fund_parity.Offline test_fund_plan.InPython test_fund_plan.Reader test_fund_plan.Authored",
         "engine_base_calc: PYTHONPATH=tools:tests python -m unittest test_fund_parity.InCalc test_fund_plan.OnTheSheet",
         # Treasury state tax: the interest a state leaves untaxed, in both engines.
         "structure_and_reports: PYTHONPATH=tools:tests python -m unittest test_treasury_state_tax.SavingsTests test_treasury_state_tax.AgreementTests test_treasury_state_tax.RoundIncomeTests test_treasury_state_tax.RefusalTests test_treasury_state_tax.PlanTests test_treasury_state_tax.QuoteInTheInterpreter",
         "engine_base_calc: PYTHONPATH=tools:tests python -m unittest test_treasury_state_tax.QuoteInCalc test_treasury_state_tax.YearsInCalc",
         # Task cp6-freshness: no old number looks current, walked in Calc.
         "release_workbook: python -m unittest discover -s tests -p 'test_public_freshness.py'",
         # Milestone L06: the Social Security functions, from the unit whose plans call them on.
         "release_workbook: python -m unittest discover -s tests -p 'test_social_security.py'",
         # Milestone L08: the release identity check, and the published test record for the jobs that read it.
         "structure_and_reports: python tests/prepare_history.py",
         "structure_and_reports: python -m unittest discover -s tests -p 'test_rc_identity.py'",
         "risk_tests: python tests/prepare_history.py",
         "published_workbook_calc: python tests/prepare_history.py",
         "engine_facts_calc: python tests/prepare_history.py",
         "engine_funding: python tests/prepare_history.py",
         "engine_base_calc: python tests/prepare_history.py",
         "release_workbook: python tests/prepare_history.py")
# Each command that still names the tracked v1.7.0 workbook or builds a formula variant, and why it is kept.
# Unit K9-4 closed the ordered build. Unit K9-5 closed the last, the draft built for the ordered inputs check:
# the check reads the engine build now (RETARGETED), and the three commands that built the draft are in RETIRED.
OPEN: dict[str, str] = {}
# The retired commands that nothing holds, by name. Every other retired command names a test that holds it.
# The second is unit K9-5's: the comparison of report values with the formula draft. With it gone no test
# evaluates the report values of the 12 state plans, nor how a report formula reads an engine-written value cell
# on any plan but the example; its RETIRED row says what still evaluates report values.
NOT_HELD: tuple[str, ...] = (
    "structure_and_reports: python -m unittest discover -s tests -p 'test_runner_source_bank.py'",
    "engine_base_calc: python -m unittest discover -s tests -p 'test_engine_report_equivalence.py'",
)

def release_jobs() -> dict[str, int]:
    """Count this unit's rows: commands retired, tests retired, commands retargeted, their replacements, added, open."""
    return {'retired': len(RETIRED), 'retired_tests': len(RETIRED_TESTS), 'retargeted': len(RETARGETED),
            'replacements': sum(len(new) for new, _ in RETARGETED.values()), 'added': len(ADDED), 'open': len(OPEN)}


# Unit K9-4: the trial model is removed. The nine sheets that priced one market path at a time, row 7 of the two
# capture sheets, the old runner and the build options that made formula variants are gone. Below is what became
# of each test, each check inside a kept file and each helper that went with them; test_cutover_phase_4 holds the
# lists to the tests that exist. A test that only lost the part naming the trial model is in MOVES above.
class RetiredTests(NamedTuple):
    """Tests that retired together: why, and the tests that hold what is left of their subject.

    An empty ``held_by`` says that nothing holds it, and those tests are counted as not held.
    """

    reason: str
    held_by: tuple[str, ...]
    tests: tuple[str, ...]


def _tests(prefix: str, *names: str) -> tuple[str, ...]:
    """Spell the test IDs of one class from their names without the ``test_`` prefix."""
    return tuple(f'{prefix}.test_{name}' for name in names)


RUNNER_TESTS = (
    *_tests('test_macro_runner_contract.MacroRunnerContractTests',
        'cancellation_cleanup_and_early_failure_keep_explicit_guards',
        'capture_waits_for_dependencies_and_reconciles_before_storage',
        'compiler_exports_every_named_capture_area_used_by_runner',
        'empty_and_text_inputs_cannot_be_coerced_to_numeric_seeds_or_counts',
        'every_failed_or_suspect_full_calculation_gets_one_ordered_retry',
        'primary_and_full_path_batches_finish_before_publication',
        'ranking_fields_and_release_version_match_the_worksheet_compiler',
        'reuse_requires_a_verified_current_fixed_partner',
        'run_has_no_automatic_external_or_platform_specific_actions',
        'run_timestamp_is_numeric_and_handles_either_excel_date_system'),
    *_tests('test_macro_runner_contract.OrderedInputRunnerTests',
        'ordered_guard_reads_the_live_editor_and_binds_the_relay'),
    *_tests('test_native_filing_vba_preflight.FilingVbaPreflightTests',
        'no_existing_packager_admits_v3_or_partial_filing_layout',
        'optional_runner_dispatches_v1_and_v2_without_filing_state',
        'v3_composition_rechecks_before_publish_and_preserves_old_batch',
        'v3_positive_case_and_cache_type_check', 'v3_rejects_wrong_types_order_gate_and_mixed_identity',
        'v3_requires_history_through_the_longest_trial'),
    *_tests('test_native_multi_state_preflight.MultiStateRunnerTests',
        'calculates_trial_state_before_the_other_trial_inputs', 'canonical_states_are_admitted',
        'leaves_the_funding_source_refresh_to_the_workbook_bank',
        'policy_is_validated_before_state_or_publication_writes',
        'tampered_state_inputs_preserve_prior_metadata'),
    *_tests('test_native_state_catalog_preflight.StateCatalogPreflightTests',
        'all_earlier_runner_sources_are_byte_for_byte_unchanged', 'catalog_source_refuses_other_modes',
        'package_requires_dedicated_flag_and_raw_pairing',
        'v6_validates_catalog_and_typed_identity_before_writing'),
    *_tests('test_native_policy_preflight.PolicyPreflightTests',
        'bootstrap_requires_the_workbook_and_record_versions_to_pair',
        'candidate_package_requires_a_matching_verification_mode',
        'default_runner_stays_v1_and_overlay_gates_running', 'explicit_selection_and_recalculated_binding',
        'full_runner_rejects_calculated_context_before_taking_over_inspection',
        'full_runner_rejects_raw_values_without_touching_prior_results',
        'only_recognized_legacy_layouts_can_run_without_policy_markers',
        'package_refuses_mixed_formats_and_recognizes_legacy'),
    *_tests('test_native_state_filing_contract.StateFilingNativeContractTests',
        'capture_and_publication_checks_cannot_be_replaced',
        'full_record_binds_effective_inputs_and_ordered_identity',
        'older_package_routes_reject_partial_v5_markers',
        'runner_checks_the_combined_identity_before_mutation_and_publish'),
    *_tests('test_native_table_state_runner.TableStateRunnerTests',
        'runner_admits_each_table_state_with_the_record_the_workbook_writes',
        'runner_names_no_state_and_uses_the_shared_batch_gate',
        'runner_refuses_an_unknown_state_and_a_drifted_table'),
    *_tests('test_runner_source_bank.RunnerSourceBankTests',
        'every_solver_formula_column_is_calculated_each_year',
        'every_staged_runner_refreshes_exactly_its_written_source_rows',
        'packaging_reads_the_bank_from_the_workbook_formulas',
        'uneven_or_unread_source_rows_have_no_fixed_schedule'),
    *_tests('test_six_state_registry_native_dispatch.RegisteredNativeRunnerTests',
        'release_receipt_selects_its_runner'),
    *_tests('test_engine_packaging.EnginePackagingTests',
        'a_casing_split_inside_the_old_runner_alone_is_not_a_new_refusal',
        'a_fault_seam_finding_in_the_old_runner_is_refused',
        'default_package_is_the_runner_alone_with_the_same_text',
        'the_engine_flag_comes_from_the_caller_not_the_workbook'),
    *_tests('test_vba_lint.CommandTests',
        'the_old_runner_is_part_of_the_project_checks_and_only_its_casing_is_counted'),
    *_tests('test_risk_ending_residue.EndingBalanceRankTests',
        'runner_compares_the_same_whole_cents'),
    *_tests('test_report_structure.ReportStructureTests',
        'run_and_cancel_remain_distinct_accessible_nonprinting_controls'),
    *_tests('test_engine_skeleton.Sources',
        'no_module_uses_an_identifier_the_old_runner_spells_two_ways'),
    *_tests('test_risk_state_policy.RunnerVersionTests',
        'a_saved_runner_differs_only_in_the_california_literal'),
)
SHEETS_TESTS = (
    *_tests('test_capture_unpaid_chain.CaptureUnpaidChainTests',
        'checked_identities_match_the_generated_formulas', 'consistent_trial_passes',
        'each_link_and_captured_field_is_checked', 'ranked_path_checks_the_unpaid_chain',
        'stale_tail_takes_the_ordered_retry', 'stale_unpaid_tail_is_rejected',
        'unpaid_spending_allows_only_sub_cent_differences'),
    *_tests('test_native_order.OrderedCalculationTests',
        'a_range_resolves_its_internal_dependencies', 'cumulative_index_endpoints_are_both_visible',
        'cyclic_and_unknown_cell_references_do_not_pass',
        'earlier_range_must_recalculate_after_new_cross_sheet_precedent',
        'future_year_rejected_and_previous_year_already_settled',
        'inactive_solver_years_follow_the_model_horizon_and_full_table_width',
        'later_funding_inputs_must_be_calculated_before_their_withdrawal_search',
        'shared_solver_formula_cannot_read_a_future_year_at_its_far_end',
        'state_amounts_cannot_read_the_withdrawal_search', 'trial_expenses_must_reach_the_same_public_input',
        'v4_must_prepare_state_before_using_trial_inputs',
        'year_amounts_are_calculated_before_the_withdrawal_search'),
    *_tests('test_risk_trial_formula_diagnostic.TrialFormulaDiagnosticTests',
        'calc_distinguishes_arithmetic_errors_from_review'),
    *_tests('test_native_filing_candidate.NativeFilingCandidateTests',
        'blank_history_and_authored_rank_formulas_are_allowed',
        'candidate_capture_formula_is_the_real_native_formula',
        'read_only_pairing_accepts_both_input_and_packaged_extensions',
        'reject_guarded_or_forged_capture_and_partial_gates',
        'reject_inexact_selectors_and_formula_backed_facts', 'reject_legacy_wrong_engine_or_nonliteral_markers',
        'reject_record_with_missing_market_settings_chunk', 'reject_results_in_metadata_or_any_stored_column',
        'reject_shortened_assumptions_and_forced_current_status',
        'unreadable_archive_error_does_not_name_the_file'),
    *_tests('test_native_single_profile.SingleNativeProfileTest',
        'cloned_ledgers_share_the_profile_and_keep_filing_separate',
        'live_paths_use_household_state_for_mortgage_and_medical_costs'),
    *_tests('test_native_filing_recovery_check.RecoveryCheckTest',
        'retry_checks_displayed_trial_and_funding_values'),
    *_tests('test_cutover_phase_3m.Readiness',
        'trial_numbers_and_path_counts'),
)
CALIFORNIA_TESTS = (
    *_tests('test_risk_california_policy_parity.CaliforniaParityTests',
        'credit_expectations_follow_the_form_540_steps', 'existing_cases_retain_independent_expectations',
        'legacy_workbook_cannot_count_as_v2_parity', 'new_threshold_cases_isolate_credit_and_surcharge',
        'requested_cases_fail_closed_on_unknown_or_duplicate_name',
        'surtax_cases_zero_every_ordinary_california_rate'),
)
CAPTURE_TESTS = (
    *_tests('test_native_capture_pairs.H2CaptureTests',
        'a_cell_whole_dollar_requests_move_is_named_apart_from_the_h2_cells',
        'a_path_with_no_yielding_sale_may_still_move_by_the_walk', 'a_year_before_the_first_yielding_sale_may_not_move',
        'captured_row_must_equal_the_engine_run', 'h2_trial_is_backed_by_the_undone_run_and_names_the_moved_cells',
        'layout_years', 'summary_cells_may_move_before_the_first_yielding_sale',
        'trial_with_no_yielding_sale_matches_the_worksheet_directly', 'worksheet_must_equal_the_run_with_h2_undone'),
)
HARNESS_TESTS = (
    *_tests('test_native_reuse_profile.ReuseProfileTests',
        'companion_evidence_replays_with_the_extra_runner',
        'macro_partitions_existing_clock_intervals_and_counts_success',
        'overlay_counts_exactly_the_two_existing_calls', 'parse_matches_both_calls_to_one_regular_profile',
        'parse_rejects_invalid_receipts_and_reconciliation', 'zero_partner_calls_require_zero_partner_time'),
    *_tests('test_native_stage_profile.StageProfileTests',
        'candidate_rejects_an_edit_outside_the_vba_project', 'counts_and_exclusive_timing_partition',
        'evidence_binds_source_capture_and_report_timestamp', 'invalid_or_partial_profile_cannot_be_reconciled',
        'overlay_changes_only_the_expected_vba', 'overlay_rejects_absent_or_ambiguous_runner_anchors'),
    *_tests('test_native_guarded_calculation.GuardedCalculationTests',
        'matched_results_reject_mixed_environment_and_reused_batches',
        'overlay_preserves_publication_and_the_existing_ordered_routine',
        'profile_counts_reconcile_to_the_declared_full_scale_fixture',
        'profile_requires_plausible_fallback_counts_and_same_batch',
        'warm_medians_require_three_distinct_replays_in_each_original_session'),
    *_tests('test_native_funding_proof_overlay.NativeFundingProofOverlayTests',
        'ambiguous_and_malformed_quotes_stay_with_the_old_guard',
        'canary_rejects_two_injections_and_restores_the_protected_claim',
        'canary_restores_the_protected_claim_after_a_calculation_error',
        'missing_formula_aborts_before_selection', 'proof_rejects_even_when_old_guard_passes',
        'receipt_and_natural_driver_contract_stay_distinct'),
    *_tests('test_native_funding_proof_package.NativeFundingProofPackageTests',
        'admits_exact_content_fingerprints_for_both_pinned_sizes', 'complete_bank_shape_and_live_claim_mapping',
        'fresh_zip_metadata_cannot_change_the_workbook_identity',
        'package_changes_only_trial_checks_and_preserves_original_cells',
        'pin_rejects_changed_payloads_names_and_duplicate_members',
        'runner_reads_the_result_column_the_witness_writes', 'shift_preserves_qualified_sources_and_text',
        'unpinned_source_and_overlaps_leave_no_output', 'verifier_detects_changes_after_bank_packaging'),
    *_tests('test_native_funding_proof_replay.MatchedFundingReplayTests',
        'rejects_changed_candidate_process_and_saved_predecessor',
        'rejects_mislabeled_capture_or_mismatched_environment',
        'rejects_mismatched_provenance_between_otherwise_valid_arms',
        'rejects_other_scale_or_a_shared_cold_process', 'rejects_receipt_or_saved_batch_disagreement',
        'rejects_unbound_api_receipts', 'replays_files_and_keeps_cold_and_api_metadata_separate'),
    *_tests('test_native_funding_proof_replay.ProofCandidatePackageTests',
        'checks_natural_overlay_and_unmodified_bank_parts'),
    *_tests('test_native_funding_witness_formulas.NativeFundingWitnessFormulaTests',
        'all_local_references_are_acyclic_and_defined_in_the_quote_row',
        'breakpoints_and_quote_dependencies_stay_in_the_aligned_year',
        'disposition_only_refutes_supported_funded_candidates',
        'quote_reads_prefunding_cash_and_previous_year_state', 'rejects_opening_and_beyond_capacity_rows'),
    *_tests('test_native_mac_api_driver.MacDriverTests',
        'a_failed_session_keeps_its_working_copy', 'applescript_checks_paths_and_restores_only_save_alerts',
        'discard_refuses_a_folder_the_harness_did_not_make', 'excel_opens_only_a_copy_inside_its_own_container',
        'failed_open_trust_pid_receipt_or_save_stops_without_retrying',
        'handoff_refuses_a_different_process_after_close',
        'handoff_waits_for_exit_and_times_out_if_excel_stays_running',
        'invalid_package_or_existing_excel_never_opens', 'records_both_arms_with_exact_predecessors',
        'working_copy_must_match_the_immediate_saved_predecessor'),
)


def _named(tests: tuple[str, ...], *names: str) -> tuple[str, ...]:
    """Pick tests from a list by the end of their ID. Each name must end exactly one test."""
    picked = []
    for name in names:
        found = [test for test in tests if test.endswith(name)]
        if len(found) != 1:
            raise ValueError(f'{name} ends {len(found)} tests')
        picked.append(found[0])
    return tuple(picked)


# The tests of the old runner, by what each read in it. A row names a holder only where a test of the engine
# asserts the same behaviour; RUNNER_SOURCE is the rest, and nothing is named for it.
SKELETON, MARKET_WRITE = 'test_engine_skeleton.Sources.', 'test_market_transaction.MarketTransaction.'
PACKAGING, LINT = 'test_engine_packaging.EnginePackagingTests.', 'test_vba_lint.RepositorySourceTests.'
RUNNER_HELD = (
    RetiredTests(
        'Read in the old runner that one run is active at a time and that Cancel and an error leave through one '
        'cleanup, which restores Excel\'s settings. The engine\'s runner is held to the same: a request is claimed '
        'before it can replace the running one, and every exit passes CleanExit, which closes the writer, '
        'restores the Excel state and clears the running and cancel flags. The old cleanup also restored the '
        'trial selector, which is gone.',
        (SKELETON + 'test_a_request_is_claimed_before_it_replaces_the_running_one',),
        _named(RUNNER_TESTS, 'cancellation_cleanup_and_early_failure_keep_explicit_guards')),
    RetiredTests(
        'Read or ran the old runner to show that every result is ready and the assumption record is checked '
        'again before anything is published, and that a refusal leaves the prior batch. The engine\'s writer '
        'checks every block and the current context before it opens a sheet for writing, a direct commit cannot '
        'skip that check, and a cancelled or failed publication leaves the prior batch exactly. The identity '
        'markers these tests forged (schema versions, the trial sheets\' gates) are gone and are not held.',
        (MARKET_WRITE + 'test_preflight_numbers_and_context', MARKET_WRITE + 'test_direct_commit_cannot_skip_preflight',
         'test_live_market.LiveMarketTransaction.test_market_publication_and_recovery'),
        _named(RUNNER_TESTS, 'primary_and_full_path_batches_finish_before_publication',
               'v3_composition_rechecks_before_publish_and_preserves_old_batch',
               'policy_is_validated_before_state_or_publication_writes',
               'runner_checks_the_combined_identity_before_mutation_and_publish',
               'full_runner_rejects_raw_values_without_touching_prior_results',
               'full_runner_rejects_calculated_context_before_taking_over_inspection')),
    RetiredTests(
        'Read in the old runner that a pair count or a seed that is empty or text is refused, not coerced. The '
        'census of the engine reader\'s refusals has a case for each site: a text pair count, a seed or a count '
        'outside its whole numbers, and a logical at Risk_Settings!B5, whose refusal must read "Enter a number '
        'at Risk_Settings!B5". The census runs through the engine in Calc in the four reader steps of the '
        'engine_base_calc job (tests/product_state_receipts.py), which is not a unit test; the two tests named '
        'here hold its cases and the exact refusal it must find. In Calc the workbook\'s market status reads '
        'invalid for a seed that is text, a logical or empty.',
        ('test_reader_refusal_parity.ReaderRefusalCensusTests.test_every_site_has_a_witness_or_a_specific_reason',
         'test_reader_refusal_parity.ReaderProofControls.test_exact_calc_refusal_precedence_and_active_cap_address',
         'test_engine_market_status.Live.test_precedence_and_invalid_equal_value_edits'),
        _named(RUNNER_TESTS, 'empty_and_text_inputs_cannot_be_coerced_to_numeric_seeds_or_counts')),
    RetiredTests(
        'Read in the old runner that the run time is stored as a number and moved by 1,462 days in a workbook on '
        'the 1904 date system. The engine\'s reader makes the same adjustment, once.',
        ('test_calc_binary.MarketDateBridge.test_only_workbook_epoch_is_supplied_by_calc',),
        _named(RUNNER_TESTS, 'run_timestamp_is_numeric_and_handles_either_excel_date_system')),
    RetiredTests(
        'Read in the old runner the proof that lets a flexible path reuse its fixed partner. The engine prices '
        'two pairs with and without reuse and both equal the Python engine.',
        ('test_market_path_run.RecordInCalc.test_pair_reuse_and_full_recalculation_agree',),
        _named(RUNNER_TESTS, 'reuse_requires_a_verified_current_fixed_partner')),
    RetiredTests(
        'Read in the old runner that paths are ranked by whole cents of the ending balance. The rank formulas '
        'of the workbook keep their Calc test, and the engine\'s rank helper equals Python at all three positions '
        'for every batch size.',
        ('test_risk_ending_residue.EndingBalanceRankTests.test_rank_formulas_compare_whole_cents_in_calc',
         'test_engine_market_parity.FixedRanking.test_fixed_codes_match_python_at_all_three_positions'),
        _named(RUNNER_TESTS, 'runner_compares_the_same_whole_cents')),
    RetiredTests(
        'Read in the old runner that it acts only on its own workbook, starts nothing by itself and writes no '
        'formula. In the engine only the reader and the writer reach a sheet, nothing names the active workbook, '
        'sheet or selection or runs code by a text, only the writer changes a sheet, and the document modules '
        'stay empty. The old list of other forbidden words (Shell, CreateObject, SaveAs, Kill, ChDir, '
        'MacScript) is not repeated for the engine.',
        (SKELETON + 'test_only_the_reader_and_the_writer_can_reach_a_sheet_and_nothing_runs_code_by_a_text',
         SKELETON + 'test_only_the_writer_changes_a_sheet',
         PACKAGING + 'test_document_modules_stay_empty_and_references_stay_approved'),
        _named(RUNNER_TESTS, 'run_has_no_automatic_external_or_platform_specific_actions')),
    RetiredTests(
        'Checked the Run and Cancel buttons the old packager drew: two shapes, each with a name, a description '
        'and its own macro, neither printed. The build\'s buttons are held the same way: each has its name and a '
        'description, is shown, does not print, fits its rows and starts one public procedure of the engine\'s '
        'runner.',
        ('test_retired_sheet_readers.CandidateWorkbookTest.test_one_runner_and_the_calculate_button',),
        _named(RUNNER_TESTS, 'run_and_cancel_remain_distinct_accessible_nonprinting_controls')),
    RetiredTests(
        'Packaged the old runner alone and checked that its text in the workbook is its source, and that a '
        'project with other modules than the caller asked for is refused. The engine package holds each listed '
        'module as its own source and nothing else. There is no flag to choose a project by.',
        (PACKAGING + 'test_engine_package_adds_each_module_as_its_own_source',
         PACKAGING + 'test_each_engine_module_is_compared_with_its_own_source',
         PACKAGING + 'test_a_module_outside_the_list_is_refused'),
        _named(RUNNER_TESTS, 'default_package_is_the_runner_alone_with_the_same_text',
               'the_engine_flag_comes_from_the_caller_not_the_workbook')),
    RetiredTests(
        'Held the old runner to the project checks while its own counted casing findings were left out: a call '
        'of the test entry from it was refused, and no engine module could use an identifier it spelled two '
        'ways. No module is left out of the lint now, every module that exists is clean alone and together, a '
        'second casing of an identifier is refused at packaging, and the test entry is reached from one place.',
        (LINT + 'test_no_module_is_excluded_from_the_lint',
         LINT + 'test_every_engine_and_harness_module_that_exists_is_clean',
         PACKAGING + 'test_an_identifier_with_two_casings_is_refused',
         SKELETON + 'test_a_fault_reaches_the_seam_only_from_the_test_entry_point'),
        _named(RUNNER_TESTS, 'a_casing_split_inside_the_old_runner_alone_is_not_a_new_refusal',
               'a_fault_seam_finding_in_the_old_runner_is_refused',
               'the_old_runner_is_part_of_the_project_checks_and_only_its_casing_is_counted',
               'no_module_uses_an_identifier_the_old_runner_spells_two_ways')),
    RetiredTests(
        'Compared the constants of the old runner (field positions, the capacity of 1,000 pairs, the names of '
        'the capture areas) with the layout the Python authors write. The engine\'s row writer declares the '
        'shapes of the same layout, and the build has the stored results under the names the engine writes to.',
        ('test_market_rows.MarketRowsContract.test_shapes_follow_the_release_layout',
         'test_cutover_phase_4.Built.test_stored_layout'),
        _named(RUNNER_TESTS, 'compiler_exports_every_named_capture_area_used_by_runner',
               'ranking_fields_and_release_version_match_the_worksheet_compiler')),
)
RUNNER_SOURCE = tuple(test for test in RUNNER_TESTS if not any(test in row.tests for row in RUNNER_HELD))
TRIAL_NUMBER_TESTS = _named(SHEETS_TESTS, 'test_cutover_phase_3m.Readiness.test_trial_numbers_and_path_counts')
TRIAL_MODEL_TESTS = (
    *RUNNER_HELD,
    RetiredTests(
        'Read the text of the old runner (RunMarketRisk.bas), of its preflight fragments or of the packager '
        'options that fitted them to a formula workbook, or ran that text on a small workbook: how it calculated '
        'and retried the trial sheets, which schema versions and gates of the trial model it admitted, how the '
        'fragments were composed and paired with a workbook, and the refresh schedule read from '
        'Trial_Funding_Calc. Those files, options and sheets are deleted. No test is named as their holder: the '
        'engine admits a workbook by its own reader and context record, which have their own tests, and this '
        'record does not map them one to one.',
        (),
        RUNNER_SOURCE),
    RetiredTests(
        'Entered each of 76 trial numbers at the selector Risk_Trials!B3 and read the path the trial sheets '
        'priced for it and the count of listed paths. The selector and those sheets are gone. The engine '
        'resolves every active trial code of every batch size to its storage position and refuses a code '
        'outside the batch (tests/market_order_probes.py).',
        ('test_engine_market_parity.BatchOrder.test_execution_order_and_storage_positions',),
        TRIAL_NUMBER_TESTS),
    RetiredTests(
        'Checked the trial sheets themselves: the formulas that captured a path from them and reconciled it, the '
        'order in which the old runner calculated them, the candidate checks of a formula variant and the live '
        'trial and funding rows (row 7). The nine sheets and row 7 are gone. The stored results they fed keep '
        'their names, headers and ranks, a completed run of the engine is current with the selected paths of '
        'the Python reference, and each value the build ships equals the Python engine.',
        ('test_cutover_phase_4.Built.test_sheet_set', 'test_cutover_phase_4.Built.test_stored_layout',
         'test_cutover_phase_4.CompletedRun.test_run_is_current_and_figures_hold',
         'test_engine_cutover.Cutover.test_shipped_values_equal_python',
         'test_cutover_phase_3m.Readiness.test_six_cases_hold_on_the_engine_build'),
        tuple(test for test in SHEETS_TESTS if test not in TRIAL_NUMBER_TESTS)),
    RetiredTests(
        'Checked the case tables of a script that built a California formula variant and compared it in Calc '
        'with the Python rule. The build option and the script are deleted. The Form 540 credit steps, the '
        'filing thresholds and the surcharge above $1,000,000 of taxable income keep their tests on the Python '
        'rule. The test of the workbook formula named here before retired in unit K9-5 with that formula; the '
        'engine\'s own credit steps are held for every recorded California year.',
        ('test_risk_california_exemption.CaliforniaExemptionTests.'
         'test_all_filing_thresholds_and_joint_and_separate_reductions',
         'test_risk_state_schedules.RuleTableTests.test_california_steps_are_evenly_spaced_and_carry_their_period',
         'test_risk_state_quote.CaliforniaThresholdTests.test_mental_health_surcharge_starts_above_one_million'),
        CALIFORNIA_TESTS),
    RetiredTests(
        'Held the mode of tests/native_capture_acceptance.py that entered a trial number and compared the '
        'worksheet trial with the engine run with H2 undone, cell by cell, and the helpers that gave a layout '
        'column its year. There is no worksheet trial, so the mode and its helpers are deleted. Nothing holds '
        'them: they compared the trial sheets only.',
        (),
        CAPTURE_TESTS),
    RetiredTests(
        'Checked the Mac desktop harnesses that timed the old runner or replayed its funding proof in Excel. Each '
        'overlaid RunMarketRisk.bas with counters or a witness and packaged the result, so none can run without '
        'that file. The harnesses and their tests are deleted with it. Nothing holds what they measured: they '
        'measured the old runner only.',
        (),
        HARNESS_TESTS),
)
# The retired tests: how many, the test modules gone with them, the SHA-256 of their sorted IDs, and those not
# held. "before" is every test ID under tests/ before this unit, and "added" the tests the unit added that are
# not the new name of a moved test: before - tests + added is the number of tests now, so no other test is gone.
TRIAL_MODEL_COUNTS = {'tests': 159, 'modules': 21,
                      'digest': '59f5664a086b8ad7123548cd23209b8cf4e9a7cd634d3062fed0b73f10ce7a03', 'not_held': 98,
                      'before': 3348, 'added': 19}
# The tests this unit added outside test_cutover_phase_4, whose own tests are all new.
TRIAL_MODEL_ADDED = (
    'test_engine_packaging.EnginePackagingTests.test_a_workbook_without_the_state_sheet_is_refused',
    'test_native_inspection.EngineBuildRestorationTests.test_a_changed_stored_result_or_control_is_refused',
    'test_native_inspection.EngineBuildRestorationTests.test_a_restored_batch_passes_without_an_inspection',
    'test_native_inspection.EngineBuildRestorationTests.test_workbooks_of_two_kinds_are_refused',
    'test_risk_shared_state_editable_layout.SharedEditorLayoutTests.'
    'test_an_engine_build_has_one_path_and_no_trial_relay',
    'test_risk_state_filing_layout.StateFilingLayoutTests.'
    'test_the_gate_without_the_trial_copies_needs_a_workbook_without_the_trial_model',
)
# Test helpers deleted with those tests, each with what it did. No file under tools/ or tests/ imports one.
# Four were manual checks that no test and no CI step ran when this unit began.
RETIRED_HELPERS: dict[str, str] = {
    'california_policy_parity':
        'Built a California formula variant and reconciled it in Calc with the Python rule. Its case tables had '
        'the tests of CALIFORNIA_TESTS.',
    'desktop_funding_proof_replay': 'Replayed two Mac funding-proof runs of the old runner (HARNESS_TESTS).',
    'desktop_guarded_calculation': 'Prepared a Mac experiment that overlaid the old runner (HARNESS_TESTS).',
    'desktop_policy_preflight': 'Packaged a workbook with the old runner and its state-policy fragment (RUNNER_TESTS).',
    'desktop_reuse_profile': 'Timed the old runner\'s two reuse checks in Excel for Mac (HARNESS_TESTS).',
    'desktop_stage_profile': 'Profiled the stages of the old runner in Excel for Mac (HARNESS_TESTS).',
    'florida_policy_parity':
        'A manual check, named only in docs/development/model-contracts.md: it recalculated a Florida formula '
        'pilot in Calc and compared both annual models. It read the trial sheets of that pilot, which no route '
        'builds. Florida owing no state tax is held on the Python engine by '
        'test_risk_state_quote.StateQuoteContractTests.test_florida_and_texas_charge_nothing.',
    'mac_funding_proof_driver': 'Drove a Mac funding-proof session of the old runner through Excel (HARNESS_TESTS).',
    'native_filing_desktop_candidate':
        'A manual helper with no test: it wrote two fictional input sets for the Single v3 desktop check of a '
        'formula candidate packaged with the old runner. No route builds that candidate.',
    'native_funding_proof_overlay': 'Overlaid a funding-quote check on the old runner (HARNESS_TESTS).',
    'native_funding_proof_package': 'Installed a witness bank beside the old runner\'s sheets (HARNESS_TESTS).',
    'native_funding_witness_formulas': 'Generated the witness formulas for that bank (HARNESS_TESTS).',
    'native_order_acceptance':
        'Verified in CI the order in which the old runner calculated the trial sheets; RETIRED has its command '
        'and SHEETS_TESTS its unit tests.',
    'single_native_profile_acceptance':
        'Compared in CI the Single and survivor trials on the trial sheets of a formula variant with the Python '
        'model; RETIRED has its command.',
    'state_filing_preview_acceptance':
        'Recalculated state and household choices of a formula preview in Calc. Its CI command retired in an '
        'earlier unit (RETIRED has the row and the tests that hold its cases); the script stayed as a manual '
        'check and read the preview\'s trial sheets, which no route builds.',
    'texas_annual_preview_acceptance':
        'Compared the Texas, Florida and California calculations of a formula preview in Calc. Its CI command '
        'retired in an earlier unit (RETIRED has the row and the tests that hold its cases); the script stayed '
        'as a manual check of a preview that no route builds.',
}
# Checks that left a file which stays, by file: what it no longer checks and why. Unit K9-5 deleted four files
# this list named, tests/irmaa_return_history_acceptance.py, tests/test_native_single_profile.py,
# tests/report_equivalence.py and tests/test_engine_report_equivalence.py, so their entries went with them
# (FORMULA_MODEL_HELPERS and FORMULA_MODEL_TESTS have what became of each).
TRIAL_MODEL_CHECKS: dict[str, str] = {
    'tests/phase_readiness_acceptance.py':
        'check_trial_numbers is removed: 76 cases entered a trial number at Risk_Trials!B3 and read the path the '
        'trial sheets priced for it. The selector and those sheets are gone. The engine resolves each trial code '
        'and refuses one outside the batch in '
        'test_engine_market_parity.BatchOrder.test_execution_order_and_storage_positions.',
    'tests/test_cutover_phase_3m.py':
        'The block on Engine_State is compared with a draft for its 1,559 formulas and 749 captions; its saved '
        'values are no longer compared with the old home, which the build never holds. '
        'test_cutover_phase_4.Built.test_identity_survives holds the block\'s text.',
    'tests/engine_candidate_workbook.py':
        'The candidate fixture is built from the calculated draft. The old bootstrap reconciled a formula example '
        'with the Python engine and ran model_acceptance.py --release on it; there is no formula example to check.',
    'tests/prepare_report_print.py':
        'The comparison of the workbook\'s old runner with its source (package_macro.verify_project) is removed '
        'from the one function that called it, which checks the source of a report before printing.',
    'tests/multi_state_native_acceptance.py':
        'The pairing of the old runner with its workbook (state_policy_runner.verify_pairing) is removed.',
    'tests/native_excel_acceptance.py':
        'On a workbook without the trial sheets the restoration check compares the run controls and every '
        'stored result field; it has no selector, live row or Trial_Funding_Calc to compare. On the published '
        'v1.7.0 workbook it is unchanged.',
    'tests/shared_state_editable_layout.py':
        'The second input relay, on Trial_Inputs, is checked only where a workbook has that sheet.',
    'tests/native_filing_desktop_acceptance.py':
        'After a retry the script compared the live trial row and the live funding row with their saved captures, '
        'and required a trial selector. Row 7 and the selector are gone.',
    'tests/native_model_acceptance.py':
        'validate_trial is removed: it compared a trial shown on the trial sheets with the Python engine. '
        'compare_years and walk_moves stay.',
    'tests/test_risk_reconcile_shown_run.py':
        'The holder census lists 33 holders of a reconcile route, 8 fewer. Six files are deleted: five scripts '
        '(the California, Florida, state filing preview and Texas preview checks and the Single native profile '
        'check) and tools/native_bootstrap.py. Two stay and hold nothing: native_model_acceptance.py is trimmed '
        'of validate_trial, and native_capture_acceptance.py of the mode that held a worksheet trial, which was '
        'the only holder of the kind "sheet to the cent run". Four wrapped calls and the staged Florida case '
        'went with them.',
    'tests/test_risk_single_profile_workbook_authoring.py':
        'The diagnostic plan has no trial sheet, so the test that it cannot run a trial no longer reads '
        'Trial_Inputs!B70 or two cells of Trial_Projection; it holds that neither plan has a trial sheet.',
    'tests/test_engine_facts_mac.py':
        'The fixture workbook the Mac route sends to Excel holds the engine and harness modules only; the test '
        'expected the old runner beside them.',
    'tests/test_workbook_protection.py':
        'Two tests that edited the trial selector as a sheet\'s entry cell use the entry cell of Path_Ledger. '
        'Risk_Trials has no entry cell.',
    'tests/test_native_state_catalog_runtime.py':
        'Three assertions on the old runner\'s source for the ordered catalog are removed.',
    'tests/test_native_texas_annual_preview.py':
        'The preview\'s readiness names no Trial_Inputs cell, and the old packager\'s refusal of the preview '
        'layout (two cases) is removed with that packager.',
    'tests/test_native_filing_recovery_check.py':
        'Two cases of a missing or changed trial selector are removed from the recovery test that stays.',
    'tests/test_macro_runner_contract.py':
        'Three refusals (a duplicate procedure, a reserved variable name and a reserved parameter name, in four '
        'samples) are given to the declaration audit directly, where the test packaged an old runner that had '
        'them. test_engine_packaging holds the first two at packaging '
        '(test_earlier_protections_apply_to_each_engine_module). The two samples of a reserved parameter name '
        'are held at the audit only, in MacroDeclarationTests of this module.',
    'tests/native_capture_acceptance.py':
        'One mode is left, --codes pairs. The modes that entered trial codes (a list, or all) and held each '
        'worksheet trial to the engine run with H2 undone are removed with compare_h2_rows, engine_rows and the '
        'two year helpers; CAPTURE_TESTS has their tests.',
    'tests/test_engine_packaging.py':
        'Three tests that stay lost the case that named the old runner: a module in the workbook that differs '
        'from the runner\'s source, an engine procedure that takes a public name of the runner, and an '
        'identifier the runner spells another way. Each keeps its case between two engine modules. The test '
        'that each module is packaged as its own source no longer holds the runner\'s text among them.',
    'tests/test_vba_lint.py':
        'The test that the old runner was excluded pinned what the rules would find in it: 53 findings (rule 3: '
        '5, rule 6: 1 at line 247, rule 10: 3, rule 21: 40, and four identifiers spelled two ways), 94 sites '
        'left to review (rule 2: 66, rule 8: 3, rule 9: 14, rule 19: 4, rule 23: 7), and which findings counted '
        'as the old runner\'s own. Those pins are gone with the file; the test now holds that no module is '
        'excluded. The test that every module is clean lints the packaged modules without the old runner '
        'beside them, the command\'s output says "no module" is excluded, and the record\'s sentence that '
        'counted the 40 procedures without a header comment is replaced by the sentence that the runner is '
        'deleted.',
    'tests/test_risk_ledger_fields.py':
        'The census of hand-written ledger coordinates no longer takes an optional Trial_ prefix. Three samples '
        'of the census test name Projection and Checks where they named Trial_Projection and Trial_Checks. No '
        'count of the census changed (683 places).',
    'tests/test_california_release_audit.py':
        'The build script\'s formula options are each refused with its usage text; the audit of a formula '
        'candidate built through them is removed.',
}
# Each product file that still names a removed sheet, with how often. Market_Paths alone is the draft's staging
# sheet for the market identity block (model_plan, native_risk, native_capture and native_results author it,
# engine_candidate moves it and drops the sheet, report_census lists it) or the published v1.7.0 layout that the
# reader and its messages still take (risk_engine/scenario, filing_risk_identity).
REMOVED_SHEET_NAMES: dict[str, dict[str, int]] = {
    'tools/check_workbook_commit.py': {
        'Market_Paths': 3, 'Random_Numbers': 1, 'Trial_Inputs': 1, 'Trial_Cash_Flow': 1, 'Trial_Projection': 1,
        'Trial_Roth_Access': 1, 'Trial_Healthcare': 1, 'Trial_Checks': 1, 'Trial_Funding_Calc': 1},
    'tools/engine_candidate.py': {'Market_Paths': 1},
    'tools/filing_risk_identity.py': {'Market_Paths': 5},
    'tools/market_validation.py': {'Trial_Inputs': 3},
    'tools/model_plan.py': {'Market_Paths': 3},  # one fewer since unit K9-5 removed the formula model's routes
    'tools/native_capture.py': {'Market_Paths': 1},
    'tools/native_results.py': {'Market_Paths': 2},
    'tools/native_risk.py': {'Market_Paths': 3},
    'tools/report_census.py': {'Market_Paths': 1},
    # two more of the second since unit K9-7: the reader takes the state selection inside IFERROR only from a
    # workbook with that sheet, the published v1.7.0 layout
    'tools/risk_engine/scenario.py': {'Market_Paths': 21, 'Trial_Inputs': 4},
}
# The three that name another removed sheet, and why each may.
FORMULA_READERS: dict[str, str] = {
    'tools/check_workbook_commit.py': 'The audit of an engine workbook refuses each of the nine sheets by name.',
    'tools/market_validation.py':
        'The gate of the published v1.7.0 workbook compares the profile and the state with their copies on '
        'Trial_Inputs, and the reader still admits that form. The build writes the gate without them. The '
        'v1.7.0 form goes with the formula reader in unit K9-5.',
    'tools/risk_engine/scenario.py':
        'The reader admits the gate without the trial copies only for a workbook that has no Trial_Inputs sheet, '
        'so it asks for that sheet by name (once in the code and once in its comment). It goes with the v1.7.0 '
        'form in unit K9-5.',
}


# Unit K9-5: the formula model is removed. The built workbook loses Targeting_Calc, and the draft loses the funding
# search, the conversion search and every ledger formula, with the files that authored them and the build options
# that made formula variants. Below is what became of each test, each check inside a kept file and each helper;
# test_cutover_phase_5 holds the lists to the tests that exist. A row names a holder only where that test
# asserts the same rule on the Python or the VBA engine with its own expected values; a rule held in part is
# counted as not held, and its reason says which part is held and where.
KANSAS_CALC = 'test_risk_kansas_state_quote_calc.KansasStateQuoteCalcTests'
MISSOURI_CALC = 'test_risk_missouri_state_quote_calc.MissouriStateQuoteCalcTests'
OREGON_CALC = 'test_risk_oregon_shared_quote_calc.OregonSharedQuoteCalcTests'
DISPATCH_CALC = 'test_risk_state_quote_dispatch_calc.StateQuoteDispatchCalcTests'
QUOTE_CONTRACT = 'test_risk_state_quote_contract.StateQuoteContractTests'
RULES = 'test_state_rules_equivalence.StateRulesEquivalenceTests'
OREGON_BASIS = 'test_oregon_dor_basis.'
OREGON_CHART = 'test_oregon_dor_chart.'
SCHEDULES_REFUSE = ('test_risk_state_schedules.ConstructedOracleTests.'
                    'test_the_schedules_refuse_what_the_state_classes_refuse')
# The Python facts tests of the spouse's Marketplace start age, added with the K9-5 review (FORMULA_MODEL_ADDED).
SPOUSE_START = 'test_risk_facts.SpouseMarketplaceStartTests.'
SPOUSE_START_TESTS = ('test_the_spouse_is_counted_from_the_start_age_and_not_before',
                      'test_the_year_before_the_start_age_has_the_one_person_credit',
                      'test_a_single_plan_ignores_the_start_age')
CELL_BY_CELL = ('test_retired_sheet_readers.CandidateWorkbookTest.'
                'test_candidate_equals_release_except_where_listed')
SHOWN_RECORDS = ('test_risk_reconcile_shown_run.RecordedHouseholdTests.'
                 'test_every_household_reconciles_under_the_cent_rule_and_the_walk_s_moves_are_counted')
FORMULA_MODEL_TESTS = (
    RetiredTests(
        'Recalculated a state\'s formula quote for a year before its schedule starts and expected #N/A, or asked '
        'the Python rule the same. The formula quotes are deleted. The Python engine refuses Kansas and Oregon '
        'in 2025 and Missouri in 2026 by name, and the VBA quote refuses a year before a state\'s first with the '
        'status SharedBeforeFirstYear (test_engine_quote_parity counts the requests both engines refuse with '
        'it). The #N/A of the formula has nothing left to show it.',
        ('test_risk_kansas_tax.KansasTaxTests.test_rejects_unsupported_years_statuses_and_absent_owner_facts',
         SCHEDULES_REFUSE, 'test_risk_shared_state_quote.SharedStateQuoteTests.test_missouri_has_no_2026_chart'),
        (*_tests(KANSAS_CALC, 'a_year_before_the_published_schedule_is_not_priced'),
         *_tests(OREGON_CALC, 'a_year_before_the_published_schedule_is_not_priced'),
         *_tests(MISSOURI_CALC, 'a_year_before_the_chart_is_an_error'))),
    RetiredTests(
        'Recalculated the Kansas and Missouri formula quotes in Calc for their own households and compared each '
        'with the Python rule or a figure worked by hand. The formula quotes are deleted. Not held as a whole. '
        'Held in part: the rules keep their tests on the Python engine (test_risk_kansas_tax, '
        'test_risk_kansas_planning_years, test_risk_missouri_tax, test_risk_missouri_2027_tax, '
        'test_risk_missouri_bracket_forecast, test_risk_missouri_editable_tax, '
        'test_risk_missouri_owner_handoff, test_risk_shared_state_quote), and the VBA quote equals Python on its '
        'recorded years, but on other households. One figure is asserted there: the joint household with one '
        'filer of 65 or older owes 3,845.032 in 2028, priced from the 2027 amounts '
        '(test_risk_kansas_planning_years); that it owes the same in 2027 and in 2040 is not. The other figures '
        'of these households are asserted nowhere: Kansas 2,241.41 on 72,500 in 2027, 1,432.31 with either '
        'Social Security amount in 2030, a zero tax in 2026, the 2060 retirees of both states, the twelve Kansas '
        'and seven Missouri households compared field by field, and Missouri\'s split of wages, deferrals and '
        'HSA between owners.',
        (),
        (*_tests(KANSAS_CALC, 'workbook_matches_the_python_rules', 'published_figures',
                 'retirees_with_income_owe_kansas_tax', 'social_security_is_exempt',
                 'later_years_keep_the_2027_amounts', '2026_prices_a_number'),
         *_tests(MISSOURI_CALC, 'workbook_matches_the_python_rules', 'retirees_with_income_owe_missouri_tax'))),
    RetiredTests(
        'Recalculated the Oregon formula quote at the two rounding edges of 2.5% inflation: the credit of 267 '
        '(266.5 rounds up, with 268 and 266 either side) and the deductions of 5,945 and 2,970. The formula '
        'quote is deleted. The Python engine gives the same amounts at the same index, with and without the '
        'guard.',
        (OREGON_BASIS + 'AnchorTests.test_the_credit_tie_rounds_half_up',
         OREGON_BASIS + 'OrderTests.test_the_credit_adds_the_guard_before_the_half',
         OREGON_BASIS + 'AnchorTests.test_each_amount_rounds_after_the_guard_in_one_order'),
        _tests(OREGON_CALC, 'the_credit_rounds_where_the_python_rules_do', 'the_knife_edges_are_the_decimal_amounts')),
    RetiredTests(
        'Recalculated the Oregon formula quote in Calc for 17 households and 24 chart floors and compared it with '
        'the Python rule, the Oregon reference engine or a figure worked by hand. The formula quote is deleted. '
        'Not held: the Oregon rule keeps its tests on the Python engine (test_oregon_dor_basis, '
        'test_oregon_dor_chart, test_risk_oregon_tax) and the VBA quote equals Python on its recorded years, '
        'but not on these households. Asserted nowhere: 3,576.75 on 47,500 of taxable income in 2026, the zero '
        'tax of a household with only Social Security, the high-income retiree\'s tax above 50,000, the tax at '
        'the floors of 2040, the tax at capped floors in 2105 at 5% inflation, and what Calc\'s own FLOOR '
        'gives with the guard on this host.',
        (),
        _tests(OREGON_CALC, 'workbook_matches_the_python_rules', 'workbook_matches_the_oregon_engine',
               'the_tax_steps_at_each_floor_by_the_band_below', 'published_2026_figures',
               'retirees_with_income_owe_oregon_tax', 'social_security_only_owes_nothing',
               'high_inflation_caps_the_lower_breaks_at_the_top_threshold',
               'the_guard_gives_the_decimal_deduction_on_this_host')),
    RetiredTests(
        'Recalculated the formula quote that priced a state from the shared table for a Florida and a Texas '
        'household and expected zero in every slot. The formula quote is deleted. The Python engine\'s state '
        'schedules price Florida and Texas at zero for five recorded households.',
        ('test_risk_state_schedules.StateLocalTests.test_a_state_with_no_income_tax_is_zero_and_adds_no_change',),
        _tests(DISPATCH_CALC, 'the_table_quote_gives_florida_and_texas_zeros')),
    RetiredTests(
        'Recalculated the formula quote that priced a state from the shared table and compared it with the '
        'per-state formula quotes, slot by slot, or checked its own cells. Both sides are deleted, so the '
        'comparisons have no object. Not held: California with an opening loss equal in every slot to its old '
        'quote; Missouri and Oregon with a positive tax and no California carry; taxable income and tax '
        'following the step columns for every state (the test-side plain pricing asserts the tax identity for '
        'every state and the taxable identity for California only); a blank state or NY giving #N/A and never '
        'a zero tax (the reader refuses an unknown state by cell, and test_state_tax_table recalculates the '
        'selected column for ca only); and a missing input reading a literal zero.',
        (),
        _tests(DISPATCH_CALC, 'the_zero_input_stays_zero', 'the_table_quote_prices_california_as_today',
               'the_table_quote_prices_missouri_and_oregon', 'taxable_income_and_tax_follow_the_step_columns',
               'the_table_quote_refuses_unknown_jurisdictions')),
    RetiredTests(
        'Read the text of the state quote formulas the funding search was written with: which table column a '
        'slot read, that a table quote had its year amounts, that only AGI and the California carry stayed per '
        'state, that the slots matched the Python result fields, that a long or deep formula was refused, and '
        'how a later year of the solver sheet linked a value. The formulas, their slots, the limit check and '
        'the solver sheet are deleted. Not held: each was a property of that text, and no engine has its like. '
        'That only California carries a state capital loss is held on the Python engine for California '
        'against Florida (test_risk_florida_policy) and not for Kansas, Oregon or Missouri.',
        (),
        (*_tests(QUOTE_CONTRACT, 'a_build_with_its_own_index_reads_that_state_column',
                 'a_table_quote_needs_its_year_amounts', 'candidate_authoring_uses_the_versioned_state_quote',
                 'long_or_deep_formulas_are_refused', 'only_agi_and_california_carry_stay_per_state',
                 'release_state_slots_hold_no_state_amounts', 'slots_and_python_result_fields_are_one_list',
                 'state_slots_read_the_selected_table_column', 'the_written_cell_formula_is_checked'),
         'test_risk_state_quote_contract.LocalSourceTests.test_later_years_share_only_the_opening_links')),
    RetiredTests(
        'Recalculated the year amounts the formula rules read from the shared table (Kansas deduction and '
        'exemption; Oregon deduction, credit, floors and caps; Missouri factor, deduction and pension limit; '
        'California indexing) and compared them with Python\'s. The formula rules are deleted. The VBA engine '
        'reads the same table, and every state\'s year policy in VBA equals Python by hex.',
        ('test_engine_state_policy.Calc.test_vba_policy_equals_for_year_by_hex',),
        _tests(RULES, 'year_amounts_match_the_twins')),
    RetiredTests(
        'Compared the formula rules that priced a state from the shared table with the per-state formulas they '
        'replaced, bit for bit in Calc, and read their text for state amounts and for the selected column. '
        'Both sets of formulas are deleted. Not held: the equivalences have no object, and the step identity '
        '(taxable income is AGI less deduction and subtraction, never below zero; tax never above tax before '
        'credit) is asserted for every state only by the test-side plain pricing, not by an engine test.',
        (),
        (*_tests(RULES, 'cases_price_real_tax', 'generic_rules_match_todays_formulas', 'step_columns_add_up',
                 'step_columns_keep_every_bit'),
         *_tests('test_state_rules_equivalence.StateRulesLiteralTests', 'formulas_hold_no_state_amounts',
                 'selected_column_is_column_h'))),
    RetiredTests(
        'Recalculated the California formula quote at twelve edges of the exemption credit in four years and '
        'compared it with Python. The formula quote is deleted. The Python engine\'s schedule of the credit '
        'holds the rule for every recorded California year: the first step half a dollar past the threshold, '
        'one step each 2,500, 6 off per exemption, and zero at the last. test_risk_california_exemption prices '
        'the credit by hand at whole-dollar edges of 2025 and at every filing threshold of 2026. The edges of '
        '2040 at 2.5% and of 2060 at 4% are not priced by their own figures.',
        ('test_risk_state_schedules.RuleTableTests.test_california_steps_are_evenly_spaced_and_carry_their_period',),
        _tests('test_risk_california_credit_steps_calc.CaliforniaCreditStepCalcTests',
               'workbook_and_python_credit_agree_at_every_edge')),
    RetiredTests(
        'Read and recalculated the Roth_Access formulas that drew the conversion layers in order. The ledger '
        'formulas are deleted from the draft. The Python engine\'s layer rule is held on the same two cases: a '
        'draw of all access closes every layer at exactly zero, and a partial draw takes the layers in order. '
        'No VBA test names the case whose shortfall is one rounding unit; the VBA ledger equals Python within '
        'its parity tests.',
        ('test_risk_ending_residue.RothLayerResidueTests.test_a_draw_of_all_access_pays_every_layer_in_full',
         'test_risk_ending_residue.RothLayerResidueTests.test_a_partial_draw_keeps_layer_order'),
        _tests('test_risk_ending_residue.RothLayerResidueTests', 'workbook_layers_use_the_same_breakpoints',
               'calc_calculates_the_compiled_layer_draws')),
    RetiredTests(
        'Recalculated the draft\'s Healthcare and Projection formulas for an Oregon joint and an Oregon single '
        'household with a Marketplace start age of 64 entered for the spouse. The ledger formulas are deleted '
        'from the draft. The Python engine gives the same amounts for the same two households: the spouse is '
        'not counted at 63 (a premium of 10,100 against the one-person benchmark of 11,514) and is counted at 64 '
        '(12,241.20 against 13,261.30), the credit of the year before is the one-person credit, below the '
        'household\'s, and the Single plan ignores the entry. One limit: the VBA facts have no expected value of '
        'their own for a start age above zero; they equal Python for one constructed household with a start '
        'age of 60, by parity only.',
        tuple(SPOUSE_START + name for name in SPOUSE_START_TESTS),
        _tests('test_spouse_marketplace_start.SpouseStartCalculationTests',
               'joint_credit_includes_the_spouse_from_the_start_age', 'single_plan_ignores_the_spouse_start_age')),
    RetiredTests(
        'Compared the premium credit of the draft\'s formula with the Python function on the sheet\'s own '
        'income, premium, benchmark and guideline, for the same households with and without the start age. The '
        'formula is deleted. Not held: there is no formula to compare. The Python function is the engine\'s own '
        'credit, and test_risk_florida_policy prices it by hand (7,505.50).',
        (),
        _tests('test_spouse_marketplace_start.SpouseStartCalculationTests', 'credit_matches_the_python_twin')),
    RetiredTests(
        'Recalculated the formula draft in Calc for each of the six states and read the input gate and every '
        'year\'s state tax. No workflow ran them (they needed R1_RECALCULATE=1). The ledger formulas are deleted '
        'from the draft. Not held: the gate recalculated as OK with 44 plan years for each of the six states, '
        'and the ordinary household admitted at opening ages 40, 62 and 70 and priced to 105 in each state. The '
        'engines price twelve recorded state plans to 105 (test_engine_base_plan_parity), not these households.',
        (),
        (*_tests('test_six_state_admission.PlainEngineAdmissionCalcTests',
                 'every_table_state_is_admitted_through_105'),
         *_tests('test_r1_one_model.OrdinaryHouseholdTests', 'california', 'florida', 'texas', 'kansas', 'oregon',
                 'missouri'))),
    RetiredTests(
        'Recalculated the formula draft in Calc with a state outside the table (NY), a lower-case code (ca) and '
        'a Missouri or Kansas plan opening in 2025, and read the input gate, the market gate and the count of '
        'plan years. No workflow ran them (they needed R1_RECALCULATE=1). The input gate is a formula of the '
        'build, which the pull request checks recalculate in Calc with tests/ordered_inputs_acceptance.py: a '
        'state outside the table (XX) and a lower-case code (ca) each leave no plan year and show the state '
        'tax message, and Missouri opening in 2025 leaves none and shows "State tax rules for MO start in 2027. '
        'Choose an opening year of 2026 or later." Counted as not held because that holder is a workflow script, '
        'which this record cannot name as a test, and two parts have no check: that the market status shows the '
        'same message, and that Kansas is admitted when the plan opens in 2025. The reader refuses an unknown '
        'state by cell.',
        (),
        _tests('test_six_state_admission.PlainEngineAdmissionCalcTests', 'a_state_outside_the_table_is_refused',
               'a_plan_before_the_first_priced_year_is_refused')),
    RetiredTests(
        'Recalculated or read the payroll column of the formula draft: the selected state\'s rates from the '
        'shared table for a working year, and California SDI alone in a build without the table. The formula '
        'and the build without the table are deleted. The Python rule is held against the Oregon reference '
        'engine, the table\'s rows are held to the rule, and the Python engine charges California SDI, nothing '
        'in Florida, and Oregon transit and capped Paid Leave. Two limits, as in RETIRED_TESTS and LAW_CASES: '
        'no test prices the retired household (opening at 40, wages of 400,000) or a year after 2027, and no '
        'VBA test prices an Oregon household with wages.',
        ('test_state_payroll.OregonTwinTests.test_twin_matches_the_reference_engine',
         'test_state_payroll.OregonTwinTests.test_table_rows_come_from_the_twin',
         'test_risk_shared_state_quote.SharedStateQuoteTests.test_oregon_charges_transit_and_capped_paid_leave',
         'test_risk_florida_policy.FloridaPolicyTests.test_single_wages_keep_federal_tax_and_exclude_state_charges',
         'test_risk_florida_policy.FloridaPolicyTests.test_two_earners_keep_each_social_security_wage_cap'),
        (*_tests('test_state_payroll.PayrollFormulaTests', 'plain_engine_reads_the_table',
                 'builds_without_the_table_keep_california_sdi'),
         *_tests('test_state_payroll.PayrollCalcTests', 'payroll_matches_the_twin',
                 'oregon_caps_paid_leave_and_charges_transit'))),
    RetiredTests(
        'Held the build options that made formula variants of the draft: that each was explicit, excluded the '
        'others and could not run the old market trial, and what a Single variant wrote on Roth_Access and '
        'Healthcare. The options and the variants are deleted: the compiler has one route and refuses any '
        'other option. Not held: there is no variant to hold. Of the Single variant\'s rules, the Python facts '
        'equal the saved v1.7.0 cells of 14 Single households (test_risk_facts), and no test names the '
        'two-year Medicare lookback across a change of profile.',
        (),
        (*_tests('test_risk_single_profile_workbook_authoring.SingleProfileWorkbookAuthoring',
                 'single_diagnostic_is_absent_from_default_build', 'solo_account_and_healthcare_behavior',
                 'diagnostic_cannot_run_the_legacy_native_trial'),
         *_tests('test_native_single_profile.SingleNativeProfileTest',
                 'annual_verification_cannot_publish_the_incomplete_context'),
         *_tests('test_native_state_catalog_runtime.StateCatalogRuntimeTests',
                 'runtime_is_distinct_from_the_preview_and_other_writers'),
         *_tests('test_native_state_filing_authoring.StateFilingAuthoringTests',
                 'both_combined_modes_are_explicit_and_exclude_legacy_modes'),
         *_tests('test_native_texas_annual_preview.TexasAnnualPreviewTests',
                 'preview_mode_is_explicit_and_cannot_enable_a_runner'),
         *_tests('test_risk_workbook_policy_authoring.WorkbookPolicyAuthoringTests', 'compiler_defaults_to_legacy'))),
    RetiredTests(
        'Read the text of the Oregon-only formula quote for the guard before each rounding, and of the shared '
        'formula rules for the bracket tax and the band below a floor. The formulas are deleted. The Python '
        'engine holds the same rules by value: the guard is added before the division and before the half, the '
        'band below owns a floor, and the quote is the reference at every floor of 2026, 2027 and 2060.',
        (OREGON_BASIS + 'OrderTests.test_the_guard_is_added_before_the_division',
         OREGON_BASIS + 'OrderTests.test_the_credit_adds_the_guard_before_the_half',
         OREGON_CHART + 'ChartTests.test_the_band_below_owns_the_floor',
         OREGON_CHART + 'ReferenceTests.test_the_quote_is_the_reference_at_every_floor'),
        (*_tests(OREGON_BASIS + 'GuardFormulaTests', 'the_legacy_twin_adds_the_guard_before_each_rounding'),
         *_tests(OREGON_CHART + 'FormulaTests', 'the_bracket_tax_adds_the_roundings_below_the_owner',
                 'the_legacy_twin_rounds_each_band_after_the_guard'))),
    RetiredTests(
        'Read the text of the shared formula rules for how every state\'s year amounts and band taxes were '
        'rounded from the table: the guard added once before the division, and each band rounded to the dollar '
        'only where the table switches it on. The formulas are deleted. Not held: the Python engine holds '
        'Oregon\'s rounding by value (test_oregon_dor_basis, test_oregon_dor_chart), but no engine test asserts '
        'that the other five states round with no guard and no band rounding, which the one formula showed '
        'for every column. Held in part: test_risk_state_quote_baseline holds the engine\'s price of every '
        'recorded state case (California, Florida, Texas and Kansas, 1,096 rows) to a record priced without '
        'either, so a band rounded to the dollar there would move a recorded price; Missouri has no such record.',
        (),
        (*_tests(OREGON_BASIS + 'GuardFormulaTests', 'every_indexed_year_amount_adds_the_guard_before_it_divides'),
         *_tests(OREGON_CHART + 'FormulaTests',
                 'each_band_rounding_reads_the_switch_and_the_guard_and_rounds_a_half_up'))),
    RetiredTests(
        'Recalculated the formula draft for the twelve recorded state cases and held the result to the record, '
        'then held the Python engine to the recalculated workbooks under the cent rule. The draft has no ledger '
        'formula to recalculate. The Python engine reconciles the same twelve records, among 52 households, '
        'under the cent rule with the same count of values the walk moves in each, and the VBA engine equals '
        'Python on the twelve plans. No fresh recalculation of a formula workbook is left, by design.',
        (SHOWN_RECORDS, 'test_engine_base_plan_parity.BasePlanParity.test_base_plan_end_state'),
        (*_tests('test_shared_state_baseline.RecalculatedBaselineTests',
                 'this_checkout_reproduces_every_recorded_figure'),
         *_tests('test_shared_state_baseline.PythonEngineTests',
                 'python_reconciles_every_recorded_year_of_the_twelve_baselines'))),
    RetiredTests(
        'Ran tools/run_risk.py with one money input a dollar above the cap and expected it to stop with the '
        'status. The command-line tool is deleted. The status text and the reader\'s refusal of the same file '
        'by cell are held; the exit code and the words "Risk analysis stopped." went with the tool.',
        ('test_risk_input_cap.RuleTests.test_the_status_names_the_field_the_value_and_the_cap',
         'test_risk_input_cap.ReaderTests.test_load_scenario'),
        _tests('test_risk_input_cap.SurfaceTests', 'the_python_run_stops_with_the_status')),
    RetiredTests(
        'Tested tools/run_risk.py, tools/prepare_native_cache.py and the snapshot writer of '
        'tools/risk_workbook.py: the Python command that ran the market analysis on a formula workbook and '
        'wrote its results into a copy. All three are deleted; the engine workbook runs the analysis itself. '
        'Not held, and nothing is left to hold for most: the snapshot changed only its own sheet and cleared '
        'rows past the horizon, refused explicit state inputs in the old format, wrote -0 as 0 and refused a '
        'subnormal; the command never replaced an output file and refused a workbook open in an office '
        'program; the cache copy encoded only the compared record and refused a record that differed in letter '
        'case, and refused the engine\'s completed run; and a year that needs review stopped the command with '
        'no output. The review message of tools/risk_engine/annual.py said "No year of this run is shown or '
        'saved.", which was the tool\'s behaviour; it now says that the earlier years are kept and no later one '
        'is computed, and test_risk_funding_direct holds those words.',
        (),
        (*_tests('test_risk_workbook.RiskWorkbookTests', 'snapshot_preserves_other_parts_and_clears_prior_horizon',
                 'legacy_snapshot_format_rejects_explicit_state_inputs',
                 'snapshot_writer_checks_raw_state_formula_before_assumptions', 'publish_does_not_replace_output',
                 'refresh_rejects_an_office_owner_lock'),
         *_tests('test_risk_workbook.NativeRiskRecalculationTests',
                 'untagged_workbook_keeps_the_original_calculation_input',
                 'native_cache_encoding_preserves_the_prior_run_and_rejects_corruption'),
         *_tests('test_native_cache.NativeCacheTests', 'only_compared_capture_fields_are_encoded',
                 'case_change_in_last_stress_prevents_publication'),
         *_tests('test_decision_layout.DecisionLayoutTests', 'saved_example_can_prepare_a_scenario_calculation_copy'),
         *_tests('test_cell_numbers.Writers',
                 'the_risk_snapshot_writes_negative_zero_as_zero_and_refuses_a_subnormal'),
         *_tests('test_risk_funding_direct.ReviewTests', 'the_python_run_publishes_nothing_and_says_so'))),
    RetiredTests(
        'Checked helpers of the two calculation sheets and of the Calc recalculation of the formula draft: that '
        'the guide columns of Funding_Calc and Targeting_Calc sat past every candidate column, that the capture '
        'of all twelve cases used the default worker count, and that the recalculation test accepted a listed '
        'move. The sheets and the capture are deleted. Not held: there is nothing left to hold.',
        (),
        (*_tests('test_report_structure.ReportStructureTests', 'solver_guides_sit_past_every_candidate_column'),
         *_tests('test_shared_state_baseline.WorkerCountTests', 'capture_all_uses_the_default_worker_count'),
         *_tests('test_baseline_diff.StateComparisonTests', 'the_calc_test_accepts_a_listed_move'))),
    RetiredTests(
        'Recalculated the formula draft in Calc for each of 13 plans (the example and the 12 state plans), wrote '
        'the ledger it priced into the engine build as values, recalculated the build with its macros off, and '
        'compared the saved value of each of the 22,725 report formulas both workbooks hold, with the 1,210 '
        'slots of the comparison sheet (B13, in the pull request checks and as the nightly suite '
        'report-equivalence). The draft prices no ledger now, so there is no second set of report values to '
        'compare. Not held, and two things are unheld now. One: the saved report values of Annual Detail, '
        'Report_Data, Planning Metrics, Asset_Allocation, Income_Targeting and Summary on the 12 state plans, '
        'which no test evaluates. Two: whether a report formula reads a cell the engine writes as a value the '
        'way it read a formula result (a blank against "", text against a number, -0) on any plan but the '
        'example. What still evaluates report values: tests/model_acceptance.py --release with '
        'dashboard_acceptance checks identities on the built example only; tests/example_pdf_acceptance.py '
        'holds 324 Summary cells and 244 chart values of that one plan; test_engine_shown_verdict holds four '
        'cells on four plans against Python, with an altered formula found; and '
        'tests/report_formula_acceptance.py holds 28 amounts on synthetic workbooks. The text of each formula '
        'is compared by test_candidate_equals_release_except_where_listed, cell by cell, with the draft: unchanged '
        'or in one of the listed forms (the same formula inside the gate, the stored plan shape, the repaired '
        'formulas). The same source authors that draft and the build, so this is a text check and is no longer '
        'anchored to an independent formula model.',
        (),
        _tests('test_engine_report_equivalence.ReportEquivalence', 'kept_sheets_equal')),
    RetiredTests(
        'Held that the 30 market checks and the two repaired formulas of the build are those the reviewed '
        'helpers give from the formula before, and that any other formula in their place is refused. The cell '
        'by cell comparison holds the same: it computes each repair from the draft\'s formula and takes no '
        'other text at those cells.',
        (CELL_BY_CELL,),
        _tests('test_engine_report_equivalence.Controls', 'only_the_reviewed_market_helpers_are_additions')),
    RetiredTests(
        'Tested the controls of that comparison and of its nightly suite: its formula scope and counts, the '
        'saved market checks and targets it required, that no rounding, coercion or gate was an exception, the '
        'transfer of the comparison ledger with its signed zeros and true blanks, the statuses it took, the '
        'refusal of an omitted or repeated plan, and the suite\'s counting of each plan\'s receipt. The '
        'comparison is deleted (tests/report_equivalence.py, its Basic driver and the suite). Not held: there '
        'is nothing left to hold.',
        (),
        (*_tests('test_engine_report_equivalence.Controls', 'formula_scope_includes_market_and_replaced_details',
                 'new_market_checks_are_separate_from_paired_formulas',
                 'market_checks_and_targets_are_real_saved_values', 'no_rounding_coercion_or_gate_exceptions',
                 'all_conversion_positions_and_provenance',
                 'only_verified_signed_zero_and_true_blanks_change_on_transfer',
                 'zero_witness_requires_the_measured_slot_and_exact_prepared_literal',
                 'missing_chunks_do_not_count_as_equal_withheld_results', 'short_status_requires_reconciliation',
                 'custom_result_uses_the_release_status_labels', 'omitted_or_repeated_case_does_not_close_matrix'),
         *_tests('test_nightly_reports.Equivalence', 'matrix_includes_literal_tail_and_named_changes',
                 'release_pair_and_fresh_per_case_reports', 'cannot_replace_a_named_exception_or_drop_a_slot',
                 'real_differences_and_signed_zero_transfers_stay_visible',
                 'other_writer_zeros_are_named_and_never_exempt_read_changes',
                 'absent_live_result_cannot_be_a_pass'))),
)
# The retired tests: how many, the test modules gone with them, the SHA-256 of their sorted IDs, and those not
# held. "before" is every test ID under tests/ before this unit, and "added" the tests the unit added that are
# not the new name of a moved test: before - tests + added is the number of tests now, so no other test is gone.
FORMULA_MODEL_COUNTS = {'tests': 113, 'modules': 10,
                        'digest': 'ffa17586befef6ac91ed7a25283102aae5840fbfd861ce476fc23d7398174772', 'not_held': 90,
                        'before': 3208, 'added': 13}
# The tests this unit added outside test_cutover_phase_5, whose own tests are all new: the three that hold the
# spouse's Marketplace start age on the Python engine.
FORMULA_MODEL_ADDED: tuple[str, ...] = tuple(SPOUSE_START + name for name in SPOUSE_START_TESTS)
# Unit K9-6 split the long formulas. It retired no test and moved none: "before" is every test ID under tests/
# before it, and "added" its own tests in test_cutover_phase_6, so before + added is the number of tests now.
LONG_FORMULA_COUNTS = {'before': 3108, 'tests': 0, 'added': 15}
# Unit K9-7 held every IFERROR to one rule. It retired no test and moved none: "before" is every test ID under
# tests/ before it, and "added" its own tests, so before + added is the number of tests now.
IFERROR_COUNTS = {'before': 3123, 'tests': 0, 'added': 24}
# The tests this unit added outside test_cutover_phase_7, whose own tests are all new: each layout takes its own
# text of the active state, Inputs!B136, in the Python reader and in the layout check.
IFERROR_ADDED: tuple[str, ...] = (
    'test_risk_state_filing_layout.StateFilingLayoutTests.test_each_layout_takes_its_own_state_selection_only',
    'test_risk_shared_state_editable_layout.SharedEditorLayoutTests.test_each_layout_takes_its_own_state_selection_only')
# The closeout of the cutover (task cp3-k9) retired the tests of one cutover check that had gone stale, and put
# every cutover check module into the workflow (ADDED). Until then no workflow step, hook or task ran 45 of the
# 49 check modules, so the stale check was not seen. Nothing holds the retired tests, and they are counted as
# not held: each checked the route to the cutover, which is done, and no behaviour of the workbook. A second
# stale check, the trace of a report's conditional format in check_retirement_paths, is not retired: its one
# failing test was retargeted to the chain the tracer follows now.
CLOSEOUT_TESTS = (
    RetiredTests(
        'Checked a census of the Python sources made before the cutover (tests/cutover/dependency_inventory.py, '
        'with dependency_routes.py and holder_challenges.py): which file imported or reached the modules that '
        'units K9-4 and K9-5 were to delete, the commands of the build script, and which test held a reconcile '
        'route. Those modules and routes are deleted, so the census describes a tree that is gone: six of the '
        '17 tests failed on this tree (the build script\'s commands changed and it no longer names '
        'engine_candidate.py, and two pinned counts no longer matched: 30 declared holders for 39, and 5 '
        'reconcile sites under tests/ for 16) and nothing ran them. The census was a disposable preview by its '
        'own text, never a freeze. Not held: there is no source left for it to read. What replaced it is the '
        'record in this file, held by test_cutover_phase_3 to test_cutover_phase_7, and the holder census of '
        'test_risk_reconcile_shown_run.HolderCensusTests.',
        (),
        (*_tests('check_dependencies.Challenge', 'routes', 'script_and_late_access', 'dynamic_module_registry',
                 'evidence_roundtrip', 'graph_mutants', 'wrapper_scope', 'wrapper_must_execute_and_use_the_walk',
                 'single_profile_needs_an_independent_first_sale_check', 'delegated_reconciliation',
                 'declared_holders', 'divergence_controls', 'distinct_sites'),
         *_tests('check_dependencies.RouteReview', 'diagnostic_sibling', 'current_dynamic_and_command_routes',
                 'unlisted_and_aliased_holders', 'effective_reach_and_openings', 'missing_or_retargeted_routes'))),
)
# The retired tests: how many, the check modules gone with them, the SHA-256 of their sorted IDs, and those not
# held. "before" is every test ID under tests/ before the closeout, and "added" the tests it added: before - tests
# + added is the number of tests now, so no other test is gone.
CLOSEOUT_COUNTS = {'tests': 17, 'modules': 1,
                   'digest': '5ab12568eeb83f2e0bd7eb76e8450e0bf5602d570f3813053a3182bdd6308091', 'not_held': 17,
                   'before': 3147, 'added': 11}
# The tests the closeout added.
CLOSEOUT_ADDED: tuple[str, ...] = (
    'test_workbook_budget.TrackedWorkbookTests.test_the_plan_ceilings_hold_on_a_fresh_build',
    'test_workbook_budget.TrackedWorkbookTests.test_no_budget_block_exceeds_a_plan_ceiling',
    'test_engine_cutover.Cutover.test_result_rows_have_a_fixed_height',
    'test_engine_cutover.Cutover.test_the_result_sheet_states_the_rows_it_holds',
    'test_engine_cutover.Cutover.test_the_run_limit_follows_the_measured_time',
    'test_engine_cutover.Cutover.test_every_cutover_check_is_run',
    'test_engine_cutover.Cutover.test_the_closeout_count_closes',
    'test_native_shared_state_verify.SharedStateVerifyTests.test_a_blank_the_engine_leaves_is_read_and_any_other_is_refused',
    'test_native_shared_state_verify.SharedStateVerifyTests.test_a_filled_cell_at_an_engine_blank_is_still_read',
    'test_risk_scenario.ScenarioWorkbookTests.'
    'test_the_published_layout_refuses_a_blank_in_a_field_an_engine_run_leaves_blank',
    'test_retired_sheet_readers.CandidateRulesTest.test_a_build_that_cannot_run_calc_is_a_missing_candidate',
)


class TaskCount(NamedTuple):
    """The tests one task after the closeout added and retired.

    ``added`` and ``gone`` are how many. ``modules`` are the test modules it adds, whose tests are its own but for
    those another record names; ``tests`` are the tests it adds to any other module; ``retired`` are the tests it
    retires, each row with its reason and what holds it.
    """

    task: str
    added: int = 0
    gone: int = 0
    modules: tuple[str, ...] = ()
    tests: tuple[str, ...] = ()
    retired: tuple[RetiredTests, ...] = ()


# Milestone L05 (checkpoint CP4) stages inputs, ledger fields and law source blocks that no rule uses yet. Each of
# its tasks has one record here, in its own place. A task that adds or retires a test fills its own record and
# changes no other line, so two branches that each fill theirs merge without a conflict.
# test_cp4_gate.Record.test_the_count_of_tests_closes holds each record, and tests_now() carries the count to the
# five count checks of the cutover.
CP4_L0 = TaskCount('cp4-l0', added=16, modules=('test_cp4_gate',))

# The input rows and the layout.
CP4_L1A1 = TaskCount('cp4-l1a1', added=25, modules=('test_ordered_inputs',))

# The status, checks and notes of the input rows.
CP4_L1A2 = TaskCount('cp4-l1a2', added=7, modules=('test_new_inputs_inactive',), tests=(
    'test_ordered_inputs.Validation.test_each_rule', 'test_ordered_inputs.Chain.test_readiness',
    'test_ordered_inputs.Status.test_status_column', 'test_ordered_inputs.Notes.test_notes'))

# Both engines read the inputs.
CP4_L1B = TaskCount('cp4-l1b', added=15, gone=3, tests=(
    'test_ordered_inputs.Reader.test_staged_rows_are_wired',
    *_tests('test_new_inputs_inactive.Wired', 'every_value_keeps_every_figure', 'every_value_moves_the_fingerprint',
            'identity_versions', 'blank_is_not_zero', 'refusals_agree', 'single_plans_use_dormant_values',
            'no_rule_reads_a_staged_input', 'replaced_caches_load_the_same',
            'a_row_added_to_the_blanks_is_blank_in_both_engines', 'a_saved_value_that_differs_is_refused'),
    *_tests('test_new_inputs_inactive.Controls', 'a_value_that_reaches_a_rule_is_seen', 'a_blank_read_as_zero_is_seen',
            'a_key_left_out_is_seen', 'a_rule_that_names_a_row_is_seen')), retired=(
    RetiredTests(
        'They held that no reader takes a staged input. Both engines read each one now, and what stays true is that no '
        'value of it moves a figure.',
        ('test_ordered_inputs.Reader.test_staged_rows_are_wired',
         'test_new_inputs_inactive.Wired.test_every_value_keeps_every_figure',
         'test_new_inputs_inactive.Wired.test_no_rule_reads_a_staged_input',
         'test_policy_h7_a.Movement.test_unused_inputs_change_no_figure'),
        ('test_ordered_inputs.Build.test_no_value_reaches_the_reader',
         'test_new_inputs_inactive.Placed.test_no_reader_sees_a_staged_value',
         'test_new_inputs_inactive.Controls.test_a_wired_row_is_seen')),))

# The ledger fields.
CP4_L2A = TaskCount(
    'cp4-l2a', added=15, modules=('test_new_fields_inactive',),
    tests=('test_risk_ledger_fields.RegistryTests.test_current_columns_and_headers_are_row_4_of_the_authored_workbook',))

# The law source blocks. Its test that no rule reads a block names, since cp5-h7-a, the rules that do.
CP4_L2B = TaskCount('cp4-l2b', added=11, tests=tuple(f'test_new_fields_inactive.{name}' for name in (
    'Tables.test_blocks_are_registered', 'Tables.test_the_law_block_and_state_table_do_not_move',
    'Tables.test_values_are_the_sources', 'Tables.test_only_the_named_rules_read_a_block', 'Tables.test_table_ids_resolve',
    'Tables.test_both_engines_read_and_ignore', 'Tables.test_a_source_value_moves_the_fingerprint_only',
    'Tables.test_the_saved_reader_hashes_the_figures',
    'Record.test_the_cp4_record_states_the_counts', 'Controls.test_a_broken_block_is_seen',
    'Controls.test_a_reader_of_a_block_is_seen')))

# Milestone L06: the independent references for the policy units.
CP5_H6_2 = TaskCount('cp5-h6-2', added=9, modules=('test_policy_h6_2',))

# The CP4 gate ends and the policy movement chain takes its place. The first policy unit changes figures on purpose,
# so no test may compare this tree's engine or build with a record of an earlier one any more; the chain compares
# them with the last record and the moves each unit filed. The comparisons of one record with the next all stay.
# policy_moves.CP4_TOOLS names the last tools tree before a rule changed; every retired comparison is in commit 7e309e75.
_CHAIN = 'test_policy_h7_a.Movement.test_chain_is_the_engine_now'
_CHAIN_SEES = 'test_policy_h7_a.Chain.test_one_figure_out_of_place_is_seen'
_CENT = 'test_policy_h7_a.Chain.test_another_machine_compares_market_figures_to_the_cent'
_STEPS = {'ls': 'or2', 'or2': 'or1', 'or1': 's4', 's4': 's3', 's3': 's2', 's2': 's1c'}
CP5_H7_A = TaskCount('cp5-h7-a', added=39, gone=39, modules=('test_policy_h7_a',), tests=(
    'test_engine_conversion_parity.Offline.test_both_engines_get_one_plan',
    *(f'test_risk_{stage}_record.RecordTests.test_the_{earlier}_price_paths_with_the_{stage}_movement_are_the_record'
      for stage, earlier in _STEPS.items())), retired=(
    RetiredTests(
        'They held the engine of this tree to the stage LS record and the build to the CP3 record. The chain holds the '
        'same plans, market runs, readings of the example, formulas, literals, looks, names and engine modules.',
        (_CHAIN,),
        ('test_cp4_gate.Engine.test_base_plans_are_the_ls_record', 'test_cp4_gate.Engine.test_market_is_the_ls_record',
         *_tests('test_cp4_gate.Example', 'base_view_is_the_record', 'inputs_read_are_the_record', 'market_run_is_the_record',
                 'cp3_digest_survives'))),
    RetiredTests(
        'They accepted a change of the build only if a task of L05 declared it. A policy unit names its edits by hand.',
        (_CHAIN, 'test_policy_h7_a.Movement.test_only_the_named_edits'),
        ('test_cp4_gate.Record.test_declared_lists_hold_only_what_a_task_may_declare',
         'test_cp4_gate.Engines.test_vba_modules_differ_only_as_declared',
         *_tests('test_cp4_gate.Build', 'untouched_sheets_keep_every_formula', 'moving_sheets_differ_only_as_declared',
                 'names_and_labels'))),
    RetiredTests(
        'It entered each staged input and law block and compared with the CP3 record. The chain does so for those no rule '
        'uses yet, against the plan with none entered.',
        ('test_policy_h7_a.Movement.test_unused_inputs_change_no_figure',),
        ('test_cp4_gate.Staged.test_every_staged_value_keeps_every_figure',)),
    RetiredTests('It planted moves for the comparisons above. The chain has its own.',
                 (_CHAIN_SEES, 'test_policy_h7_a.Chain.test_a_move_that_does_not_fit_is_refused'),
                 ('test_cp4_gate.Controls.test_each_planted_move_is_seen',)),
    *(RetiredTests(
        f'They ran this tree\'s engine put back to stage {stage.upper()}. What one record holds of the next is still compared.',
        (_CHAIN, _CENT, f'test_risk_{stage}_record.RecordTests.test_the_{earlier}_price_paths_with_the_{stage}_movement_are_the_record'),
        (f'test_risk_{stage}_record.MarketTests.test_the_engine_is_the_record',
         f'test_risk_{stage}_record.MarketTests.test_the_{earlier}_price_paths_with_the_{stage}_movement_are_the_record',
         f'test_risk_{stage}_record.ElsewhereTests.test_the_engine_keeps_every_outcome_and_each_ending_to_the_cent'))
      for stage, earlier in _STEPS.items()),
    RetiredTests(
        'They counted what the cap on money inputs refuses while the stage S2 engine ran every population. The chain runs '
        'the same populations, and a refusal stops it.',
        (_CHAIN,),
        tuple(f'test_risk_s2_record.CapTests.test_{name}' for name in (
            'no_population_has_a_refusal', 'runs_another_module_kept_are_run_and_counted_again',
            'a_population_with_no_value_checked_stops_the_runs'))),
    RetiredTests(
        'They ran this tree\'s engine at each precision stage against the stage files. The files are still recounted and '
        'carried from record to record.',
        (_CHAIN, 'test_risk_precision_moves.FileTests.test_every_count_is_recounted_from_the_files',
         'test_risk_precision_record.RecordTests.test_the_v170_records_with_the_movement_sections_are_the_record'),
        ('test_risk_precision_record.RecordTests.test_the_engine_gives_the_record_with_any_later_sections',
         'test_risk_precision_moves.EngineTests.test_the_engine_at_each_stage_is_the_record_with_the_moves_so_far',
         'test_risk_precision_moves.EngineTests.test_each_filed_market_population_moves_as_its_file_says',
         'test_python_baseline.MovementTests.test_the_ledger_and_every_funding_result_are_the_v170_record_with_the_counted_moves',
         'test_python_baseline.MovementTests.test_with_the_v170_arithmetic_put_back_every_number_is_bit_identical_to_v170')),
))
CP5_H7_B = TaskCount('cp5-h7-b', added=17, modules=('test_policy_h7_b',))
CP5_C1 = TaskCount('cp5-c1', added=31, modules=('test_policy_c1',))
CP5_H5A = TaskCount('cp5-h5a', added=25, gone=2, modules=('test_policy_h5a',), retired=(
    RetiredTests(
        'They held the copy of the v1.7.0 surcharge formula in the written view. The view now takes the tier and the amounts '
        'from the rule the year ran on, and the copy is deleted with its rounding.',
        ('test_policy_h5a.Rule.test_tier_edges_2027', 'test_policy_h5a.Rule.test_half_ties',
         'test_policy_h5a.Written.test_the_shown_amounts_agree'),
        _tests('test_engine_written_view.FormulaBranchTests', 'round_is_half_away_from_zero',
               'irmaa_tier_is_strictly_above_each_bound')),
))
CP5_H5B = TaskCount('cp5-h5b', added=32, modules=('test_policy_h5b',), tests=(
    'test_audit_cases.Record.test_the_refused_cases_are_those_this_release_refuses',
    'test_audit_cases.Schema.test_a_refusal_names_its_unit_its_words_and_whole_returns_of_0'))
CP5_H4_1 = TaskCount('cp5-h4-1', added=28, modules=('test_policy_h4_1',))
CP5_H4_2 = TaskCount('cp5-h4-2', added=22, modules=('test_policy_h4_2',))
CP5_H4_3 = TaskCount('cp5-h4-3', added=26, modules=('test_policy_h4_3',))
CP5_H4_4 = TaskCount('cp5-h4-4', added=34, modules=('test_policy_h4_4',))
CP5_H4_5 = TaskCount('cp5-h4-5', added=41, modules=('test_policy_h4_5',))
CP5_H1_1 = TaskCount('cp5-h1-1', added=25, modules=('test_policy_h1_1',), tests=(
    'test_audit_cases.Schema.test_a_refused_claim_age_has_its_words_and_no_twin',))
CP5_H1_2 = TaskCount('cp5-h1-2', added=45, gone=1, modules=('test_policy_h1_2', 'test_social_security'), retired=(
    RetiredTests(
        'It held that no rule uses the claim age of a spouse yet. The spouse has a benefit from that age on now, and an amount of 0 '
        'still moves nothing.',
        ('test_policy_h1_2.Rule.test_own_claim_year_and_index', 'test_policy_h1_2.Rule.test_single_ignores_spouse'),
        ('test_policy_h1_1.Rule.test_no_rule_uses_the_spouse_age_yet',)),
))
CP5_H1_3 = TaskCount('cp5-h1-3', added=36, modules=('test_policy_h1_3',))
CP5_H1_4 = TaskCount('cp5-h1-4', added=46, modules=('test_policy_h1_4',))
CP5_H1_5 = TaskCount('cp5-h1-5', added=23, modules=('test_policy_h1_5',), tests=(
    'test_social_security.Rule.test_h1_5_split',
    'test_engine_quote_parity.MissouriOffline.test_the_vba_quote_is_pythons_on_the_constructed_missouri_years',
    'test_risk_state_schedules.LocalValueTests.test_a_missouri_couple_with_no_income_pays_nothing'))

# The deduction for people aged 65 or over inside the quote. The next record puts it in the plans.
CP5_M1_QUOTE = TaskCount('cp5-m1-quote', added=25, modules=('test_risk_senior_deduction',))
CP5_M1 = TaskCount('cp5-m1', added=58, gone=3, modules=('test_policy_m1', 'test_m1_end_state', 'test_combined_households'), tests=(
    'test_risk_missouri_editable_tax.MissouriPlanTaxTests.test_the_senior_deduction_comes_from_the_year_once',
    'test_audit_cases.Record.test_the_oregon_draws_and_taxes_are_those_with_the_senior_deduction',
    'test_audit_record_figures.QuotedDraws.test_the_figures_after_the_senior_deduction_fix',
    'test_audit_record_figures.QuotedDraws.test_control_smaller_covers_every_year'), retired=(
    RetiredTests(
        'It held the private copy of the deduction in the Missouri quote, which no plan used. The copy is deleted, so the deduction cannot '
        'be counted twice. One assertion of test_rejects_incomplete_or_stale_facts went with the copy that the owner handoff kept.',
        ('test_policy_m1.Rule.test_sunset', 'test_policy_m1.Rule.test_couple_one_and_two',
         'test_m1_end_state.EndState.test_one_place_works_it_out'),
        ('test_risk_missouri_editable_tax.MissouriPlanTaxTests.test_enhanced_senior_deduction_is_temporary_and_per_eligible_owner',)),
    RetiredTests(
        'They held that the audit record has no draw or tax with the deduction. It has them now, each worked by hand.',
        ('test_audit_cases.Record.test_the_oregon_draws_and_taxes_are_those_with_the_senior_deduction',
         'test_audit_record_figures.QuotedDraws.test_the_figures_after_the_senior_deduction_fix'),
        ('test_audit_cases.Record.test_no_oregon_draw_or_tax_is_recorded_before_the_senior_deduction_fix',
         'test_audit_record_figures.QuotedDraws.test_no_figure_after_the_senior_deduction_fix_is_quoted')),
))

# The audit closes: no check is open, and the replay reads the published v1.7.0 workbook only.
AUDIT_CLOSE = TaskCount('audit-close', added=17, gone=12, modules=('test_audit_closure',), tests=(
    'test_audit_cases.Outcome.test_reproduced_or_moved', 'test_audit_cases.Outcome.test_the_three_counts_must_cover_23_cases',
    'test_audit_cases.WorkbookIdentity.test_any_other_workbook_is_refused',
    'test_audit_cases.WorkbookIdentity.test_every_check_must_show_v170_even_where_it_is_fixed'), retired=(
    RetiredTests(
        'They held the mode that replayed a later workbook. A recalculation in LibreOffice does not start the VBA engine, so the mode is gone. '
        'A corrected value is held in the engine and in the reference.',
        ('test_audit_cases.Outcome.test_reproduced_or_moved', 'test_audit_cases.Outcome.test_the_three_counts_must_cover_23_cases',
         'test_audit_cases.WorkbookIdentity.test_any_other_workbook_is_refused',
         'test_audit_cases.WorkbookIdentity.test_every_check_must_show_v170_even_where_it_is_fixed',
         'test_audit_closure.Values.test_each_check_has_the_value_of_the_reference_and_the_engine_shows_it',
         'test_audit_closure.FirstGaps.test_each_first_gap'),
        _tests('test_audit_cases.Outcome', 'fixed', 'open', 'text_is_compared_exactly', 'the_engine_age_moves_only_with_a_fixed_summary_line',
               'the_four_counts_must_cover_23_cases')
        + _tests('test_audit_cases.WorkbookIdentity', 'a_fixed_check_is_judged_by_the_workbook_the_run_reads',
                 'a_later_workbook_with_nothing_fixed_must_still_show_v170', 'a_workbook_is_the_baseline_or_named_current_or_refused',
                 'the_baseline_must_show_v170_even_where_a_check_is_fixed')),
    RetiredTests(
        'They held what the record says of a check that waits for a later unit to compute its value. None waits, so the field is gone.',
        ('test_audit_closure.Record.test_every_check_is_closed', 'test_audit_cases.Schema.test_check_rules'),
        _tests('test_audit_cases.Schema', 'a_decided_rule_has_no_number_and_says_what_will_compute_it',
               'computed_by_names_a_known_plan_unit', 'decided_and_computed_by_are_absent_not_null_on_other_bases')),
))

# Milestone L07 (checkpoint CP6) changes what the workbook says and how it looks, and no figure.
CP6_U3 = TaskCount('cp6-u3', added=12, modules=('test_sheet_layers', 'test_cp6_scope'))
CP6_D1 = TaskCount('cp6-d1', added=11, modules=('test_docs_worked_year', 'test_docs_figures'))
CP6_D2 = TaskCount('cp6-d2', added=16, gone=2, modules=('test_vba_declarations', 'test_engine_step_names'), tests=(
    'test_vba_lint.RepositorySourceTests.test_the_record_says_what_the_lint_checks_of_rule_21',), retired=(
    RetiredTests(
        'The lint test held that nothing reads the header fields of rule 21 yet. Two tests read them now, and one of them counts the headers.',
        ('test_vba_lint.RepositorySourceTests.test_the_record_says_what_the_lint_checks_of_rule_21',
         'test_vba_declarations.RepositoryHeaderTests.test_the_record_counts_the_headers'),
        ('test_vba_lint.RepositorySourceTests.test_the_record_says_what_rule_21_checks_today_and_counts_the_headers',)),
    RetiredTests(
        'It moved with the header reader, which is in tools/vba_declarations.py now.',
        ('test_vba_declarations.HeaderFindingTests.test_procedure_headers_reads_comments_as_the_lint_does',),
        ('test_vba_lint.RepositorySourceTests.test_procedure_headers_reads_comments_as_the_lint_does',)),
))
CP6_U2 = TaskCount('cp6-u2', added=15, modules=('test_summary_assumptions',))
CP6_U1 = TaskCount('cp6-u1', added=13, modules=('test_plan_inputs_layout',), tests=(
    'test_cp6_scope.Scope.test_only_the_named_notes_are_left_out',))
CP6_U4 = TaskCount('cp6-u4', added=15, modules=('test_docs_guides',), tests=(
    'test_docs_figures.QuotedFigures.test_no_guide_quotes_a_figure_before_its_first_section',))
CP6_FRESHNESS = TaskCount('cp6-freshness', added=3, modules=('test_public_freshness',))
CP6_LOOK_FIXES = TaskCount('cp6-look-fixes', added=3, tests=_tests(
    'test_sheet_layers.Looks', 'each_row_height_is_kept', 'the_links_of_risk_results_have_room',
    'the_title_of_the_age_axis_is_as_large_as_its_labels'))
CP6_SPEED = TaskCount('cp6-speed', added=27, modules=('test_engine_storage', 'test_engine_owner_share'), tests=(
    'test_base_transaction.BaseTransaction.test_the_sheets_that_repeat_the_risk_message_are_calculated_after_it',
    'test_vba_lint.StorageRuleTests.test_a_bare_name_outside_the_owner_is_a_finding_unless_the_module_has_its_own',
    'test_vba_lint.StorageRuleTests.test_a_write_from_another_module_is_a_finding',
    'test_vba_lint.StorageRuleTests.test_storage_given_to_a_parameter_that_can_change_it_is_a_finding',
    'test_vba_lint.StorageRuleTests.test_the_owner_writes_and_the_others_read_with_the_module_in_front',
    'test_california_schedule_capacity.CompactCalifornia.test_a_negative_zero_in_a_dense_vector_is_not_kept',
    'test_base_transaction.BaseTransaction.test_a_message_names_the_sheet_and_the_button_as_the_workbook_shows_them'))
CP6_GATE = TaskCount('cp6-gate', added=1, tests=(
    'test_docs_guides.RunTimes.test_the_table_is_the_record_in_whole_seconds',))

CP6_STATUS_BAR = TaskCount('cp6-status-bar', added=1, tests=(
    'test_engine_skeleton.Sources.test_a_run_returns_the_status_bar_to_excel_or_restores_custom_text',))
CP6_SHOWN_SHEET = TaskCount('cp6-shown-sheet', added=1, tests=(
    'test_engine_skeleton.Sources.test_a_write_ends_on_the_sheet_that_was_shown',))

# Milestone L08 (checkpoint CP7) prepares the release build and its checks.
CP7_MAC = TaskCount('cp7-mac', added=29, modules=('test_native_release_receipts',), tests=(
    'test_engine_packaging.EnginePackagingTests.test_what_excel_adds_to_a_project_is_refused_in_a_build',
    'test_native_catalog_report_admission.CatalogReportAdmissionTests.test_an_engine_report_is_the_mac_save_held_to_the_independent_run',
    'test_native_catalog_report_admission.CatalogReportAdmissionTests.test_an_engine_report_refuses_a_second_save_a_failed_audit_and_a_short_batch',
    'test_native_catalog_report_admission.CatalogReportAdmissionTests.test_the_print_copy_drops_what_excel_adds_about_its_user',
    'test_prepare_example_pdf.ExamplePdfTests.test_a_save_without_a_market_run_has_no_chart_to_print',
    'test_prepare_example_pdf.ExamplePdfTests.test_the_chart_of_an_engine_save_prints_its_numeric_ages',
    'test_six_state_release_matrix.WithheldChartTests.test_every_other_error_is_refused',
    'test_six_state_release_matrix.WithheldChartTests.test_exactly_the_withheld_chart_sources_are_accepted',
    'test_six_state_release_matrix.WithheldChartTests.test_only_the_stale_save_may_hold_them',
    'test_workbook_privacy.EngineReleaseCommitTests.test_an_approved_engine_release_is_audited_and_admitted',
    'test_workbook_privacy.EngineReleaseCommitTests.test_an_engine_file_without_an_engine_receipt_is_refused',
    'test_workbook_privacy.EngineReleaseCommitTests.test_an_engine_template_is_refused_even_with_an_engine_receipt',
    'test_workbook_privacy.WorkbookNameTests.test_templates_and_add_ins_are_workbooks_too'))
CP7_R1 = TaskCount('cp7-r1', added=12, gone=1, modules=('test_rc_identity',), tests=(
    'test_audit_closure.MutantCopy.test_the_copy_holds_the_published_workbook_after_the_release_too',
    'test_site_release_manifest.SiteReleaseManifestTests.test_only_the_activated_version_and_source_deploys',
    'test_site_release_manifest.SiteReleaseManifestTests.test_the_deployment_job_waits_for_the_activation',
    'test_workbook_budget.MeasureTests.test_the_build_machine_is_no_part_of_the_size'), retired=(
    RetiredTests(
        'It ran this tree\'s engine put back to stages S2 and S3 on three audit cases and held it to the v1.7.0 workbook '
        'in Calc. No workflow ran it, so it was missed when the tests like it retired with cp5-h7-a. The rules of CP5 '
        'move those plans from the workbook, the senior deduction first (cp5-m1).',
        (_CHAIN, 'test_risk_s3_record.RecordTests.test_the_s2_price_paths_with_the_s3_movement_are_the_record',
         'test_risk_reconcile_shown_run.RecordedHouseholdTests.test_the_run_under_the_workbook_s_rule_is_the_stage_s3_record_by_hex'),
        ('test_risk_state_reconcile_calc.ReconcileTests.test_s3_moves_the_reconcile_receipts_as_named',)),))

PRODUCT_NAME = TaskCount('product-name', added=5, modules=('test_product_name',))
# The tab cleanup of v1.8.0. Unit B takes out the ten columns of Cash_Flow that repeated Checks.
TAB_CLEANUP_LEDGER = TaskCount('tab-cleanup-ledger', added=18, modules=('test_tab_cleanup_ledger',), tests=(
    'test_risk_ledger_fields.RegistryTests.test_a_retired_field_keeps_its_v170_address',))
# The tab cleanup of v1.8.0. Unit A takes out the sheets, rows and columns that nothing uses.
TAB_CLEANUP = TaskCount('tab-cleanup', added=19, gone=3, modules=('test_tab_cleanup',), tests=(
    'test_engine_facts_export.Constructed.test_one_rate_step_of_the_other_law_is_a_tie',
    'test_plan_inputs_layout.Sentences.test_no_visible_text_denies_a_rule_the_plan_has',
    'test_report_structure.ReportStructureTests.test_appendix_has_one_row_for_each_sheet_and_none_for_a_data_sheet',
    'test_sheet_layers.Tabs.test_the_order_and_the_names_are_those_typed_here'), retired=(
    RetiredTests(
        'Each has a new name, because what it holds changed: the older surcharge sums left the engines, Appendix has no row for a hidden '
        'sheet, and the order of the tabs is no longer that of before.',
        ('test_engine_facts_export.Constructed.test_one_rate_step_of_the_other_law_is_a_tie',
         'test_report_structure.ReportStructureTests.test_appendix_has_one_row_for_each_sheet_and_none_for_a_data_sheet',
         'test_sheet_layers.Tabs.test_the_order_and_the_names_are_those_typed_here'),
        ('test_engine_facts_export.Constructed.test_the_other_law_surcharges_depend_on_their_grouping_and_one_rate_step_is_a_tie',
         'test_report_structure.ReportStructureTests.test_appendix_links_each_funding_path_view_once',
         'test_sheet_layers.Tabs.test_the_order_and_the_names_are_those_of_before')),))

# The market list took the entry rows and law figures of v1.8.0.
MARKET_KEY = TaskCount('market-key', added=1, tests=('test_engine_context.CandidateContextTest.test_market_key_covers_every_base_entry',))
# The market engines take one to ten assets.
FUND_WIDTH = TaskCount('fund-width', added=7, modules=('test_fund_width',))
# The list of 32 funds, its data and its sheet.
FUND_LIST = TaskCount('fund-list', added=32, modules=('test_fund_data',))
# The plan takes its assets from the fund list.
FUND_PLAN = TaskCount('fund-plan', added=31, gone=1, modules=('test_funds', 'test_fund_parity', 'test_fund_plan'), tests=(
    'test_engine_context.ContextGeneratorTest.test_the_mix_block_is_every_fund_entry_and_watched_text',
    'test_reader_refusal_parity.ReaderRefusalCensusTests.test_a_saved_error_in_a_fund_the_plan_does_not_use_is_refused'), retired=(
    RetiredTests(
        'It has a new name, because the mix block now holds the entries of both fund sheets and the watched texts of the listed figures.',
        ('test_engine_context.ContextGeneratorTest.test_the_mix_block_is_every_fund_entry_and_watched_text',),
        ('test_engine_context.ContextGeneratorTest.test_mix_cells_are_plain_references',)),))

# The state tax leaves out the interest that funds marked Y pay. The two in the fund modules are beside those of the plan of funds.
TREASURY_TAX = TaskCount('treasury-tax', added=23, modules=('test_treasury_state_tax',), tests=(
    'test_funds.FundTests.test_the_state_tax_answer_is_yours_or_else_the_listed_one',
    'test_fund_plan.OnTheSheet.test_a_changed_state_tax_answer_is_named_on_the_sheet_and_in_print'))

# The educational statement, the fund guides and the new example report.
FUND_GUIDES = TaskCount('fund-guides', added=5, tests=(
    'test_docs_guides.RunTimes.test_the_times_outside_the_table_are_the_longest_with_ten_funds',
    'test_docs_guides.StartingReturns.test_each_type_of_fund_has_its_return',
    'test_docs_guides.Statement.test_the_words_match_in_the_workbook_the_guides_and_the_website',
    'test_summary_assumptions.Reading.test_each_page_of_the_report_fits_on_its_sheet',
    'test_summary_assumptions.Reading.test_each_printed_page_says_it_is_an_estimate_and_not_advice'))

MAINTAINER_GUIDES = TaskCount('maintainer-guides', added=5, tests=(
    'test_docs_and_glossary.TestDocsAndGlossary.test_every_development_note_named_in_the_repository_exists',
    'test_docs_and_glossary.TestMaintainerPages.test_each_task_has_one_page_of_one_form_and_the_index_leads_to_it',
    'test_docs_and_glossary.TestMaintainerPages.test_the_pages_describe_the_present_checks_only',
    'test_docs_and_glossary.TestMaintainerPages.test_each_command_names_a_script_an_option_and_a_test_that_exist',
    'test_docs_and_glossary.TestMaintainerPages.test_each_file_and_test_a_page_names_exists'))

USE_CASE_GUIDES = TaskCount('use-case-guides', added=9, tests=(
    'test_docs_and_glossary.TestPageForm.test_each_goal_has_one_page_of_one_form',
    'test_docs_and_glossary.TestPageForm.test_the_index_and_the_front_page_lead_to_each_goal',
    'test_docs_and_glossary.TestPageForm.test_the_guides_describe_the_present_workbook_only',
    'test_docs_and_glossary.TestPageForm.test_equations_are_closed_and_their_letters_are_explained',
    'test_docs_and_glossary.TestPageForm.test_diagrams_have_a_label_at_each_step',
    'test_docs_guides.Entries.test_each_entry_stands_once_with_its_row_and_unit',
    'test_docs_guides.Entries.test_the_two_examples_of_a_return',
    'test_policy_h7_a.Notices.test_every_input_of_a_scenario_is_counted_once',
    'test_report_structure.ReportStructureTests.test_each_start_here_text_has_a_row_tall_enough_for_it'))

# Without a scenario the dialog names the scenario entry, not a cell of the hidden Inputs.
DIALOG_SCENARIO = TaskCount('dialog-scenario', added=1, tests=(
    'test_summary_assumptions.Dialog.test_no_scenario_is_said_in_place_of_a_hidden_cell',))

# VXF, BNDX and VGIT join the list. The figures of the 32 funds before stay, sets of ten funds stay usable, and the texts of
# the listed figures are joined a few funds to a cell.
FUND_LIST_MORE = TaskCount('fund-list-more', added=4, tests=(
    'test_docs_guides.StartingReturns.test_each_page_gives_the_number_of_listed_funds',
    'test_fund_data.FundRisk.test_the_funds_listed_before_keep_their_figures',
    'test_fund_data.FundRisk.test_ten_funds_of_one_market_can_be_used_together',
    'test_engine_context.ContextGeneratorTest.test_each_listed_fund_is_in_one_watched_text'))

# How many tests there were before the first of these records, and the records. A later milestone appends its own.
LATER_BEFORE = 3141
LATER_COUNTS: tuple[TaskCount, ...] = (CP4_L0, CP4_L1A1, CP4_L1A2, CP4_L1B, CP4_L2A, CP4_L2B, CP5_H6_2, CP5_H7_A, CP5_H7_B,
                                       CP5_C1, CP5_H5A, CP5_H5B, CP5_H4_1, CP5_H4_2, CP5_H4_3, CP5_H4_4, CP5_H4_5,
                                       CP5_H1_1, CP5_H1_2, CP5_H1_3, CP5_H1_4, CP5_H1_5, CP5_M1_QUOTE, CP5_M1, AUDIT_CLOSE, CP6_U3,
                                       CP6_D1, CP6_D2, CP6_U2, CP6_U1, CP6_U4, CP6_FRESHNESS, CP6_LOOK_FIXES,
                                       CP6_SPEED, CP6_STATUS_BAR, CP6_SHOWN_SHEET,
                                       CP6_GATE, CP7_MAC, CP7_R1, PRODUCT_NAME, TAB_CLEANUP_LEDGER, TAB_CLEANUP, MARKET_KEY, FUND_WIDTH,
                                       FUND_LIST, FUND_PLAN, TREASURY_TAX, FUND_GUIDES, USE_CASE_GUIDES, MAINTAINER_GUIDES,
                                       DIALOG_SCENARIO, FUND_LIST_MORE)


def tests_now() -> int:
    """Return the number of tests the count records give for now: the closeout's, then each later record in turn.

    Records that do not follow the closeout's are refused, and so are two that name one task, module or test, and one
    that retires more tests than there are.
    """
    closeout = {name: value for name, value in CLOSEOUT_COUNTS.items() if isinstance(value, int)}
    count = closeout['before'] - closeout['tests'] + closeout['added']
    if count != LATER_BEFORE:
        raise ValueError(f'The later count records start from {LATER_BEFORE} tests; the closeout leaves {count}.')
    claimed = [name for record in LATER_COUNTS
               for name in (record.task, *record.modules, *record.tests, *(test for row in record.retired for test in row.tests))]
    if twice := sorted({name for name in claimed if claimed.count(name) > 1}):
        raise ValueError(f'Two count records name {twice}.')
    for record in LATER_COUNTS:
        if record.gone > count:
            raise ValueError(f'The record of {record.task} retires {record.gone} tests of {count}.')
        count += record.added - record.gone
    return count


# Test helpers deleted with those tests, each with what it did. No file under tools/ or tests/ imports one.
CLOSEOUT_HELPERS: dict[str, str] = {
    'cutover/dependency_inventory':
        'Read the tracked tools and tests without importing them and recorded which reached the modules the '
        'cutover was to delete; a manual command captured the census to a file outside the repository.',
    'cutover/dependency_routes':
        'Reviewed the indirect routes of that census (dynamic imports, shell commands, the task partition).',
    'cutover/holder_challenges':
        'Checked, on source text, which tests held a reconcile route and how each wrapped its call.',
}
# Test helpers deleted with those tests, each with what it did. No file under tools/ or tests/ imports one.
FORMULA_MODEL_HELPERS: dict[str, str] = {
    'single_profile_acceptance':
        'Built a Single and a survivor formula variant of the draft and reconciled their ledgers in Calc with the '
        'Python model, in CI; RETIRED has its command, the tests that hold it and what nothing holds.',
    'irmaa_return_history_acceptance':
        'Built a formula variant with the Medicare return history and reconciled its ledgers in Calc with the '
        'Python model, in CI; RETIRED has its command, the tests that hold it and what nothing holds.',
    'risk_workbook_acceptance':
        'A manual check with no test and no CI step: it ran tools/run_risk.py on a formula workbook and read the '
        'refreshed copy for staleness after an edit. The tool is deleted. The engine build\'s status after an '
        'edit is held by test_engine_status_formulas.StatusFormulas for a stored result, an edited input and a '
        'record that differs in letter case; its other cases (asset mix, return basis, a tax table edit, a '
        'scenario switch) are not held by a literal.',
    'report_equivalence':
        'Recalculated the formula draft and the engine build in Calc for a plan, with the draft\'s ledger written '
        'into the build, and compared the saved values of the report formulas both hold (B13), with its Basic '
        'driver tests/report_equivalence.bas; RETIRED has its command and FORMULA_MODEL_TESTS its tests.',
}
# Checks that left a file which stays, by file: what it no longer checks and why.
FORMULA_MODEL_CHECKS: dict[str, str] = {
    'tests/ordered_inputs_acceptance.py':
        'The script reads the engine build and no longer reconciles a recalculated formula ledger with the '
        'Python model: verify_result (two households, each with and without a roof expense, 60 years each, and '
        'two ending portfolios) is replaced by verify_ready, which holds that Calc admits each plan and shows '
        'it as ready, and verify_unused_phase keeps its entry cells and admission without the two-year '
        'reconcile. RETIRED names what holds the reconcile and what nothing holds.',
    'tests/test_risk_single_profile_workbook_authoring.py':
        'One draft is compiled, not a default and a Single variant. The test of the household profile holds its '
        'input row, the entry checks of Inputs!B71 and the Projection header over blank rows; it no longer reads '
        'the formulas of Projection CH, F, D, N and AW, which the draft does not author.',
    'tests/test_report_structure.py':
        'The Conversion Detail header test holds the one header (State income tax); the California-only header '
        'belonged to a build option that is deleted.',
    'tests/test_native_state_catalog_runtime.py':
        'The ordered catalog test holds that the compiler requires its one option and refuses another; it no '
        'longer lists the deleted options it excluded.',
    'tests/test_state_table_required.py':
        'The compiler test passes the one option; the table is required on every build, not only on a '
        'multi-state variant.',
    'tests/test_oregon_dor_basis.py':
        'The scan for a legislative or CPI constant reads three pricing modules, not five: tools/state_rules.py '
        'and tools/oregon_shared_quote.py are deleted.',
    'tests/shared_state_baseline.py':
        'The capture of a case from a recalculated formula draft (read_sheets, capture, capture_all and the '
        'command line) is removed. The stored records, their comparison and recalculate_case, which the '
        'v1.7.0 recorder of python_baseline calls in a v1.7.0 checkout, stay.',
    'tests/r1_one_model.py':
        'assess and assess_all are removed: they recalculated the formula draft for 36 cases. The structural '
        'checks and the cases stay.',
    'tests/test_spouse_marketplace_start.py':
        'The two Calc tests that stay read Inputs and the market identity block of the draft; the fixture no '
        'longer reads Healthcare and Projection, which hold no formula.',
    'tests/xlsx_acceptance.py':
        'The --cached route that encoded a scenario\'s saved assumption record with prepare_native_cache is '
        'removed with that tool. The engine\'s completed run was already refused by it.',
    'tests/prepare_report_print.py':
        'The Calc print copy no longer encodes duplicate saved assumption records (prepare_native_cache). It '
        'refused every engine workbook with a completed run, so no print of a built workbook used it.',
    'tests/test_risk_reconcile_shown_run.py':
        'The holder census lists three fewer holders of formula rows: single_profile_acceptance and '
        'irmaa_return_history_acceptance are deleted and ordered_inputs_acceptance reconciles nothing. One is '
        'left, audit_cases, and the five mutants of the wrapped call are made from its source.',
    'tests/test_baseline_diff.py':
        'state_problems is held on a stand-in capture only; the test that drove the Calc recalculation test '
        'through it retired with that test.',
}
