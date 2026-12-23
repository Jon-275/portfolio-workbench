"""Keep every original test and script visible as the workbook switches to the engine."""
from __future__ import annotations

import re
from typing import NamedTuple

FIRST_SALE = 'test_risk_reconcile_first_sale.ShippedExampleTests.'
WALK = 'test_risk_reconcile_walk_undone.'
SHOWN = 'test_risk_reconcile_shown_run.'
MATRIX = 'test_risk_shared_state_matrix_inputs.MatchedMatrixInputsTests.'
FILING = 'test_native_filing_bootstrap.FilingBootstrapTest.test_'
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
    # Unit K9-4: tests that kept their subject and lost the part that named the old runner or the trial sheets,
    # and three tests of living code that moved out of a module deleted with the old runner.
    **{old: (new, reason) for old, new, reason in (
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
         'Row 7, the live trial, has no cell; the saved columns keep the same number formats.'),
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
         'Unchanged but for its name: it reads the plan the one build route authors.'),
        ('test_runner_source_bank.RunnerSourceBankTests.test_later_years_share_only_the_opening_links',
         'test_risk_state_quote_contract.LocalSourceTests.test_later_years_share_only_the_opening_links',
         'The links of the base solver sheet, which stays, with Inputs as the example sheet. The refresh '
         'schedule the old runner derived from them (formula_sources.source_bank) is deleted and not asserted.'),
    )},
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
    (``TRIAL_MODEL_TESTS``); any other is refused.
    """
    rows = {}
    retired = {test: row for row in TRIAL_MODEL_TESTS for test in row.tests}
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
# A command that reads the formula model only inside its own script or test has no row: those
# stay until K9-4 and K9-5 delete the model. They are counted by the text of the files each
# command names, so a file that reaches the model only through an import is not found, and a
# reader of the ordered variant is not counted (OPEN names its build). test_cutover_phase_3
# holds both lists and the counts to the workflow.
# The eight test modules that name the fixture fresh_formula_workbook(): seven read the v1.7.0
# workbook through it, and test_cutover_phase_2 holds its refusal of any other file. Unit K9-3m adds
# test_cutover_phase_3m, which reads the v1.7.0 workbook's assumption record on Market_Paths to hold that the
# reader still takes the published layout.
FIXTURE_MODULES = ('test_cutover_phase_2', 'test_cutover_phase_3m', 'test_macro_runner_contract', 'test_r1_one_model',
                   'test_risk_annual', 'test_risk_payroll_annual_cash', 'test_risk_scenario', 'test_risk_workbook')
# The other files a workflow command names that name the tracked v1.7.0 workbook in their own text. Some read
# its formula sheets and others its saved values, its bytes, its size or its privacy: which is not sorted here.
TRACKED_FILES = (
    'tests/reference/test_isolation.py', 'tests/test_california_release_audit.py', 'tests/test_cutover_phase_3.py',
    'tests/test_engine_chart_cache.py', 'tests/test_engine_fixture.py', 'tests/test_engine_kernel_parity.py',
    'tests/test_engine_report_equivalence.py', 'tests/test_engine_skeleton.py', 'tests/test_engine_written_view.py',
    'tests/test_first_shortfall_year.py', 'tests/test_native_capture_from_inputs.py',
    'tests/test_reader_refusal_parity.py', 'tests/test_reference_tables.py', 'tests/test_retired_sheet_readers.py',
    'tests/test_risk_ledger_fields.py', 'tests/test_risk_market.py', 'tests/test_risk_reconcile_first_sale.py',
    'tests/test_risk_reconcile_shown_run.py', 'tests/test_risk_shared_state_editable_layout.py',
    'tests/test_six_state_release_matrix.py', 'tests/test_workbook_budget.py', 'tests/test_workbook_privacy.py')
# Six commands run the fixture's modules, 18 others run the other files: 24 commands without a row.
INSIDE = {'fixture_modules': 8, 'fixture_commands': 6, 'tracked_files': 22, 'tracked_commands': 18, 'commands': 24}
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
        'has their test.'),
    # Unit K9-4: the commands that went with the trial model.
    "structure_and_reports: python -m unittest discover -s tests -p 'test_runner_source_bank.py'": (
        ('test_risk_state_quote_contract.LocalSourceTests.test_later_years_share_only_the_opening_links',
         'test_cutover_phase_4.Sources.test_deleted_files_are_gone'),
        'Held the old runner\'s refresh of the trial solver\'s linked values to the rows each build mode wrote. '
        'The runner, the trial solver and the build modes are deleted. The test of how a solver sheet links a '
        'value once moved to test_risk_state_quote_contract, which risk_tests runs.'),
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
         'test_risk_single_profile_workbook_authoring.SingleProfileWorkbookAuthoring.'
         'test_solo_account_and_healthcare_behavior',
         'test_engine_funding_years.YearsInLibreOffice.'
         'test_the_vba_years_on_every_recorded_and_constructed_year_and_stress_code'),
        'Built Single and survivor formula previews and compared the trial each showed on its trial sheets with '
        'the Python engine, in the years before the first yielding sale. A preview has no trial sheet now. The '
        'survivor\'s share of costs is held on the Python engine, the Single preview keeps its authoring test, '
        'and the VBA years equal Python. No test prices the script\'s own five households on a market path.'
        + full_route('engine_funding', 'YearsInLibreOffice')),
    'fresh_workbooks: PYTHON_BIN=python bash tools/build_model.sh --ordered-inputs-candidate '
    'workbook/build-template.xlsx "$RUNNER_TEMP/fresh-workbooks/ordered/retirement-model.xlsm"': (
        ('test_cutover_phase_4.Sources.test_one_build_route',
         'test_california_release_audit.CaliforniaReleaseAuditTests.'
         'test_build_projects_flags_and_does_not_publish_a_failed_audit'),
        'Built the ordered formula variant as RISK_FRESH_ORDERED_WORKBOOK. It was open in unit K9-3 for want of '
        'a task. No test or script read that variable any more: only the fixture that named it, with no caller. '
        'The build script has one route and refuses the option.'),
}
# Each test a kept command no longer selects, written 'job: test id'.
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
        ("release_workbook: python -m unittest discover -s tests -p 'test_state_payroll.py' -k OregonTwinTests",
         "release_workbook: python -m unittest discover -s tests -p 'test_state_payroll.py' -k PayrollFormulaTests"),
        'Runs the five tests that need no recalculation; the two that recalculated a formula workbook are in '
        'RETIRED_TESTS.'),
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
         "release_workbook: python -m unittest discover -s tests -p 'test_cutover_phase_4.py'")
# Each command that still names the tracked v1.7.0 workbook or builds a formula variant, and why it is kept.
# Unit K9-4 closed the second of the two, the ordered build: its row is in RETIRED.
OPEN: dict[str, str] = {
    'inputs_and_healthcare: python tools/model_plan.py --test-ordered-state-catalog-runtime '
    'workbook/build-template.xlsx "$build_dir/plan.json"':
        'Authors the draft the engine build starts from (example_values.build_from_template passes the same '
        'option) and checks its ordered inputs in Calc with the formula workbook\'s reader, before the engine '
        'sheets are added. It stays open after unit K9-4: the option is how the one build route authors its '
        'draft, and the check reads that draft\'s formula ledgers with the formula reader, which unit K9-5 '
        'removes. Closing it means moving the check to the engine build, and no task names that.',
}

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
TRIAL_MODEL_TESTS = (
    RetiredTests(
        'Read the text of the old runner (RunMarketRisk.bas), of its preflight fragments, of the packager options '
        'that fitted them to a formula workbook, or of the Run and Cancel buttons that started it. Those files and '
        'options are deleted. The workbook holds the engine modules only, the lint excludes no module, and the '
        'one Calculate button starts the engine. The rank formulas the old runner agreed with stay and keep their '
        'own Calc test.',
        ('test_cutover_phase_4.Sources.test_deleted_files_are_gone', 'test_cutover_phase_4.Built.test_sheet_set',
         'test_retired_sheet_readers.CandidateWorkbookTest.test_one_runner_and_the_calculate_button',
         'test_vba_lint.RepositorySourceTests.test_no_module_is_excluded_from_the_lint',
         'test_engine_packaging.EnginePackagingTests.test_engine_package_adds_each_module_as_its_own_source',
         'test_risk_ending_residue.EndingBalanceRankTests.test_rank_formulas_compare_whole_cents_in_calc'),
        RUNNER_TESTS),
    RetiredTests(
        'Checked the trial sheets themselves: the formulas that captured a path from them and reconciled it, the '
        'order in which the old runner calculated them, the candidate checks of a formula variant, the live trial '
        'and funding rows (row 7) and the trial selector at Risk_Trials!B3. The nine sheets, row 7 and the selector '
        'are gone. The stored results they fed keep their names, headers and ranks, a completed run of the engine '
        'keeps every figure, and each path the engine prices equals the Python engine.',
        ('test_cutover_phase_4.Built.test_sheet_set', 'test_cutover_phase_4.Built.test_stored_layout',
         'test_cutover_phase_4.CompletedRun.test_run_is_current_and_figures_hold',
         'test_engine_cutover.Cutover.test_shipped_values_equal_python',
         'test_cutover_phase_3m.Readiness.test_six_cases_hold_on_the_engine_build'),
        SHEETS_TESTS),
    RetiredTests(
        'Checked the case tables of a script that built a California formula variant and compared it in Calc '
        'with the Python rule. The build option and the script are deleted. The Form 540 credit steps and the '
        'filing thresholds keep their tests on the Python rule and on the workbook formula.',
        ('test_risk_california_exemption.CaliforniaExemptionTests.'
         'test_all_filing_thresholds_and_joint_and_separate_reductions',
         'test_risk_california_credit_steps_calc.CaliforniaCreditStepCalcTests.'
         'test_workbook_and_python_credit_agree_at_every_edge',
         'test_risk_filing_policy_evidence.FilingPolicyEvidenceTests.test_california_surtax_uses_each_separate_return'),
        CALIFORNIA_TESTS),
    RetiredTests(
        'Checked the Mac desktop harnesses that timed the old runner or replayed its funding proof in Excel. Each '
        'overlaid RunMarketRisk.bas with counters or a witness and packaged the result, so none can run without '
        'that file. The harnesses and their tests are deleted with it. Nothing holds what they measured: they '
        'measured the old runner only.',
        (),
        HARNESS_TESTS),
)
# The retired tests: how many, the test modules gone with them, the SHA-256 of their sorted IDs, and those not held.
TRIAL_MODEL_COUNTS = {'tests': 148, 'modules': 21,
                      'digest': '973cea45b3d4a92813c78a308dff7f71141bffc72112ff57905450c4353a544d', 'not_held': 55}
# Test helpers deleted with those tests. No file under tools/ or tests/ imports one.
RETIRED_HELPERS = (
    'california_policy_parity', 'desktop_funding_proof_replay', 'desktop_guarded_calculation',
    'desktop_policy_preflight', 'desktop_reuse_profile', 'desktop_stage_profile', 'florida_policy_parity',
    'mac_funding_proof_driver', 'native_filing_desktop_candidate', 'native_funding_proof_overlay',
    'native_funding_proof_package', 'native_funding_witness_formulas', 'native_order_acceptance',
    'single_native_profile_acceptance', 'state_filing_preview_acceptance', 'texas_annual_preview_acceptance')
# Checks that left a file which stays, by file: what it no longer checks and why.
TRIAL_MODEL_CHECKS: dict[str, str] = {
    'tests/phase_readiness_acceptance.py':
        'check_trial_numbers is removed: 76 cases entered a trial number at Risk_Trials!B3 and read the path the '
        'trial sheets priced for it. The selector and those sheets are gone.',
    'tests/test_cutover_phase_3m.py':
        'The block on Engine_State is compared with a draft for its 1,559 formulas and 749 captions; its saved '
        'values are no longer compared with the old home, which the build never holds. '
        'test_cutover_phase_4.Built.test_identity_survives holds the block\'s text.',
    'tests/report_equivalence.py':
        'The candidate is paired with its draft on 22,725 formulas, 10,764 fewer than before: the 5,973 of '
        'Market_Paths, now the draft\'s staging sheet, and the 4,791 of row 7 of Funding_Path_Data.',
    'tests/engine_candidate_workbook.py':
        'The candidate fixture is built from the calculated draft. The old bootstrap reconciled a formula example '
        'with the Python engine and ran model_acceptance.py --release on it; there is no formula example to check.',
    'tests/prepare_report_print.py':
        'The comparison of the workbook\'s old runner with its source (package_macro.verify_project) is removed '
        'from the two report checks that called it.',
    'tests/multi_state_native_acceptance.py':
        'The pairing of the old runner with its workbook (state_policy_runner.verify_pairing) is removed.',
    'tests/irmaa_return_history_acceptance.py':
        'Ten cases stay and two are removed: they entered stress trial 2203, which outlives the plan, and read '
        'its end age, its history message and its rows on Trial_Healthcare. The checks of Trial_Inputs!B70, '
        'the live row\'s status and the removed readiness cell J3 went from the cases that stay.',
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
        'The holder census lists 34 holders of a reconcile route, 7 fewer: six deleted scripts and the deleted '
        'tools/native_bootstrap.py. Four wrapped calls and the staged Florida case went with them.',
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
        'The two compile defects are given to the declaration audit directly, where the test packaged an old '
        'runner that had them. test_engine_packaging holds the same refusals at packaging.',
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
    'tools/model_plan.py': {'Market_Paths': 4},
    'tools/native_capture.py': {'Market_Paths': 1},
    'tools/native_results.py': {'Market_Paths': 2},
    'tools/native_risk.py': {'Market_Paths': 3},
    'tools/report_census.py': {'Market_Paths': 1},
    'tools/risk_engine/scenario.py': {'Market_Paths': 20},
}
# The two that name another removed sheet, and why each may.
FORMULA_READERS: dict[str, str] = {
    'tools/check_workbook_commit.py': 'The audit of an engine workbook refuses each of the nine sheets by name.',
    'tools/market_validation.py':
        'The gate of the published v1.7.0 workbook compares the profile and the state with their copies on '
        'Trial_Inputs, and the reader still admits that form. The build writes the gate without them. The '
        'v1.7.0 form goes with the formula reader in unit K9-5.',
}
