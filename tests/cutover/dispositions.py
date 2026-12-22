"""Keep every original test and script visible as the workbook switches to the engine."""
from __future__ import annotations

import re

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
}


def build_modes(source: str) -> list[str]:
    """Take only the options accepted by the public shell dispatcher, excluding private audit labels."""
    branches = re.findall(r'^\s*([\w|-]+)\)\s+candidate_mode=\$1;\s*shift\s*;;', source, re.M)
    if len(branches) != 1:
        raise ValueError('Cannot identify the public build dispatcher')
    flags = branches[0].split('|')
    if len(flags) != len(set(flags)) or any(not re.fullmatch('--[a-z-]+-candidate', f) for f in flags):
        raise ValueError('Unexpected or duplicate build mode')
    return flags


def transition(original: set[str], current: set[str]) -> dict:
    """Compare discovered IDs. Changed implementations still need their own numerical evidence."""
    rows = {}
    for key in sorted(original):
        if key in current:
            rows[key] = {'status': 'kept'}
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
# A command that reads the formula model only inside its own script or test is not listed:
# those stay until K9-4 and K9-5 delete the model.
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
                'no test of its own: it is held only by the VBA conversion matching Python.')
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
        'the VBA years equal Python. Nothing else compares these six combinations with a second calculation.'),
    'release_workbook: python tests/native_capture_acceptance.py "$RELEASE_RUN" --codes 1,1001,2205': (
        ('test_market_path_run.RecordInCalc.test_pair_reuse_and_full_recalculation_agree',
         'test_market_thousand.Blocks.test_pair_aligned_execution_and_exact_stress_population'),
        'Recalculated three trials with the formula trial model, which K9-4 removes. The engine\'s saved trial rows '
        'are held to Python.'),
    'release_workbook: python tests/native_flexible_policy_acceptance.py "$RELEASE_WORKBOOK"': (
        ('test_risk_paths.SpendingAndReportTests.test_only_flexible_living_spending_is_cut_after_threshold',
         'test_market_path_run.ScenarioInCalc.test_reserve_excludes_care_and_counts_surcharge_once',
         'test_market_path_run.SpendingInCalc.test_baseline_guardrail_reserves_and_replay',
         'test_engine_facts_export.FactsInLibreOffice.'
         'test_the_vba_facts_equal_python_for_every_value_of_every_household'),
        'Recalculated the Market_Paths cut formulas, which K9-4 removes. The strict trigger, no cut while working '
        'and the cut rate are held on the Python rule and the VBA paths. The mortgage and survivor shares of the '
        'living costs a cut applies to have no literal test: they are held only by the VBA facts matching Python.'),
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
        'Its Calc class recalculated 22 audit cases on the v1.7.0 formula workbook. The 23 households and 190 '
        'checks are held to the recorded v1.7.0 ledgers, and the Python engine to the audit\'s correct values. '
        'structure_and_reports still runs the module\'s 45 tests that need no Calc.'),
    'release_workbook: python tests/survivor_floor_acceptance.py "$RELEASE_WORKBOOK"': (
        ('test_engine_release_laws.SurvivorShare.test_survivor_pays_the_entered_share_of_medical_costs_and_reserve',),
        'Recalculated two survivor households on the formula workbook\'s trial sheets. The same entries are priced '
        'by the Python engine on the engine build, on the medical reserve stress: the survivor\'s filing status, '
        'Social Security, medical cost, reserve and gross medical costs at ages 67 and 68, 24 figures.'),
    'release_workbook: python tests/aca_inflation_acceptance.py "$RELEASE_WORKBOOK"': (
        ('test_engine_release_laws.MarketplaceGuideline.test_guideline_follows_each_path_s_prior_year_prices',),
        'Recalculated four households on the formula workbook\'s trial sheets under three unequal inflation rates. '
        'The same entries and rates are priced by the Python engine on the engine build\'s first market path: '
        '137 figures. The trial sheet\'s opening row has no engine counterpart, because the engine writes no '
        'healthcare ledger for a path; the base plan\'s opening row is held instead.'),
    'release_workbook: python tests/phase_readiness_acceptance.py "$RELEASE_WORKBOOK"': (
        ('test_cutover_phase_3m.Readiness.test_six_cases_hold_on_the_engine_build',
         'test_cutover_phase_3m.Readiness.test_trial_numbers_and_path_counts',
         'test_cutover_phase_3m.Built.test_entry_rules_for_pay_and_spending'),
        'Recalculated six households on the v1.7.0 formula workbook and read each with that workbook\'s reader. '
        'The same six cases are recalculated on the engine build with the script\'s own entries and expected '
        'values: Inputs!B71, Inputs!B70, the market check (now Engine_State!AL3) and the message at '
        'Risk_Settings!A44, which the engine build shows whatever the base status since cutover unit K9-3m. The '
        'engine workbook\'s reader takes the place of the formula reader. It reads no saved cell, so the '
        'script\'s two refusals of a changed saved selection at Inputs!B12 have no engine counterpart: those two '
        'copies load as entered, and the test counts them. The entry rules and the 76 trial-number cases run on '
        'the engine build unchanged.'),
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
        'payroll equals Python.'),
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
        'Ties both runs to the engine build, which opens with market risk not run.'),
    'release_workbook: python tests/workbook_protection_acceptance.py "$RELEASE_WORKBOOK"': (
        ('release_workbook: python tests/workbook_protection_acceptance.py "$RISK_FRESH_WORKBOOK"',),
        'Passes on the engine build: Year_Policy, Funding_Detail, Engine_State and Path_Ledger are protected with '
        'the permissions of every other sheet, and Path_Ledger!B3 is that sheet\'s entry cell in the contract. The '
        'tracked check still holds the tracked workbook\'s protection.'),
}
# Commands this unit adds to the workflow.
ADDED = ("structure_and_reports: python -m unittest discover -s tests -p 'test_cutover_phase_3.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_cutover_phase_2.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_engine_release_laws.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_engine_cutover.py'",
         "release_workbook: python -m unittest discover -s tests -p 'test_cutover_phase_3m.py'")
# Each command that still names the tracked v1.7.0 workbook or builds a formula variant, and why it is kept.
OPEN: dict[str, str] = {
    'inputs_and_healthcare: python tools/model_plan.py --test-ordered-state-catalog-runtime '
    'workbook/build-template.xlsx "$build_dir/plan.json"':
        'Authors the draft the engine build starts from (example_values.build_from_template passes the same '
        'option) and checks its ordered inputs in Calc with the formula workbook\'s reader, before the engine '
        'sheets are added. No CP4 task is registered for this step: cp4-l1a1, cp4-l1a2 and cp4-l1b change the '
        'ordered inputs it checks, and none names moving the check to the engine build.',
    'fresh_workbooks: PYTHON_BIN=python bash tools/build_model.sh --ordered-inputs-candidate '
    'workbook/build-template.xlsx "$RUNNER_TEMP/fresh-workbooks/ordered/retirement-model.xlsm"':
        'Builds the ordered formula variant that structure_and_reports, risk_tests and the validation jobs read as '
        'RISK_FRESH_ORDERED_WORKBOOK. No CP4 task is registered for this build: cp4-l1a1, cp4-l1a2 and cp4-l1b '
        'change the ordered inputs, and none names retiring the variant or its readers.',
}

def release_jobs() -> dict[str, int]:
    """Count this unit's rows: commands retired, tests retired, commands retargeted, their replacements, added, open."""
    return {'retired': len(RETIRED), 'retired_tests': len(RETIRED_TESTS), 'retargeted': len(RETARGETED),
            'replacements': sum(len(new) for new, _ in RETARGETED.values()), 'added': len(ADDED), 'open': len(OPEN)}
