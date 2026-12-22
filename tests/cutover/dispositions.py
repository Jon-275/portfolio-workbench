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
