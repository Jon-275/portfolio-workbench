"""Keep every original test and script visible as the workbook switches to the engine."""
from __future__ import annotations

import re

FIRST_SALE = 'test_risk_reconcile_first_sale.ShippedExampleTests.'
WALK = 'test_risk_reconcile_walk_undone.'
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
    WALK + 'EndedRuleTests.test_no_report_is_made_when_the_rule_ends_in_a_held_year': (
        WALK + 'EndedRuleTests.test_the_comparison_refuses_a_rule_that_ends_in_a_held_year',
        'An ended workbook rule blocks the historical comparison only.'),
    WALK + 'ShownResultsTests.test_the_cent_search_runs_once_per_reconciliation_whatever_the_trial_count': (
        WALK + 'ShownResultsTests.test_only_the_historical_control_runs_the_cent_search',
        'The historical control retains one cent search and the product report runs zero.'),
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
