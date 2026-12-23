"""I12 requires actual replacement checks for named reader transitions."""
from unittest import TestCase

from cutover.dispositions import FORMULA_MODEL_TESTS, MOVES, build_modes, transition


class Dispositions(TestCase):
    """Even a renamed check must retain an actual owner."""

    def test_public_build_modes(self):
        source = ('case ${1:-} in\n  --plain-candidate|--second-candidate) candidate_mode=$1; shift ;;\nesac\n'
                  'audit_mode=--private-candidate\nset -- --test-plain\n')
        self.assertEqual(build_modes(source), ['--plain-candidate', '--second-candidate'])
        with self.assertRaises(ValueError):
            build_modes('')

    def test_transition(self):
        initial = {'keep', *MOVES}
        updated = {'keep', 'added', *(new for new, _ in MOVES.values())}
        out = transition(initial, updated)
        self.assertEqual(out['additions'], ['added'])
        self.assertEqual(out['mapping']['keep'], {'status': 'kept'})
        later = {test for row in FORMULA_MODEL_TESTS for test in row.tests}
        for old, (target, reason) in MOVES.items():
            self.assertEqual(out['mapping'][old], dict(status='retargeted', target=target, reason=reason))
            if target in later:  # moved in one unit, and its new home retired in a later one
                self.assertEqual(transition(initial, updated - {target})['mapping'][old]['status'], 'retired')
                continue
            with self.assertRaises(ValueError):
                transition(initial, updated - {target})
        self.assertEqual(len(later & {target for target, _ in MOVES.values()}), 1)
        with self.assertRaises(ValueError):
            transition(initial | {'lost'}, updated)

    def test_same_name_changed_command(self):
        from cutover.dispositions import compare_inventory
        before = {'step:example:1': {'run': 'python3 original.py'}}
        registry = {'jobs': {'example': {'steps': list(before.values())}}, 'checks': before,
                    'mapping': {'always': {}, 'step:example:1': {}, 'release': {}}, 'publication_rules': ['release']}
        changed = {'step:example:1': {'run': 'python3 unrelated.py'}}
        result = compare_inventory(registry, {'always'}, changed, {'example': {'steps': list(changed.values())}})
        self.assertEqual(result['changed_commands'], ['step:example:1'])
        self.assertEqual(result['publication_rules'], ['release'])
        self.assertFalse(result['entry_accepted'])
        with self.assertRaises(ValueError):
            compare_inventory(registry, set(), changed, registry['jobs'])

    def test_filing_receipt_targets(self) -> None:
        """Keep the input, cell and complete saved-plan claims independently visible."""
        filing = 'test_native_filing_bootstrap.FilingBootstrapTest.test_'
        old = {filing + name for name in ('default_command_remains_on_the_release_bootstrap',
                                          'each_base_field_of_the_filing_receipt_is_its_own_reconcile_figure',
                                          'the_comparator_writes_the_base_fields_of_the_reconciliation_it_ran')}
        current = {filing + 'default_command_uses_current_engine_fixture', filing + 'exact_base_cells',
                   'test_engine_cutover.Cutover.test_shipped_values_equal_python'}
        self.assertEqual(transition(old, current)['additions'], [])
