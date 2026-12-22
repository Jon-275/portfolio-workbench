"""I12 requires actual replacement checks for named reader transitions."""
from unittest import TestCase

from cutover.dispositions import MOVES, build_modes, transition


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
        for old, (target, reason) in MOVES.items():
            self.assertEqual(out['mapping'][old], dict(status='retargeted', target=target, reason=reason))
            with self.assertRaises(ValueError):
                transition(initial, updated - {target})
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
