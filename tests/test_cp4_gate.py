"""The CP3 record and the count of tests: what is left of the CP4 no-movement gate.

While milestone L05 staged inputs, blank ledger fields and law source blocks, this module compared every tree with
the CP3 record and accepted only what a declared list named. Task ``cp5-h7-a`` changes a rule on purpose, so the
comparisons ended there, and the policy movement chain (``policy_moves``, ``test_policy_h7_a``) took their place: it
starts from the same record and holds the same inputs, views, market runs, formulas, literals, looks, names and
engine modules, each with what the policy units changed. ``cutover.dispositions`` names each retired test with the
test that holds it now.

The record (``golden/cp4_gate``) stays as it was written. Here it is pinned, its recorder refuses any other tree, and
the count of tests closes over every task since CP3.
"""

from __future__ import annotations

from unittest import TestCase
from unittest.mock import patch

from cutover import dispositions
import cp4_gate as gate
import ls_record
import precision_moves as moves
import precision_record
from test_cutover_phase_3 import known_tests

MANIFEST_SHA256 = '466f513dada4e3b5fdb22a7e1398de883fb9b6a7e2ae23fe032b667c0fa96eaa'


class Record(TestCase):
    """The record is the CP3 tree's, pinned, and only that tree may write it, once."""

    def test_manifest_is_pinned_and_lists_the_files(self) -> None:
        """The manifest's hash, the commit and trees it names, its counts, and each file and hash it lists."""
        self.assertEqual(precision_record.digest(gate.RECORD), MANIFEST_SHA256)
        found, build, example = gate.manifest(), gate.recorded_build(), gate.recorded_example()
        self.assertEqual((found['schema'], found['stage'], found['cp3_commit'], found['tools_tree'], found['contracts_tree']),
                         (gate.SCHEMA, gate.STAGE, gate.CP3_COMMIT, gate.TOOLS_TREE, gate.CONTRACTS_TREE))
        on_disk = {path.name for path in gate.GOLDEN.iterdir()}
        self.assertEqual(on_disk, {gate.RECORD.name, *found['files']})
        for name, digest in found['files'].items():
            self.assertEqual(precision_record.digest(gate.GOLDEN / name), digest, name)
        self.assertEqual(found['counts'], gate.counts(build, example))
        self.assertEqual([found['counts'][name] for name in ('sheets', 'untouched_sheets', 'formula_cells', 'literal_cells',
                                                             'modules', 'fields', 'view_cells')],
                         [27, 24, 28235, 10803, 31, 414, 414 * 126])
        self.assertEqual(sorted(example['readings']), sorted(gate.READINGS))
        # The record leans on the stage LS record for the engine's figures: that manifest, and the same machine.
        # Scenario 1 is the Example plan of that record, so its market run here is that record's, number for number.
        self.assertEqual((found['ls_manifest_sha256'], found['machine']),
                         (precision_record.digest(ls_record.MANIFEST), ls_record.manifest()['machine']))
        market, first = ls_record.read_market(), example['readings']['1']['market']
        self.assertEqual(first, {**market[moves.ENDINGS], **market['stress_codes']})

    def test_recorder_refuses_any_other_tree(self) -> None:
        """Each wrong state is refused by name, and writing here is refused and changes nothing."""
        trees, other = (gate.TOOLS_TREE, gate.CONTRACTS_TREE), ('0' * 40, gate.CONTRACTS_TREE)
        machine = ls_record.manifest()['machine']
        self.assertIsNone(gate.refusal(trees, trees, '', [], machine))
        for state, said in (((other, trees, '', [], machine), 'folders of this checkout'),
                            ((trees[::-1], trees, '', [], machine), 'folders of this checkout'),
                            ((trees, other, '', [], machine), 'folders of commit'),
                            ((trees, ('', ''), '', [], machine), 'folders of commit'),
                            ((trees, trees, ' M tools/input_order.py', [], machine), 'not clean'),
                            ((trees, trees, '?? scratch.txt', [], machine), 'not clean'),
                            ((trees, trees, '', ['RECORD.json'], machine), 'never written over'),
                            ((trees, trees, '', [], 'linux-x86_64'), 'recorded on')):
            with self.subTest(state=state):
                self.assertIn(said, gate.refusal(*state) or '')
        before = {path.name: precision_record.digest(path) for path in gate.GOLDEN.iterdir()}
        with self.assertRaises(SystemExit) as refused:
            gate.write()
        self.assertRegex(str(refused.exception.code), 'never written over|not clean|folders of')
        self.assertEqual({path.name: precision_record.digest(path) for path in gate.GOLDEN.iterdir()}, before)

    def test_the_count_of_tests_closes(self) -> None:
        """The record of each task of L05 is what it did to the tests, and the records together give the tests of now."""
        current, records = known_tests(), dispositions.LATER_COUNTS
        self.assertEqual([record.task for record in records[:1 + len(gate.TASKS)]], ['cp4-l0', *gate.TASKS])
        gone = {test for record in records for row in record.retired for test in row.tests}
        self.assertEqual(sorted(gone & current), [])
        for record in records:
            with self.subTest(task=record.task):
                elsewhere = {test for other in records if other is not record for test in other.tests}
                own = {test for test in current | gone if test.split('.')[0] in record.modules} - elsewhere
                self.assertEqual((sorted(set(record.tests) - current - gone), sorted(own & set(record.tests))), ([], []))
                self.assertEqual((record.added, record.gone),
                                 (len(own) + len(record.tests), sum(len(row.tests) for row in record.retired)))
                for row in record.retired:
                    self.assertTrue(row.tests and row.reason.strip())
                    self.assertEqual(sorted(set(row.held_by) - current), [], row.reason)
        self.assertEqual(len(current), dispositions.tests_now())
        # Two records that each add tests carry the count in turn; one that does not fit the chain is refused.
        first = records[0]
        more = tuple(first._replace(task=task, added=added, modules=(f'test_{task}',)) for task, added in (('one', 2), ('two', 3)))
        with patch.object(dispositions, 'LATER_COUNTS', (*records, *more)):
            self.assertEqual(dispositions.tests_now(), len(current) + 5)
        for name, value, said in (('LATER_COUNTS', (*records, first), 'Two count records name'),
                                  ('LATER_COUNTS', (*records, more[0]._replace(modules=first.modules)), 'Two count records name'),
                                  ('LATER_COUNTS', (*records, more[0]._replace(gone=10 ** 6)), 'retires 1000000 tests'),
                                  ('LATER_BEFORE', dispositions.LATER_BEFORE + 1, 'the closeout leaves')):
            with self.subTest(said=said), patch.object(dispositions, name, value), self.assertRaisesRegex(ValueError, said):
                dispositions.tests_now()
