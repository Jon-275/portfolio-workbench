"""Offline controls. No assertions here constitute product or workflow execution."""
from __future__ import annotations

from collections import Counter
from copy import deepcopy
import os
import unittest
from unittest.mock import patch

import preview_crosswalk as preview


class Crosswalk(unittest.TestCase):
    """Mutate the real graph and index while keeping the production sources untouched."""

    @classmethod
    def setUpClass(cls) -> None:
        cls.data = preview.inventory()

    def test_distinguishes_occurrences_from_owners(self) -> None:
        data = self.data
        self.assertFalse(data['acceptance'])
        self.assertEqual(len(data['ids']), len(set(data['ids'])))
        self.assertGreater(len(data['ids']), 3000)
        self.assertFalse(any(name.startswith(('test_devloop_market.', 'test_devloop_comparison.'))
                             for name in data['ids']))
        self.assertEqual(len(data['tasks']['cp3-k8a']), 8)
        self.assertEqual(len(data['nightly']), 16)
        self.assertEqual(data['ci_gaps'], [])
        self.assertEqual(data['offline'].count(
            'test_base_transaction.CoupledCalculation.test_restore_coupled_mode_before_refresh'), 1)
        for module, count in [('test_devloop_tasks', 25), ('test_devloop_partition', 20),
                              ('test_devloop_product_union', 14)]:
            cases = [name for name in data['ids'] if name.startswith(module + '.')]
            self.assertEqual(len(cases), count)
            self.assertEqual([name for name in data['offline'] if name.startswith(module + '.')], cases)
        self.assertEqual((len(data['offline']), len(preview.owned(data))), (284, 523))
        self.assertEqual(len(data['kernel']), 12)

    def test_structure_gaps_fail_even_before_checking_the_ownership_digest(self) -> None:
        commands = preview.commands(preview.jobs.read())
        key = preview.results.STRUCTURE
        for selector in ('-k CoupledCalculation', 'test_devloop_partition.py', 'test_devloop_tasks.py',
                         'test_devloop_product_union.py', 'test_conversion_isolation.py',
                         'test_market_b3_pilot.py', 'test_cutover_market_preview.py'):
            changed = [pair for pair in commands[key] if selector not in pair[0]]
            self.assertEqual(len(changed), len(commands[key]) - 1)
            with patch.object(preview, 'commands', return_value={**commands, key: changed}), \
                    self.assertRaisesRegex(ValueError, 'Missing CI coverage'):
                preview.ownership(self.data['ids'], self.data['tasks'], self.data['native'])

    def test_cold_stage_chains_partition_the_original_invocations(self) -> None:
        """Count original cases in their true order, never the worker launchers."""
        for parent, chain, sizes, modules in (
            ('cp3-k6b', ['cp3-k6b-base', 'cp3-k6b-audit', 'cp3-k6b'], [1, 1, 12], ['test_engine_ledger_parity']),
            ('cp3-k7a', ['cp3-k7a-generator', 'cp3-k7a-mutants', 'cp3-k7a-paths', 'cp3-k7a'], [13, 1, 7, 13],
             ['test_engine_sum_sites', 'test_engine_market_refusals', 'test_engine_market_parity']),
        ):
            self.assertEqual(self.data['chains'][parent], chain)
            rows = [self.data['tasks'][key] for key in chain]
            self.assertEqual(list(map(len, rows)), sizes)
            self.assertEqual([i for row in rows for i in row], preview.resolve(self.data['ids'], modules))
        self.assertFalse(any(i.startswith(('test_devloop_k6b_', 'test_devloop_k7a_')) for i in self.data['ids']))

    def test_worker_alias_or_population_drift_fails_closed(self) -> None:
        import devloop_partition as partition
        import devloop_partition_gate as gate
        import test_devloop_k6b_base as wrapper

        ledger = partition.GROUPS['cp3-k6b']
        modules = preview.task_modules(preview.register())
        for change in (patch.dict(ledger, first=ledger['audit'], audit=ledger['first']),
                       patch.dict(ledger, audit=ledger['first']), patch.dict(ledger, first=()),
                       patch.dict(gate.ROUTES, {('cp3-k6b', 'audit'): gate.ROUTES['cp3-k6b', 'first']}),
                       patch.object(wrapper, 'PART', 'audit'),
                       patch.object(wrapper, 'load_tests', return_value=unittest.TestSuite())):
            with change, self.assertRaises(ValueError):
                preview.stages(self.data['ids'], modules)

    def test_wrappers_preserve_exact_order_and_complement(self) -> None:
        for task, sizes in (('cp3-k7', [25, 4, 21]), ('cp3-k8b', [53, 22, 31])):
            group = self.data['aliases'][task]
            self.assertEqual([len(group[n]) for n in ('full', 'focused', 'deferred')], sizes)
            self.assertEqual(group['focused'], self.data['tasks'][task])
            self.assertEqual(group['deferred'], [i for i in group['full'] if i not in group['focused']])
            self.assertEqual(len(set(group['full'])), sizes[0])
            self.assertTrue(set(group['full']).issubset(self.data['ids']))

    def test_product_launcher_and_exhaustive_inventory_have_distinct_owners(self) -> None:
        product = self.data['aliases']['cp3-k8b']
        workers = product['workers']
        self.assertEqual({name: len(ids) for name, ids in workers.items()},
                         dict(focus=22, faults=4, context=8, review=4, native=5, reader=1, offline=9))
        self.assertEqual(workers['focus'], product['focused'])
        self.assertCountEqual([i for k, batch in workers.items() if k != 'focus' for i in batch], product['deferred'])
        self.assertEqual(set(workers['native']), set(self.data['native']))
        self.assertEqual(workers['review'][-1],
                         'test_engine_product_state.ProductState.test_shown_verdict_and_age_from_engine')
        prior = product['focused'][:12] + product['focused'][-1:]
        self.assertEqual(preview.ordered_digest(prior),
                         'af547344342665ace86a3ca98757933d50a4e167554e991ff5648a1c9f942115')
        self.assertNotIn('workers', self.data['aliases']['cp3-k7'])
        self.assertTrue(all(i.startswith('test_engine_conversion_parity.') for i in self.data['tasks']['cp3-k8a']))

    def test_product_alias_cannot_substitute_a_launcher_or_complement(self) -> None:
        import devloop_product_union as union
        import test_devloop_comparison as wrapper

        def substitute(role: str) -> unittest.TestSuite:
            """Swap the two four-case workers without changing counts."""
            return suite({'review': 'faults', 'faults': 'review'}.get(role, role))

        suite = union.suite
        with patch.object(union, 'suite', side_effect=substitute), self.assertRaises(ValueError):
            preview.inventory()
        original = wrapper.load_tests

        def wrong_entry(loader: unittest.TestLoader, tests: unittest.TestSuite,
                        pattern: str | None) -> unittest.TestSuite:
            """Select the right IDs, then substitute another single callback."""
            result = original(loader, tests, pattern)
            if os.environ.get('FM_FOCUSED') == '1':
                return preview.selection.RequiredSuite([unittest.FunctionTestCase(lambda: None)])
            return result

        with patch.object(wrapper, 'load_tests', wrong_entry), self.assertRaisesRegex(ValueError, 'launcher'):
            preview.inventory()

    def test_conversion_isolation_and_shown_selectors_stay_on_their_own_routes(self) -> None:
        matrix = self.data['matrix']
        prefix = 'test_conversion_isolation.'
        self.assertEqual([i for i in matrix['conversion'] if i.startswith(prefix)],
                         [prefix + 'InCalc.test_conversion_signed_tie_and_fresh_requests'])
        self.assertEqual([i for i in self.data['offline'] if i.startswith(prefix)],
                         [i for i in self.data['ids'] if i.startswith(prefix + 'Offline.')])
        shown = [i for i in matrix['package'] if i.startswith('test_engine_shown_verdict.')]
        self.assertEqual(len(shown), 9)
        self.assertIn('test_engine_shown_verdict.Offline.test_following_receipt_must_replay_from_intact_inputs', shown)
        self.assertTrue(set(shown).isdisjoint(self.data['offline']))

    def test_receipt_methods_and_five_conditional_excel_cases_stay_separate(self) -> None:
        native = self.data['native']
        self.assertEqual(len(native), 5)
        self.assertTrue(set(native) <= set(self.data['aliases']['cp3-k8b']['deferred']))
        self.assertTrue(set(native).isdisjoint(self.data['matrix']['recovery']))
        self.assertEqual(len(self.data['matrix']['recovery']), 47)
        self.assertIn('test_market_matrix_receipts.Acceptance.test_all_receipts',
                      self.data['tasks']['cp3-market-matrix'])
        self.assertIn('test_product_state_receipts.ProductStateReceipts.test_reconcile',
                      self.data['tasks']['cp3-state-matrix'])

    def test_matrix_repetitions_have_distinct_shard_ownership(self) -> None:
        matrix = self.data['matrix']
        rows = Counter(name for names in matrix.values() for name in names)
        self.assertEqual((len(matrix), sum(rows.values()), len(rows)), (18, 199, 190))
        self.assertEqual(matrix['cutover'], ['test_cutover_market_preview.CandidateInCalc.test_original_and_observed_match'])
        for module, n in (('test_market_b3_pilot.', 22), ('test_cutover_market_preview.PreviewControls.', 5)):
            self.assertEqual(sum(name.startswith(module) for name in self.data['offline']), n)
        self.assertEqual(sorted(n for n in rows.values() if n > 1), [4, 4, 4])
        groups = self.data['partitions']
        readers = [p for i in range(4) for p in groups[f'reader-{i}']]
        self.assertEqual((len(readers), len(set(readers))), (51, 51))
        self.assertEqual(sorted(p for i in range(4) for p in groups[f'grid-{i}']), list(range(1, 14)))

    def test_same_count_changes_cannot_pass(self) -> None:
        for address in (('tasks', 'cp3-k7a'), ('matrix', 'market-kernel'), ('matrix', 'recovery'),
                        ('partitions', 'reader-1'), ('partitions', 'grid-0'), ('aliases', 'cp3-k8b', 'full'),
                        ('aliases', 'cp3-k7', 'deferred'), ('aliases', 'cp3-k7', 'focused'),
                        ('aliases', 'cp3-k8b', 'workers', 'review'),
                        ('kernel',), ('native',), ('nightly',), ('offline',), ('chains', 'cp3-k7a')):
            for mutation in ('swap', 'duplicate', 'substitute', 'missing'):
                changed = deepcopy(self.data)
                rows = changed
                for field in address:
                    rows = rows[field]
                if mutation == 'swap':
                    rows[0], rows[-1] = rows[-1], rows[0]
                elif mutation == 'duplicate':
                    rows[-1] = rows[0]
                elif mutation == 'substitute':
                    rows[-1] = 'test_foreign.Foreign.test_unknown'
                else:
                    rows.pop()
                with self.subTest(address=address, mutation=mutation), self.assertRaises(ValueError):
                    preview.check(changed)

    def test_no_missing_gate_or_extra_discovery_alias(self) -> None:
        changed = deepcopy(self.data)
        changed['ids'].append(changed['ids'][0])
        with self.assertRaises(ValueError):
            preview.check(changed)
        for key, name in [('tasks', 'cp3-market-matrix'), ('tasks', 'cp3-state-matrix'),
                          ('matrix', 'reader-3'), ('aliases', 'cp3-k7')]:
            changed = deepcopy(self.data)
            del changed[key][name]
            with self.assertRaises(ValueError):
                preview.check(changed)

    def test_omitted_or_extra_catalog_case_is_rejected(self) -> None:
        for extra in (False, True):
            changed = deepcopy(self.data)
            if extra:
                changed['ids'].append('test_engine_market_parity.PythonSide.test_unowned')
            else:
                changed['ids'].remove(self.data['native'][1])
            with self.subTest(extra=extra), self.assertRaises(ValueError):
                preview.check(changed)

    def test_positive_kernel_selector_cannot_become_an_expected_failure_or_skip(self) -> None:
        from test_engine_kernel_parity import KernelInLibreOffice

        method = KernelInLibreOffice.test_the_kernel_base_plan_equals_python
        for attr in ('__unittest_skip__', '__unittest_expecting_failure__'):
            with patch.object(method, attr, True, create=True), self.assertRaises(ValueError):
                preview.inventory()

    def test_actual_changed_dispatch_or_owner_fails(self) -> None:
        workflow = preview.jobs.read()
        job = workflow['jobs']['engine_base_calc']
        job['steps'][-1]['run'] = job['steps'][-1]['run'].replace(' -k LiveTransaction', ' -k BaseTransaction')
        with self.assertRaises(ValueError):
            preview.commands(workflow)
        tasks = preview.register()
        tasks['cp3-market-matrix']['acceptance'] += ' -k Controls'
        with self.assertRaises(ValueError):
            preview.task_modules(tasks)
        tasks = preview.register()
        tasks['cp3-k9-0']['depends_on'].remove('cp3-state-matrix')
        with self.assertRaises(ValueError):
            preview.task_modules(tasks)

    def test_alias_change_fails_even_if_module_counts_match(self) -> None:
        focus = preview.selection.FOCUS['cp3-k7']
        with patch.dict(preview.selection.FOCUS, {'cp3-k7': focus[::-1]}), self.assertRaises(ValueError):
            preview.inventory()

    def test_no_execution_and_no_ambient_evidence_or_focus(self) -> None:
        simulated = {'FM_FOCUSED': 'garbage', 'ENGINE_NATIVE_EVIDENCE': 'should-not-be-read',
                     'ENGINE_READER_EVIDENCE': 'should-not-be-read', 'ENGINE_PARITY_REQUIRE_CALC': '0'}
        with patch.dict(os.environ, simulated), patch.object(unittest.TestCase, 'run', side_effect=AssertionError), \
                patch('subprocess.Popen', side_effect=AssertionError):
            self.assertEqual(preview.inventory(), self.data)
            self.assertEqual({key: os.environ[key] for key in simulated}, simulated)
