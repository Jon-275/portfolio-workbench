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
        self.assertEqual([len(data['tasks'][task]) for task in ('cp3-k6b', 'cp3-k7a', 'cp3-k8a')], [14, 34, 8])
        self.assertEqual(len(data['nightly']), 16)
        self.assertEqual(data['ci_gaps'], ['test_base_transaction.CoupledCalculation.test_restore_coupled_mode_before_refresh'])
        self.assertEqual(len(data['kernel']), 12)

    def test_wrappers_preserve_exact_order_and_complement(self) -> None:
        for task, sizes in (('cp3-k7', [25, 4, 21]), ('cp3-k8b', [53, 13, 40])):
            group = self.data['aliases'][task]
            self.assertEqual([len(group[n]) for n in ('full', 'focused', 'deferred')], sizes)
            self.assertEqual(group['focused'], self.data['tasks'][task])
            self.assertEqual(group['deferred'], [i for i in group['full'] if i not in group['focused']])
            self.assertEqual(len(set(group['full'])), sizes[0])
            self.assertTrue(set(group['full']).issubset(self.data['ids']))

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
        self.assertEqual((len(matrix), sum(rows.values()), len(rows)), (17, 196, 187))
        self.assertEqual(sorted(n for n in rows.values() if n > 1), [4, 4, 4])
        groups = self.data['partitions']
        readers = [p for i in range(4) for p in groups[f'reader-{i}']]
        self.assertEqual((len(readers), len(set(readers))), (51, 51))
        self.assertEqual(sorted(p for i in range(4) for p in groups[f'grid-{i}']), list(range(1, 14)))

    def test_same_count_changes_cannot_pass(self) -> None:
        for address in (('tasks', 'cp3-k7a'), ('matrix', 'market-kernel'), ('matrix', 'recovery'),
                        ('partitions', 'reader-1'), ('partitions', 'grid-0'), ('aliases', 'cp3-k8b', 'full'),
                        ('aliases', 'cp3-k7', 'deferred'), ('aliases', 'cp3-k7', 'focused'),
                        ('kernel',), ('native',), ('nightly',)):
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
