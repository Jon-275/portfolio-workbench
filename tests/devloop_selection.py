"""Select explicit CP3 tests without changing the measured market or product drivers.

The task commands set FM_FOCUSED=1. Without it the same modules run every case,
including the K7a mutants (ENGINE_MARKET_MUTANTS=1) or native Excel and live
reader checks (ENGINE_NATIVE_EVIDENCE and ENGINE_READER_EVIDENCE). Both routes
require ENGINE_PARITY_REQUIRE_CALC=1. Retain the printed IDs in the task log.

Independently verify the whole matrix via test_market_matrix_receipts and
test_product_state_receipts. No focused result replaces a captured session.
"""
from __future__ import annotations

from collections.abc import Iterable, Iterator, Sequence
import os
from shutil import which
import unittest

import engine_parity

MODULES = {
    'cp3-k7': ('test_engine_market_parity',),
    'cp3-k8b': ('test_engine_conversion_workbook', 'test_engine_product_state', 'test_conversion_transaction'),
}
FOCUS = {
    'cp3-k7': (
        'test_engine_market_parity.MarketRuns.test_market_batch_equals_python_end_state',
        'test_engine_market_parity.PairedBatch.test_independent_full_batches_with_and_without_substitution',
        'test_engine_market_parity.PairedBatch.test_preflight_and_between_legs',
        'test_engine_market_parity.BatchOutcomes.test_review_precedence_and_invalid_transitions',
    ),
    'cp3-k8b': (
        'test_engine_product_state.ProductState.test_base_success',
        'test_engine_product_state.ProductState.test_base_stops_before_write',
        'test_engine_product_state.ProductState.test_inputs_not_ready_is_invalid',
        'test_engine_product_state.ProductState.test_law_edit_turns_stale',
        'test_engine_product_state.ProductState.test_market_setting_edit_keeps_base_current',
        'test_engine_product_state.ProductState.test_plan_input_edit_turns_stale',
        'test_engine_product_state.ProductState.test_restore_brings_back_blank_cells',
        'test_engine_product_state.ProductState.test_restore_fails_too',
        'test_engine_product_state.ProductState.test_second_request_is_busy',
        'test_engine_product_state.ProductState.test_status_precedence',
        'test_engine_product_state.ProductState.test_stopped_write_is_not_current',
        'test_engine_product_state.ProductState.test_write_fails_and_restores',
        'test_conversion_transaction.LiveConversionTransaction.test_two_phase_publication_and_recovery',
    ),
}


def cases(suite: unittest.TestSuite) -> Iterator[unittest.TestCase]:
    """Keep unittest's own ordering and reuse its class and module fixtures."""
    for item in suite:
        if isinstance(item, unittest.TestSuite):
            yield from cases(item)
        else:
            yield item


def choose(inventory: Iterable[unittest.TestCase], names: Sequence[str] | None) -> tuple[list[unittest.TestCase], list[str]]:
    """Partition actual runnable IDs, rejecting missing, duplicate and empty selections."""
    available = {}
    for case in inventory:
        if case.id() in available:
            raise ValueError(f'Duplicate test: {case.id()}')
        available[case.id()] = case
    selected = list(available) if names is None else names
    if not selected or len(set(selected)) != len(selected) or set(selected) - available.keys():
        raise ValueError(f'Empty, duplicated or unavailable selection: {selected}')
    return [available[name] for name in selected], [name for name in available if name not in selected]


class RequiredSuite(unittest.TestSuite):
    """Do not let unittest report a partial run as OK."""

    def run(self, result: unittest.TestResult, debug: bool = False) -> unittest.TestResult:
        """Enforce actual executions, including any skip in a fixture or subtest."""
        expected = self.countTestCases()
        start, skipped, expected_failures = result.testsRun, len(result.skipped), len(result.expectedFailures)
        super().run(result, debug)
        if result.wasSuccessful() and (result.testsRun - start != expected or len(result.skipped) != skipped
                                       or len(result.expectedFailures) != expected_failures):
            raise AssertionError(f'Incomplete run: {result.testsRun - start}/{expected}, '
                                 f'skipped {result.skipped[skipped:]}, '
                                 f'expected failures {len(result.expectedFailures) - expected_failures}')
        return result


def load(loader: unittest.TestLoader, task: str) -> RequiredSuite:
    """Fail closed before fixture setup. Use an explicit class to inventory even the native-only cases."""
    if not engine_parity.calc_required():
        raise ValueError('Set ENGINE_PARITY_REQUIRE_CALC=1.')
    if not engine_parity.SOFFICE or not which(engine_parity.SOFFICE):
        raise ValueError('No executable soffice. Set SOFFICE_BIN.')
    mode = os.environ.get('FM_FOCUSED', '0')
    if mode not in ('0', '1') or loader.testNamePatterns:
        raise ValueError('Use FM_FOCUSED=1 or the full default, without filters.')
    if mode == '0':
        if task == 'cp3-k7' and os.environ.get('ENGINE_MARKET_MUTANTS') != '1':
            raise ValueError('Set ENGINE_MARKET_MUTANTS=1 for all market tests.')
        if task == 'cp3-k8b':
            for key in ('ENGINE_NATIVE_EVIDENCE', 'ENGINE_READER_EVIDENCE'):
                if not os.environ.get(key, '').strip():
                    raise ValueError(f'Set {key} for all product tests.')
    modules = [name + '.ProductState' if name == 'test_engine_product_state' else name for name in MODULES[task]]
    inventory = list(cases(loader.loadTestsFromNames(modules)))
    if loader.errors:
        raise ValueError(loader.errors)
    expected = {'cp3-k7': 25, 'cp3-k8b': 53}[task]
    if len(inventory) != expected:
        raise ValueError(f'{task} inventory changed: {len(inventory)} tests, expected {expected}.')
    layout = [case.id() for case in inventory if case.id().startswith('test_engine_conversion_workbook.')]
    selected, deferred = choose(inventory, [*layout, *FOCUS[task]] if mode == '1' else None)
    print(f'{task} selected {len(selected)}:', *(case.id() for case in selected), sep='\n', flush=True)
    print(f'{task} deferred {len(deferred)}:', *deferred, sep='\n', flush=True)
    return RequiredSuite(selected)
