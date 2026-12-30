"""K6 product checks. Each destructive experiment gets a separate disposable document.

All four reader groups run in parallel with this module. Set ENGINE_READER_EVIDENCE
to their common folder to recheck the complete live corpus here. Native-only cases
require ENGINE_NATIVE_EVIDENCE and a matching Excel receipt set. Calc cannot earn
those five passes.
"""
from __future__ import annotations

from functools import cache
import os
from pathlib import Path
import platform
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import check_workbook_commit
import engine_candidate_workbook as candidate
from fresh_risk_fixture import published_workbook
import native_base_plan
import package_macro
import product_cases as cases
import product_context
import product_faults
import product_review
import reader_refusal_census
import review_seam
import shown_verdict
import test_engine_shown_verdict as verdict
import test_retired_sheet_readers as readers

# The standard module of the published v1.7.0 workbook, which the engine workbook must never hold.
OLD_RUNNER = 'MarketRiskRunner'
NATIVE = ('logical-value-replaced-by-its-text-turns-stale', 'seventeen-digit-entry-makes-context-error', 'pasted-17-digit-input-is-invalid',
          'save-and-reopen-stays-current', 'second-workbook-open-and-active')


class ProductState(unittest.TestCase):
    """Share only checked outcomes, never a document, between related tests."""

    nightly = False

    @classmethod
    def setUpClass(cls) -> None:
        cls.book = candidate.candidate()
        cls.original = shown_verdict.digest(cls.book)
        cls.addClassCleanup(cls.check_origin)
        parent = os.environ.get('ENGINE_PRODUCT_EVIDENCE')
        if parent is None:
            temp = TemporaryDirectory(prefix='product-')
            cls.addClassCleanup(temp.cleanup)
            cls.root = Path(temp.name).resolve()
        else:
            cls.root = Path(parent).resolve()
            cls.root.mkdir(parents=True, exist_ok=False)
        cls.states_root = Path(os.environ.get('ENGINE_PRODUCT_BASE_DIR', cls.root / 'states')).resolve()
        for batch in (cls.states, cls.faults, cls.context, cls.review, cls.native):
            cls.addClassCleanup(batch.cache_clear)

    @classmethod
    def check_origin(cls) -> None:
        if shown_verdict.digest(cls.book) != cls.original:
            raise ValueError('A product check changed the original workbook.')

    @classmethod
    @cache
    def states(cls) -> dict[str, cases.Snapshot]:
        root = cls.states_root
        root.mkdir()
        return cases.execute(cls.book, root)

    @classmethod
    @cache
    def faults(cls) -> tuple[str, ...]:
        return product_faults.run(cls.book, cls.root / 'faults')

    @classmethod
    @cache
    def context(cls) -> tuple[str, ...]:
        return product_context.run(cls.book, cls.root / 'context')

    @classmethod
    @cache
    def review(cls) -> dict:
        return product_review.run(cls.book, cls.root / 'review')

    @classmethod
    @cache
    def native(cls) -> tuple[str, ...]:
        import native_product_receipts
        return native_product_receipts.verify(cls.book, Path(os.environ['ENGINE_NATIVE_EVIDENCE']))

    def assert_state(self, expected: str, *tags: str) -> None:
        for tag in tags:
            with self.subTest(tag=tag):
                self.assertEqual(self.states()[tag][1]['Engine_State', 'B2'], expected)

    def test_base_success(self) -> None:
        self.assert_state('none', 'fresh')
        self.assert_state('current', 'base', 'retry')
        self.assertEqual(self.states()['base'][1]['Engine_State', 'B8'], 61)

    def test_plan_input_edit_turns_stale(self) -> None:
        self.assert_state('stale', 'edited')

    def test_law_edit_turns_stale(self) -> None:
        self.assert_state('stale', 'law')
        self.assert_state('current', 'undo')

    def test_market_setting_edit_keeps_base_current(self) -> None:
        self.assert_state('current', 'risk')
        cases.unchanged(self.states()['base'], self.states()['risk'])

    def test_base_stops_before_write(self) -> None:
        self.assert_state('stale', 'read', 'compute', 'cancel')
        for tag in ('read', 'compute', 'cancel', 'invalid'):
            cases.unchanged(self.states()['base'], self.states()[tag])

    def test_write_fails_and_restores(self) -> None:
        for n in (0, 1, 3, 6, 7, 8, 9):
            with self.subTest(boundary=n):
                cases.unchanged(self.states()['base'], self.states()[f'write{n}'])

    def test_restore_brings_back_blank_cells(self) -> None:
        # Recovery after an interrupted longer plan must clear every prior tail cell.
        for name in ('recover1', 'recover7', 'recover9'):
            cases.unchanged(self.states()['short'], self.states()[name])
            self.assertNotIn(('Projection', 'A65'), self.states()[name][1])

    def test_restore_fails_too(self) -> None:
        self.assert_state('none', 'restore')
        self.assert_state('current', 'recover1')

    def test_stopped_write_is_not_current(self) -> None:
        self.assert_state('none', 'break1', 'break7', 'break9')

    def test_second_request_is_busy(self) -> None:
        # The runner raises an injected fault if the inner request does not report busy.
        self.assertEqual([item.name for item in cases.CASES if item.stage == cases.BUSY],
                         ['short', 'recover1', 'recover7', 'recover9'])
        self.assert_state('current', 'short', 'recover1', 'recover7', 'recover9')

    def test_inputs_not_ready_is_invalid(self) -> None:
        self.assert_state('invalid', 'invalid')
        self.assert_state('current', 'normal')

    def test_status_precedence(self) -> None:
        self.states()
        log = self.states_root / 'captured/results.txt'
        self.assertEqual(log.read_text('ascii').splitlines()[-16:], cases.precedence())

    def test_review_year(self) -> None:
        evidence = self.review()
        self.assertEqual((evidence['year'], evidence['rule'], evidence['detail'], evidence['posted']),
                         (2029, 'StepBudget', 7, 2))
        self.assertEqual(evidence['base_cells_per_read'], 58968)

    def test_review_state_withholds_later_years(self) -> None:
        for key in ('live', 'reopened'):
            self.assertEqual(self.review()['withheld'][key], product_review.COUNTS)

    def test_stale_state_shows_no_ungreyed_ledger_figure(self) -> None:
        self.assertEqual(self.review()['withheld']['stale'], product_review.COUNTS)
        with readers.FormulaView(self.book) as view:
            check = readers.CandidateWorkbookTest('test_stale_ledger_protection')
            check.candidate = view
            check.test_stale_ledger_protection()

    def test_review_seam_absent_from_product(self) -> None:
        for book in (self.book, readers.TRACKED):
            modules = native_base_plan.read_modules(book)
            review_seam.assert_unarmed(modules)
            name = next(key for key in modules if key in ('EngineWalk', OLD_RUNNER))
            modules[name] += '\nmTestReview = True\n'
            with self.assertRaisesRegex(ValueError, 'review test hook'):
                review_seam.assert_unarmed(modules)

    def test_packager_refuses_both_runners(self) -> None:
        package_macro.verify_engine_candidate(self.book)
        modules = native_base_plan.read_modules(self.book)
        modules[OLD_RUNNER] = native_base_plan.read_modules(published_workbook())[OLD_RUNNER]
        with patch.object(package_macro.ExcelFile, 'vba_modules', return_value=modules):
            with self.assertRaisesRegex(ValueError, 'unexpected modules'):
                package_macro.verify_engine_candidate(self.book)

    def test_candidate_never_reaches_release(self) -> None:
        # The published workbook holds the engine from v1.8.0 on, and only with its approved record.
        check_workbook_commit.refuse_unapproved_engine(readers.TRACKED, check_workbook_commit.RELEASE)
        with self.assertRaises(ValueError):
            check_workbook_commit.refuse_engine_parts(self.book)
        rules = readers.CandidateRulesTest('test_the_candidate_is_built_only_under_the_ignored_cache')
        rules.test_the_candidate_is_built_only_under_the_ignored_cache()

    def test_reader_refusal_parity(self) -> None:
        source = os.environ.get('ENGINE_READER_EVIDENCE')
        if source:
            counts = reader_refusal_census.collect(self.book, [Path(source) / f'group-{i}' for i in range(4)])
        else:
            counts = reader_refusal_census.check(self.book)
            print('Reader mapping only here. Four independent live groups are required.')
        self.assertEqual((counts['probes'], counts['unmatched']), (62, 0))

    def test_shown_verdict_and_age_from_engine(self) -> None:
        check = verdict.ShownVerdict()
        check.book = self.book
        # The kept capture is a Mac record. On Linux only the nightly keeps one, so here the run is checked and dropped.
        kept = self.nightly or platform.system() != 'Linux'
        check.check('following', destination=self.root / 'shown' if kept else None, nightly=self.nightly)

    def test_logical_value_replaced_by_its_text_turns_stale(self) -> None:
        self.assertIn('logical-value-replaced-by-its-text-turns-stale', self.native())

    def test_input_cell_error_is_named(self) -> None:
        self.assertIn('input-cell-error-is-named', self.context())

    def test_subnormal_ledger_value_is_refused(self) -> None:
        self.assertIn('subnormal-ledger-value-is-refused', self.faults())

    def test_ledger_negative_zero_written_as_zero(self) -> None:
        self.assertIn('ledger-negative-zero-written-as-zero', self.faults())

    def test_seventeen_digit_entry_makes_context_error(self) -> None:
        self.assertIn('seventeen-digit-entry-makes-context-error', self.native())

    def test_input_negative_zero_context(self) -> None:
        self.assertIn('input-negative-zero-context', self.context())

    def test_input_changes_during_run(self) -> None:
        self.assertIn('input-changes-during-run', self.faults())

    def test_formula_in_a_result_range_is_refused(self) -> None:
        self.assertIn('formula-in-a-result-range-is-refused', self.context())

    def test_written_result_must_show_current(self) -> None:
        self.assertIn('written-result-must-show-current', self.faults())

    def test_save_and_reopen_stays_current(self) -> None:
        self.assertIn('save-and-reopen-stays-current', self.native())

    def test_over_long_text_makes_context_invalid(self) -> None:
        self.assertIn('over-long-text-makes-context-invalid', self.context())

    def test_pasted_17_digit_input_is_invalid(self) -> None:
        self.assertIn('pasted-17-digit-input-is-invalid', self.native())

    def test_derived_share_cell_calculates(self) -> None:
        self.assertIn('derived-share-cell-calculates', self.context())

    def test_entry_literal_replaced_by_equal_formula(self) -> None:
        self.assertIn('entry-literal-replaced-by-equal-formula', self.context())

    def test_input_above_cap_is_refused(self) -> None:
        self.assertIn('input-above-cap-is-refused', self.context())

    def test_calculate_count_per_run(self) -> None:
        self.assertIn('calculate-count-per-run', self.context())

    def test_second_workbook_open_and_active(self) -> None:
        self.assertIn('second-workbook-open-and-active', self.native())


def load_tests(loader: unittest.TestLoader, tests: unittest.TestSuite, pattern: str | None) -> unittest.TestSuite:
    """Report Excel-only cases separately. Never interpret a missing receipt as a pass."""
    if 'ENGINE_NATIVE_EVIDENCE' in os.environ:
        return tests
    native = {'test_' + label.replace('-', '_') for label in NATIVE}
    names = loader.getTestCaseNames(ProductState)
    if not loader.testNamePatterns and (len(names) != 37 or not native.issubset(names)):
        raise ValueError('The product state case inventory changed.')
    print('Excel evidence required separately for', *NATIVE)
    return unittest.TestSuite(ProductState(name) for name in names if name not in native)


if __name__ == '__main__':
    unittest.main()
