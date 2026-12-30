"""Admission and output boundaries for the disposable native filing comparator."""

from pathlib import Path
from tempfile import TemporaryDirectory
import sys
import unittest
from unittest.mock import patch

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tools'))

import native_filing_bootstrap_acceptance as comparison
from risk_engine.market_batch import MarketTapeReceipt


class FilingBootstrapTest(unittest.TestCase):
    def test_tape_fingerprints_bind_only_priced_values_and_trial_identity(self) -> None:
        """CPI and investment fingerprints respond separately to typed changes."""
        def record(
            *, code: int = 1, year: int = 2027, cpi: float = 1.02,
            rates: tuple[float, float, float, float] = (.05, .04, .03, 0.0),
        ) -> dict[str, str]:
            receipt = MarketTapeReceipt()
            receipt.record(0, code, ((year, cpi),), (rates,))
            return receipt.fingerprints(1)

        baseline = record()
        self.assertEqual(baseline, record(rates=(.05, .04, .03, -0.0)))
        higher_return = record(rates=(.05, .04, .06, 0.0))
        self.assertNotEqual(baseline['return_tape_sha256'], higher_return['return_tape_sha256'])
        self.assertEqual(baseline['inflation_tape_sha256'], higher_return['inflation_tape_sha256'])
        higher_inflation = record(cpi=1.03)
        self.assertEqual(baseline['return_tape_sha256'], higher_inflation['return_tape_sha256'])
        self.assertNotEqual(baseline['inflation_tape_sha256'], higher_inflation['inflation_tape_sha256'])
        for changed_trial in (record(code=1001), record(year=2028)):
            self.assertTrue(all(baseline[field] != changed_trial[field] for field in baseline))
        with self.assertRaisesRegex(ValueError, 'four finite account returns'):
            record(rates=(.05, .04, .03, float('nan')))
        with self.assertRaisesRegex(ValueError, 'positive finite CPI factor'):
            record(cpi=0)

    def test_fingerprints_use_every_saved_position_once_in_saved_order(self) -> None:
        """Interleaved independent pricing matches the saved-order digest."""
        prices, market = ((2027, 1.02),), ((.05, .04, .03, 0.0),)
        saved_order = MarketTapeReceipt()
        saved_order.record(0, 1, prices, market)
        saved_order.record(1, 1001, prices, market)
        interleaved = MarketTapeReceipt()
        interleaved.record(1, 1001, prices, market)
        with self.assertRaisesRegex(ValueError, 'every saved outcome'):
            interleaved.fingerprints(2)
        with self.assertRaisesRegex(ValueError, 'already exists'):
            interleaved.record(1, 1, prices, market)
        interleaved.record(0, 1, prices, market)
        self.assertEqual(interleaved.fingerprints(2), saved_order.fingerprints(2))

    def test_literal_and_cached_run_controls_must_match(self) -> None:
        """A stale or nonliteral run setting cannot certify the 100-pair configuration."""
        raw, cached = Workbook(), Workbook()
        for book in (raw, cached):
            book.active.title = 'Risk_Settings'
            for row, value in enumerate((100, 2026, 1, 0, .015, .5, -.02, .10), 29):
                book.active[f'B{row}'] = value
        self.assertEqual(comparison.run_settings(raw, cached, .02).count, 100)
        for book in (raw, cached):
            book.active['B29'] = 1000
        self.assertEqual(comparison.run_settings(raw, cached, .02).count, 1000)
        for book in (raw, cached):
            book.active['B29'] = 101
        with self.assertRaisesRegex(ValueError, '100 or 1,000'):
            comparison.run_settings(raw, cached, .02)
        for book in (raw, cached):
            book.active['B29'] = 100
        cached.active['B30'] = 2027
        with self.assertRaisesRegex(ValueError, 'matching literal and saved'):
            comparison.run_settings(raw, cached, .02)
        cached.active['B30'] = 2026
        raw.active['B29'] = '=100'
        with self.assertRaisesRegex(ValueError, 'matching literal and saved'):
            comparison.run_settings(raw, cached, .02)

    def test_comparator_requires_a_new_json_output_and_never_opens_excel(self) -> None:
        """The comparator cannot overwrite a workbook or export a market-ready package."""
        with TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / 'draft.xlsx'
            source.touch()
            with patch.object(comparison, 'refresh') as calculate:
                with self.assertRaisesRegex(ValueError, 'new .json'):
                    comparison.compare_filing_candidate(source, root / 'output.xlsx', 'soffice', 10)
                existing = root / 'existing.json'
                existing.write_text('prior')
                with self.assertRaisesRegex(ValueError, 'new .json'):
                    comparison.compare_filing_candidate(source, existing, 'soffice', 10)
                self.assertEqual(existing.read_text(), 'prior')
                calculate.assert_not_called()

    def test_default_command_uses_current_engine_fixture(self) -> None:
        """The standalone acceptance uses the fresh engine workbook at the small qualification size."""
        with patch.object(comparison, 'verify') as verify, patch.object(
            comparison, 'fresh_risk_workbook', return_value=Path('current.xlsm')
        ), patch.object(comparison, 'which', return_value='office'), patch.object(sys, 'argv', ['acceptance']):
            comparison.main()
        verify.assert_called_once()
        self.assertEqual(verify.call_args.args[0], Path('current.xlsm'))
        self.assertEqual(verify.call_args.args[2:], ('office', 100))

    def test_exact_base_cells(self) -> None:
        """Blank, text code and numerical precision survive the change of comparison method."""
        from xlsx_read import Cell

        examples = [(None, None), ('007', 7), (1.0000000000000002, 1.), (0., -0.)]
        for expected, changed in examples:
            cell = Cell('E5', expected, 'str' if isinstance(expected, str) else 'n')
            comparison.check_value('Projection', cell, expected)
            with self.assertRaisesRegex(ValueError, 'Projection!E5'):
                comparison.check_value('Projection', Cell('E5', 0 if expected is None else changed, 'n'), expected)
            with self.assertRaisesRegex(ValueError, 'Projection!E5'):
                comparison.check_value('Projection', Cell('E5', expected, 'n', '1'), expected)


if __name__ == '__main__':
    unittest.main()
