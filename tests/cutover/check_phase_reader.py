"""Readiness controls on tiny synthetic sheets, without an office application."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from openpyxl import Workbook

from cutover.phase_reader import read_market_context
from state_catalog import NATIVE_SCHEMA
from state_policy import LEGACY_CA_POLICY_HEADERS


class PhaseReader(unittest.TestCase):
    """Check the boundary between entered settings and the saved market identity."""

    def setUp(self) -> None:
        """Prepare a single-pair offline workbook with no stored results."""
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.path = Path(folder.name) / 'example.xlsx'
        self.book = Workbook()
        self.addCleanup(self.book.close)
        self.book.active.title = 'Inputs'
        for name in ('Projection', 'Risk_Data', 'Market_Paths', 'Risk_Settings'):
            self.book.create_sheet(name)
        for sheet, address, text in LEGACY_CA_POLICY_HEADERS:
            self.book[sheet][address] = text
        self.book['Inputs']['B4'], self.book['Inputs']['B53'] = 1, 95
        risk = self.book['Risk_Data']
        risk['Z1'], risk['Z2'], risk['Z4'] = 'missing', 'retirement-risk-native-v1', 'Excel 1.0'
        market = self.book['Market_Paths']
        market['AL3'], market['BB3'] = 'OK', 'native-risk-v1|n1|'
        self.book['Risk_Settings']['B29'], self.book['Risk_Settings']['B30'] = 1, 2026

    def read(self) -> str:
        """Write only this small fixture and read the selected context."""
        self.book.save(self.path)
        return read_market_context(self.path)

    def test_control_boundaries(self) -> None:
        """Protect the first failing cell and the message displayed for a longer market horizon."""
        self.assertEqual(self.read(), 'native-risk-v1|n1|')
        for sheet, address, value, expected in (
            ('Market_Paths', 'AL3', 'Enter retirement spending', 'Enter retirement spending'),
            ('Market_Paths', 'BB3', 'native-risk-v2|n1|', 'market assumption record is missing'),
            ('Risk_Settings', 'B29', 1001, 'Risk_Settings!B29'),
            ('Risk_Settings', 'B30', True, 'Risk_Settings!B30'),
            ('Risk_Data', 'Z2', 'retirement-risk-native-v3', 'Build the native template'),
        ):
            with self.subTest(address=address):
                cell = self.book[sheet][address]
                original, cell.value = cell.value, value
                with self.assertRaisesRegex(ValueError, expected):
                    self.read()
                cell.value = original

    def test_engine_readiness(self) -> None:
        """Only an unrun engine reaches the catalog reader, which owns the full identity check."""
        state = self.book.create_sheet('Engine_State')
        risk = self.book['Risk_Data']
        risk['Z2'] = NATIVE_SCHEMA
        # The engine workbook holds readiness and the record on its state sheet, not on Market_Paths.
        state['AL3'], state['BB3'] = 'OK', 'native-risk-v6|catalog|'
        with patch('risk_engine.scenario._state_runtime_policy') as validate:
            with self.assertRaisesRegex(ValueError, 'empty market'):
                self.read()
            validate.assert_not_called()
            risk['Z1'] = 'none'
            self.assertEqual(self.read(), 'native-risk-v6|catalog|')
            self.assertEqual(validate.call_args.kwargs, dict(native_market=True, with_state_filing=True,
                                                             with_state_catalog=True))
            validate.side_effect = ValueError('wrong selection')
            with self.assertRaisesRegex(ValueError, 'wrong selection'):
                self.read()
