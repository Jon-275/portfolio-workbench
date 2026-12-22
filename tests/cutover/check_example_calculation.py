"""Small live I7 calculation. Run explicitly on a host with the Calc Python bridge."""
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from openpyxl import Workbook, load_workbook

from example_values import recalculate


class LiveReport(TestCase):
    """Read the calculated report after publishing the stored context."""

    def test_reports_survive_recalculation(self):
        with TemporaryDirectory() as work:
            initial, saved = (Path(work) / name for name in ('initial.xlsx', 'saved.xlsx'))
            book = Workbook()
            state = book.active
            state.title = 'Engine_State'
            state['B5'] = 1
            state['B13'] = '="case 1"'
            state['B2'] = '=IF(EXACT(B13,B14),"current","stale")'
            state.protection.sheet = True
            book.create_sheet('Risk_Data')['Z1'] = '="none"'
            report = book.create_sheet('Summary')
            report['A1'] = '=1/7'
            report['A2'] = '=A1>0'
            report['A3'] = '=IF(A2,"","unexpected")'
            report['A4'] = '=Engine_State!B2'
            book.save(initial)
            book.close()
            recalculate(initial, saved)
            loaded = load_workbook(saved, read_only=True, data_only=True)
            try:
                self.assertEqual(loaded['Engine_State']['B14'].value, 'case 1')
                ratio, flag, blank, text = (row[0] for row in loaded['Summary'].values)
                self.assertNotEqual(float(format(1/7, '.15g')), 1/7)
                self.assertEqual(ratio.hex(), (1/7).hex())
                self.assertIs(flag, True)
                self.assertIn(blank, (None, ''))
                self.assertEqual(text, 'current')
            finally:
                loaded.close()
