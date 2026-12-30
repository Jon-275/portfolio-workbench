"""K9-1 writer fixtures. No host application or external workbook needed."""
from __future__ import annotations

import json
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

import candidate_layout as layout
from cell_numbers import CellNumbers, SubnormalValue
import example_values as writer
from risk_engine.ledger_view import View
from xlsx_values import write_values


def priced() -> View:
    """One posting, one real blank, a text code and two values Calc could change."""
    cells = {(sheet, row, col): None for sheet, headers in layout.headers().items()
             for col, _ in headers for row in range(5, 131)}
    cells['Projection', 5, 'C'] = 35.
    cells['Projection', 6, 'C'] = 36.
    cells['Projection', 6, 'D'] = '007'
    cells['Projection', 6, 'G'] = 1.0000000000000002
    zero = ('Cash_Flow', 6, 'A')
    cells[zero] = 0.
    return View({**cells, zero: -0.}, cells, (zero,), 1)


def draft(path: Path) -> None:
    """Create an empty workbook with the candidate's sheet names and literal cells."""
    book = Workbook()
    del book['Sheet']
    for sheet in (*layout.SHEETS, 'Engine_State', 'Risk_Data', 'Risk_Trials', 'Funding_Path_Data',
                  'Summary', 'Risk Results', 'Path_Ledger'):
        book.create_sheet(sheet)
    book.create_sheet('Conversion Detail')
    book['Engine_State']['B101'] = 'none'
    book['Engine_State']['B5'] = 2
    book['Risk_Data']['Z5'] = 'incomplete'
    book['Risk_Data']['AB3'] = 0
    book['Summary']['B31'] = book['Risk Results']['B3'] = writer.NOT_RUN
    book['Projection']['G130'] = 999
    book.save(path)
    book.close()


class ExampleValues(TestCase):
    """Only a successful second pass may publish the exact draft."""

    def test_second_write(self) -> None:
        """Exercise both actual XML writes around a simulated 15-digit save."""
        with TemporaryDirectory() as folder:
            src, out = (Path(folder) / name for name in ('start.xlsm', 'end.xlsm'))
            draft(src)

            def calculate(initial: Path, saved: Path) -> CellNumbers:
                """Model a lossy save with updated status and context caches."""
                self.assertEqual(self.cells(initial)['G6'].hex(), float(1.0000000000000002).hex())
                write_values(initial, saved, {'Projection': {'G6': 1.0}, 'Risk_Data': {'Z1': 'none'},
                             'Engine_State': {'B2': 'current', 'B13': 'a', 'C13': 'b', 'B14': 'a', 'C14': 'b'}})
                return CellNumbers(['Summary!A1'])

            with patch.object(writer, 'base_view', return_value=priced()) as price:
                result = writer.write_example(src, out, recalculate=calculate)
                price.assert_called_once_with(src)
            self.assertEqual(result.negative_zeros, ('Cash_Flow!A6', 'Summary!A1'))
            self.assertEqual(result.negative_zero_count, 2)
            values = self.cells(out)
            self.assertEqual(values['D6'], '007')
            self.assertEqual(values['G6'].hex(), float(1.0000000000000002).hex())
            self.assertIsNone(values['G130'])
            book = load_workbook(out, read_only=True, data_only=True)
            try:
                self.assertEqual(float(book['Cash_Flow']['A6'].value).hex(), float(0).hex())
                state = book['Engine_State']
                self.assertEqual([state[f'B{i}'].value for i in range(6, 11)], [None, None, 2, 35, 36])
                self.assertEqual(json.loads(state['B12'].value)['status'], 'not for release')
            finally:
                book.close()

    def cells(self, path: Path) -> dict:
        """Read the actual ledger types and values back from the saved file."""
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            return {addr: book['Projection'][addr].value for addr in ('D6', 'G6', 'G130')}
        finally:
            book.close()

    def test_no_publication_on_error(self) -> None:
        """Reject a mismatched chunk, partial market or stale path before publication."""
        with TemporaryDirectory() as folder:
            src, out = (Path(folder) / name for name in ('start.xlsm', 'end.xlsm'))
            draft(src)
            data = {'Risk_Data': {'Z1': 'none'},
                    'Engine_State': {'B2': 'current', 'B13': 'a', 'C13': 'b', 'B14': 'a', 'C14': 'b'}}

            def calculate(initial: Path, saved: Path) -> CellNumbers:
                """Plant one inconsistent observation in a cached sheet."""
                return write_values(initial, saved, {**data, sheet: {**data.get(sheet, {}), cell: value}})

            for sheet, cell, value in [('Engine_State', 'C14', 'c'), ('Risk_Data', 'Z1', 'missing'),
                                       ('Risk_Data', 'Z14', 1), ('Path_Ledger', 'H7', 1)]:
                with self.subTest(cell=cell), patch.object(writer, 'base_view', return_value=priced()):
                    with self.assertRaises(ValueError):
                        writer.write_example(src, out, recalculate=calculate)
                    self.assertFalse(out.exists())
            view = priced()
            view.values['Cash_Flow', 6, 'A'] = 5e-324
            with patch.object(writer, 'base_view', return_value=view), self.assertRaisesRegex(SubnormalValue, 'A6'):
                writer.write_example(src, out, recalculate=calculate)
            self.assertFalse(out.exists())
