"""I7 offline controls for the disposable UNO adapter, without launching Calc."""
from __future__ import annotations

from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import Mock, patch
from zipfile import ZipFile

import example_uno as adapter
import example_uno_worker as worker
import xlsx_values as xlsx

X, R = xlsx.X[1:-1], xlsx.R[1:-1]
EXACT = 1.0000000000000002
SOURCE = ('<c r="A1"><f t="array" ref="A1:B1">1</f></c><c r="B1"/>'
          '<c r="C1"><f t="shared" ref="C1:D1" si="0">A1</f></c><c r="D1"><f t="shared" si="0"/></c>')
TYPES = ('<c r="A1"><v>1</v></c><c r="B1" t="b"><v>1</v></c>'
         '<c r="C1" t="str"><v>x</v></c><c r="D1"><v>0</v></c>')


def package(path: Path, cells: str) -> None:
    """Construct only the sheet and relationship parts this adapter reads."""
    with ZipFile(path, 'x') as book:
        book.writestr('xl/workbook.xml', f'<workbook xmlns="{X}" xmlns:r="{R}"><sheets>'
                      '<sheet name="Report" r:id="a"/><sheet name="Engine_State" r:id="b"/></sheets></workbook>')
        book.writestr('xl/_rels/workbook.xml.rels', '<Relationships><r Id="a" Target="a.xml"/>'
                      '<r Id="b" Target="b.xml"/></Relationships>')
        for name, body in [('a', cells), ('b', '')]:
            book.writestr(f'xl/{name}.xml', f'<worksheet xmlns="{X}"><sheetData>'
                          f'<row r="1">{body}</row></sheetData></worksheet>')
        book.writestr('xl/vbaProject.bin', b'fixture')


class Uno(TestCase):
    """Exercise the package handoff separately from the document calls."""

    def test_package(self) -> None:
        """Use the disposable export for type, never for numbers or source formula text."""
        with TemporaryDirectory() as folder:
            source = Path(folder, 'source.xlsm')
            saved = Path(folder, 'stored.xlsm')
            package(source, SOURCE)
            before = source.read_bytes()

            def run(copy: Path, target: Path, addresses: dict, **options) -> tuple:
                """Supply the pre-save values and the deliberately rounded export."""
                self.assertNotEqual(copy, source)
                self.assertEqual(copy.read_bytes(), before)
                self.assertEqual(set(addresses['Report']), {'A1', 'B1', 'C1', 'D1'})
                package(target, types)
                return ['one', 'two'], {'Report': {'A1': EXACT, 'B1': 1., 'C1': 'x', 'D1': -0.}}

            with patch.object(adapter, '_run', run):
                types = TYPES.replace('t="b"', 't="e"')
                with self.assertRaisesRegex(ValueError, 'Report!B1'):
                    adapter.calculate(source, saved)
                self.assertFalse(saved.exists())
                types = TYPES
                result = adapter.calculate(source, saved)['Report']
            self.assertEqual(result['A1'].hex(), EXACT.hex())
            self.assertIs(result['B1'], True)
            self.assertEqual(result['D1'].hex(), (-0.).hex())
            self.assertEqual(result['C1'], 'x')
            self.assertEqual(source.read_bytes(), before)
            with ZipFile(saved) as book:
                self.assertIn(b'B14', book.read('xl/b.xml'))
                self.assertIn(b'C14', book.read('xl/b.xml'))
                self.assertIn(SOURCE.encode(), book.read('xl/a.xml'))
                self.assertEqual(book.read('xl/vbaProject.bin'), b'fixture')

    def test_bulk(self) -> None:
        """A single bulk read captures four results after the two recalculations."""
        doc, state, risk, report = Mock(), Mock(), Mock(), Mock()
        doc.getSheets.return_value.getByName.side_effect = {
            'Engine_State': state, 'Risk_Data': risk, 'Report': report}.__getitem__
        count, base, live, stored = Mock(), Mock(), Mock(), Mock()
        count.getValue.return_value = 2.
        base.getString.return_value = 'current'
        state.getCellRangeByName.side_effect = {'B2': base, 'B5': count}.__getitem__
        state.getCellRangeByPosition.side_effect = lambda *key: live if key == (1, 12, 2, 12) else stored
        live.getDataArray.return_value = (('a', 'b'),)
        stored.getDataArray.return_value = live.getDataArray.return_value
        state.isProtected.return_value = True
        market = risk.getCellRangeByName.return_value
        market.getString.return_value = 'none'
        field = report.getCellRangeByPosition.return_value
        field.getDataArray.return_value = ((EXACT, 1., 'x', -0.),)
        addresses = {'Report': {f'{column}1': (i, 1) for i, column in enumerate('ABCD', 1)}}
        context, values = worker.snapshot(doc, addresses)
        self.assertEqual(doc.calculateAll.call_count, 2)
        state.getCellRangeByPosition.assert_any_call(1, 13, 2, 13)
        stored.setDataArray.assert_called_once_with((('a', 'b'),))
        self.assertEqual(list(context), ['a', 'b'])
        self.assertEqual(values['Report']['A1'], EXACT)
        field.getDataArray.assert_called_once()
        for status, name in [(base, 'Engine_State!B2'), (market, 'Risk_Data!Z1')]:
            original = status.getString.return_value
            status.getString.return_value = 'stale'
            with self.assertRaisesRegex(ValueError, name):
                worker.snapshot(doc, addresses)
            status.getString.return_value = original
        stored.getDataArray.return_value = (('a', 'changed'),)
        with self.assertRaisesRegex(ValueError, 'Engine_State!B14'):
            worker.snapshot(doc, addresses)
        stored.getDataArray.return_value = live.getDataArray.return_value
        field.getDataArray.return_value = ((None, 1., 'x', -0.),)
        with self.assertRaisesRegex(ValueError, 'Report!A1'):
            worker.snapshot(doc, addresses)
