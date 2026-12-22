"""K9-1 formula caches preserve formula XML and the original typed result."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from lxml import etree as E

from xlsx_values import X, R, formula_pins, write_cached_results

PART = 'xl/worksheets/sheet1.xml'
FORMULA = b'<f ref="A1:A2" t="shared" si="0">1.0/7</f>'
RATIO = 1.0000000000000002


def fixture(path: Path, formula: bytes = FORMULA) -> None:
    """Use a shared group, an array, and one literal on a small sheet."""
    with ZipFile(path, 'w') as archive:
        archive.writestr('xl/workbook.xml', f'<workbook xmlns="{X[1:-1]}" xmlns:r="{R[1:-1]}">'
                         '<sheets><sheet name="Report" r:id="r1"/></sheets></workbook>')
        archive.writestr('xl/_rels/workbook.xml.rels',
                         '<Relationships><Relationship Id="r1" Target="worksheets/sheet1.xml"/></Relationships>')
        archive.writestr(PART, f'<worksheet xmlns="{X[1:-1]}"><sheetData>'.encode() +
                         b'<row r="1"><c r="A1">' + formula + b'<v>1</v></c>'
                         b'<c r="B1"><f t="array" ref="B1:B2">A1:A2</f><v>0</v></c>'
                         b'<c r="C1"><v>12</v></c></row>'
                         b'<row r="2"><c r="A2"><f t="shared" si="0" /></c>'
                         b'<c r="B2" t="n"><v>0</v></c></row></sheetData></worksheet>')
        archive.writestr('xl/vbaProject.bin', b'unchanged')


class CacheWriter(unittest.TestCase):
    """The in-place writer either updates every supplied result or leaves the input untouched."""

    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.path = Path(folder.name) / 'example.xlsm'
        fixture(self.path)
        self.results = dict(A1=RATIO, A2=-0.0, B1=' a < b & c\r', B2=True)
        self.pins = formula_pins(self.path)

    def test_write_cached_results(self):
        result = write_cached_results(self.path, 'Report', self.results, pins=self.pins)
        self.assertEqual(result.negative_zeros, ['Report!A2'])
        self.assertEqual(result.type_changes, ['Report!B1', 'Report!B2'])
        with ZipFile(self.path) as book:
            self.assertEqual(book.read('xl/vbaProject.bin'), b'unchanged')
            raw = book.read(PART)
        self.assertIn(FORMULA, raw)
        self.assertIn(b'<f t="shared" si="0" />', raw)
        cells = {c.get('r'): (c.get('t', 'n'), c.findtext(X + 'v')) for c in E.fromstring(raw).iter(X + 'c')}
        self.assertEqual(cells, dict(A1=('n', repr(RATIO)), A2=('n', '0.0'),
                                     B1=('str', self.results['B1']), B2=('b', '1'), C1=('n', '12')))
        self.assertEqual(formula_pins(self.path), self.pins)

    def test_refuses_unusable_results(self):
        before = self.path.read_bytes()
        for changes in (dict(B1=1e-310), dict(B1=None), dict(B1=float('nan')), dict(C1=9), dict(B1=ValueError())):
            with self.subTest(changes=changes), self.assertRaisesRegex(ValueError, 'Report![BC]1'):
                write_cached_results(self.path, 'Report', self.results | changes, pins=self.pins)
            self.assertEqual(before, self.path.read_bytes())
        del self.results['B2']
        with self.assertRaisesRegex(ValueError, 'Report!B2'):
            write_cached_results(self.path, 'Report', self.results, pins=self.pins)

    def test_refuses_changed_formula(self):
        fixture(self.path, FORMULA.replace(b'/7', b'/8'))
        with self.assertRaisesRegex(ValueError, 'Report'):
            write_cached_results(self.path, 'Report', self.results, pins=self.pins)
