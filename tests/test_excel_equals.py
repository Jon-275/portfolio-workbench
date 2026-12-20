"""Verify the precision probe without launching a host application."""

from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from zipfile import ZipFile
from xml.etree import ElementTree

import excel_equals


class EqualsProbe(TestCase):
    """A boolean and its operands must survive in the saved workbook."""

    def test_formulas_and_unmeasured_file(self) -> None:
        """The fixture starts with an error and both exact formulas and no manufactured answer."""
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'probe.xlsx'
            excel_equals.fixture(path)
            with ZipFile(path) as archive:
                sheet = ElementTree.fromstring(archive.read('xl/worksheets/sheet1.xml'))
            self.assertEqual([node.text for node in sheet.findall('./{*}sheetData/{*}row/{*}c/{*}f')],
                             ['NA()', '62-2^-46', 'A1=A2'])
            with self.assertRaises(ValueError):
                excel_equals.readback(path)

    def test_reject_stale_and_incomplete_answers(self) -> None:
        """Zero, text, missing data or a different formula cannot stand in for a native comparison."""
        for got in (None, 0, 'TRUE', 1, 'FALSE'):
            with self.subTest(got=got), self.assertRaises(ValueError):
                excel_equals.observation((62, 62, got), ('=62-2^-46', '=A1=A2'))
        with self.assertRaises(ValueError):
            excel_equals.observation((62, 61, False), ('=62-2^-46', '=A1=A2'))
        with self.assertRaises(ValueError):
            excel_equals.observation((62, 62, True), ('=62', '=A1=A2'))

    def test_distinguish_saved_rounding_from_comparison(self) -> None:
        """A rounded file does not establish how Excel compared the in-memory operands."""
        for equal in (False, True):
            for saved in (62., 62. - 2 ** -46):
                with self.subTest(equal=equal, saved=saved):
                    report = excel_equals.observation((62, saved, equal), ('=62-2^-46', '=A1=A2'))
                    self.assertIs(report['excel_equal'], equal)
                    self.assertIs(report['saved_equal'], saved == 62)
                    self.assertEqual(report['saved_second_hex'], saved.hex())
