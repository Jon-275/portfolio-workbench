"""At shipment no unrequested conversion run may supply values or an input key."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook

from example_values import verify_empty_comparison


class InitialComparison(unittest.TestCase):
    """A dormant grid must not masquerade as the results of an actual comparison."""

    def test_initial_comparison(self):
        book = Workbook()
        book.active.title = 'Engine_State'
        book.create_sheet('Conversion Detail')
        book['Engine_State']['B101'] = 'none'
        with TemporaryDirectory() as work:
            path = Path(work) / 'example.xlsx'
            book.save(path)
            verify_empty_comparison(path)
            for sheet, address, value in [('Engine_State', 'B101', 'current'), ('Engine_State', 'H105', 'stale'),
                                          ('Conversion Detail', 'V59', 0)]:
                cell = book[sheet][address]
                original, cell.value = cell.value, value
                book.save(path)
                with self.subTest(address=address), self.assertRaisesRegex(ValueError, address):
                    verify_empty_comparison(path)
                cell.value = original
        book.close()
