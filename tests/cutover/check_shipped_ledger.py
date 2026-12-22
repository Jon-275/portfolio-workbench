"""Check the saved numeric, literal and blank readback against Python's exact cell layer."""
import unittest

from cutover.shipped_ledger import require_cell
from xlsx_read import Cell


class ShippedLedger(unittest.TestCase):
    def test_preserves_type_and_precision(self):
        good = Cell('G6', 1.0000000000000002, 'n')
        require_cell('Projection', good, good.value)
        require_cell('Projection', Cell('G6', 1, 'n'), 1.0)
        for invalid, expected in ((good, 1.0), (Cell('G6', True, 'b'), 1.0),
                                  (Cell('G6', '1', 's'), 1), (Cell('G6', 0, 'n'), None),
                                  (Cell('G6', 1, 'n', '1'), 1)):
            with self.assertRaisesRegex(ValueError, 'Projection!G6'):
                require_cell('Projection', invalid, expected)
