"""Exercise the saved engine result reader without running a market calculation."""
from unittest import TestCase

from native_excel_acceptance import engine_fields
from xlsx_read import Cell, Sheet, address_parts


def sample(day: int) -> dict[str, Sheet]:
    """Use separate run clocks and a sparse one-pair trial with three ranked rows."""
    sheets = {s: Sheet(s) for s in ('Risk_Data', 'Risk_Settings', 'Risk_Trials', 'Funding_Path_Data')}
    for name, values in {
        'Risk_Data': {'Z6': 'complete', 'Z7': day + .3, 'Z8': 'key', 'Z9': 'Updated 1 paired path and 33 stress cases.',
                      'Z10': 1, 'Z11': 1, 'Z12': 1, 'Z13': 1, 'Z14': 1},
        'Risk_Settings': {'A44': 'Updated 1 paired path and 33 stress cases.'},
        'Risk_Trials': {'A8': 1, 'AB8': day, 'B8': 'key', 'JZ8': 'key'},
        'Funding_Path_Data': {'A8': 1, 'A9': 1, 'A10': 1},
    }.items():
        for address, value in values.items():
            row, column = address_parts(address)
            sheets[name].rows.setdefault(row, {})[column] = Cell(address, value, 'n')
    return sheets


class SavedBatch(TestCase):
    """The saved comparison covers the complete declared rows, including every blank tail."""

    def test_positions(self) -> None:
        """Reject changed IDs, signatures, blanks, dates and obsolete benchmark captions."""
        expected = sample(46000)
        result = engine_fields(expected, sample(46001), 1)
        self.assertEqual(sum(result.fields.values()), 286 + 3 * 4792 + 6 + 3)
        for name, address, wrong in [('Risk_Data', 'Z14', 2), ('Risk_Data', 'Z9', '0 flexible paths'),
                                     ('Risk_Trials', 'AB8', 46002), ('Risk_Trials', 'JZ8', 'other'),
                                     ('Funding_Path_Data', 'GBG10', 0)]:
            actual = sample(46001)
            row, column = address_parts(address)
            actual[name].rows.setdefault(row, {})[column] = Cell(address, wrong, 'n')
            with self.subTest(address=address):
                self.assertIsNone(engine_fields(expected, actual, 1))
