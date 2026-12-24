"""Offline controls for the one-time expense transition to stored engine rows."""
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import Mock, call, patch

import one_time_expense_acceptance as expense
from xlsx_read import Cell, Sheet, address_parts


def sheet(name: str, **cells: object) -> Sheet:
    """Build a small fictional result view."""
    data = Sheet(name)
    for key, value in cells.items():
        r, c = address_parts(key)
        data.rows.setdefault(r, {})[c] = Cell(key, value, 'n')
    return data


class ExpenseRoute(TestCase):
    """Test the state change between the two refreshes and the saved trial comparison."""

    def test_stale(self) -> None:
        """An edit invalidates the report but cannot change the posted expense."""
        banner = 'Results are out of date. Calculate.'
        book = {'Engine_State': sheet('Engine_State', B2='stale', B3=banner),
                'Risk_Data': sheet('Risk_Data', Z1='stale'), 'Summary': sheet('Summary', B1=banner),
                'Projection': sheet('Projection', AX6=2050)}
        expense.check_stale(book)
        for name, change in [('Summary', {'B1': banner, 'F12': '1 of 1 paths'}),
                             ('Summary', {'B1': banner, 'K22': 'Risk results are current.'}),
                             ('Summary', {}), ('Risk_Data', {'Z1': 'current'}),
                             ('Projection', {'AX6': 103115})]:
            with self.subTest(name=name), self.assertRaises(AssertionError):
                expense.check_stale({**book, name: sheet(name, **change)})

    def test_posted(self) -> None:
        """A changed amount or missing context in either policy invalidates its row."""
        expected = (1001, 'key', 1, 1, None, 0., 1100., *([None] * 278), 'key')
        values = dict(A9=1001, B9='key', C9=1, D9=1, G9=1100., JZ9='key', F9=0.)
        for changed in ({}, {'G9': 1101.}, {'JZ9': None}, {'E9': 55}):
            row = sheet('Risk_Trials', **(values | changed))
            if changed:
                with self.assertRaises(AssertionError):
                    expense.compare_trial(row, 9, expected)
            else:
                expense.compare_trial(row, 9, expected)

    def test_route(self) -> None:
        """Only the two priced plans run the base and market, with a stale observation in between."""
        with TemporaryDirectory() as directory:
            root = Path(directory)
            refresh = Mock()
            events = []
            refresh.side_effect = lambda *a, **kw: events.append('refresh')
            with patch.object(expense, 'write_values') as write, patch.object(expense, 'check_current') as current, \
                    patch.object(expense, 'edited_report', side_effect=lambda *a: events.append('stale')), \
                    redirect_stdout(StringIO()) as shown:
                expense.verify(root / 'source.xlsm', root, 'office', refresh=refresh)
            # The script's one line is read here, so the progress line of the run holds marks only.
            self.assertRegex(shown.getvalue(), r'\APASS scheduled bills [^\n]+\n\Z')
            self.assertEqual(events, ['refresh', 'stale', 'refresh'])
            self.assertEqual(refresh.call_args_list, [
                call(root / 'entered.xlsx', root / 'saved.xlsx', soffice='office', timeout=600),
                call(root / 'revised.xlsx', root / 'refreshed.xlsx', soffice='office', timeout=600)])
            self.assertEqual(write.call_args_list[1].args[2], {'Inputs': {'C77': 100000}})
            self.assertEqual(current.call_args_list, [call(root / 'entered.xlsx', root / 'saved.xlsx', 2000, 1),
                                                      call(root / 'revised.xlsx', root / 'refreshed.xlsx', 100600, 0)])
