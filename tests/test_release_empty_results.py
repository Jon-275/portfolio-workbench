"""Require an unrun market in the freshly built example and every stored result area."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook

from fresh_risk_fixture import fresh_risk_workbook
from example_values import verify_empty_comparison, verify_empty_results

PROMPT = 'Market risk has not been run. Run market risk to include results.'


def empty_market() -> Workbook:
    """Make a sparse in-memory example without a completed run or any calculated workbook."""
    book = Workbook()
    book.active.title = 'Risk_Data'
    for name in ('Risk_Trials', 'Funding_Path_Data', 'Path_Ledger', 'Summary', 'Risk Results'):
        book.create_sheet(name)
    book['Risk_Data']['Z1'] = 'none'
    book['Risk_Data']['Z5'] = 'incomplete'
    book['Risk_Data']['AB3'] = 0
    book['Summary']['B31'] = book['Risk Results']['B3'] = PROMPT
    return book


class EmptyResultsWidthTests(unittest.TestCase):
    """A stored value anywhere in a captured row must be refused."""

    def test_release_ships_empty(self) -> None:
        """Check the example built for this source, including its visible prompts."""
        example = fresh_risk_workbook()
        verify_empty_results(example)
        verify_empty_comparison(example)

    def reject(self, edits: tuple[tuple[str, str, object], ...]) -> None:
        """Change one cell at a time, requiring each refusal to identify its address."""
        with TemporaryDirectory() as folder:
            copy = Path(folder) / 'example.xlsx'
            book = empty_market()
            self.addCleanup(book.close)
            book.save(copy)
            verify_empty_results(copy)
            for sheet, address, value in edits:
                with self.subTest(sheet=sheet, address=address, value=value):
                    cell = book[sheet][address]
                    original, cell.value = cell.value, value
                    book.save(copy)
                    cell.value = original
                    with self.assertRaisesRegex(ValueError, f'{sheet}!{address}'):
                        verify_empty_results(copy)

    def test_a_value_past_column_c_is_a_stored_path(self) -> None:
        """The last column of both result ranges stays empty even on their last unused rows."""
        self.reject((('Risk_Trials', 'JZ8', 1), ('Risk_Trials', 'JZ2040', 0),
                     ('Funding_Path_Data', 'GBH8', 1), ('Funding_Path_Data', 'GBH10', 0),
                     ('Risk_Trials', 'A2040', 2033), ('Funding_Path_Data', 'A10', 1),
                     ('Path_Ledger', 'H131', 0), ('Path_Ledger', 'N3', 'prior')))

    def test_unrun_state_and_prompts(self) -> None:
        """Incomplete evidence, old IDs and prior-run text cannot stand in for an unrun market."""
        self.reject((('Risk_Data', 'Z1', 'missing'), ('Risk_Data', 'Z5', 'current'),
                     ('Risk_Data', 'AB3', 1), ('Risk_Data', 'Z6', 'completed'),
                     ('Risk_Data', 'Z8', 'prior context'), ('Risk_Data', 'Z14', 0),
                     ('Summary', 'B31', ''), ('Risk Results', 'B3', 'Previous run')))


if __name__ == '__main__':
    unittest.main()
