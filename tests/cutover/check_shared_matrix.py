"""Small K9-1 engine admission and stale-state fixtures without running any workbook host."""
from pathlib import Path
from unittest import TestCase
from unittest.mock import patch

import six_state_release_matrix as matrix
from xlsx_read import Cell, Sheet, address_parts


def put(sheet: Sheet, ref: str, value: object, formula: str | None = None) -> None:
    """Set a single typed cell in a sparse, in-memory sheet."""
    row, col = address_parts(ref)
    sheet.rows.setdefault(row, {})[col] = Cell(ref, value, 'str' if isinstance(value, str) else 'n', formula)


def phase(status: str, live: str, stored: str, clock: float) -> dict[str, Sheet]:
    """A one-chunk base and one market identity with three saved ranks."""
    state, data, market = Sheet('Engine_State'), Sheet('Risk_Data'), Sheet('Market_Paths')
    put(state, 'B2', status, 'status')
    put(state, 'B5', 1)
    put(state, 'B13', live, 'live')
    put(state, 'B14', stored)
    put(data, 'Z1', status, 'status')
    put(data, 'Z6', 'complete')
    put(data, 'Z7', clock)
    put(data, 'Z8', 'market-' + stored)
    for row in range(12, 15):
        put(data, f'Z{row}', row)
    put(market, 'BB3', 'market-' + live, 'live')
    return {sheet.title: sheet for sheet in (state, data, market)}


class SharedMatrix(TestCase):
    """Admissions must distinguish prior and new calculations even when labels look plausible."""

    def test_engine_admission(self) -> None:
        """The actual module, action and clean-store checks must all run before staging."""
        candidate = Path('fixture.xlsm')
        with (patch.object(matrix, 'verify_engine_candidate') as project,
              patch.object(matrix, 'summary_actions', return_value=matrix.ENGINE_ACTIONS) as actions,
              patch.object(matrix, 'audit_package') as privacy,
              patch.object(matrix, 'verify_empty_results') as market,
              patch.object(matrix, 'verify_empty_comparison') as conversion,
              patch.object(matrix, 'Workbook') as book):
            book.return_value.__enter__.return_value = phase('current', 'base', 'base', 0)
            matrix.check_native_package(candidate)
            for check in (project, actions, privacy, market, conversion):
                check.assert_called_once_with(candidate)
            actions.return_value = matrix.ENGINE_ACTIONS[:-1]
            with self.assertRaisesRegex(ValueError, 'Summary'):
                matrix.check_native_package(candidate)

    def test_restored_plan_and_stale_market(self) -> None:
        """A stale observation must preserve the original base and market until the rerun."""
        before = phase('current', 'edited', 'edited', 46100.25)
        stale = phase('stale', 'normal', 'edited', 46100.25)
        after = phase('current', 'normal', 'normal', 46100.5)
        matrix.check_transition(before, stale, after)
        for book, sheet, address, replacement in (
            (before, 'Engine_State', 'B2', 'none'), (stale, 'Engine_State', 'B2', 'current'),
            (after, 'Engine_State', 'B2', 'stale'), (stale, 'Engine_State', 'B14', 'different'),
            (after, 'Engine_State', 'B13', 'different'), (stale, 'Risk_Data', 'Z13', 99),
            (after, 'Risk_Data', 'Z7', 46100.25), (stale, 'Risk_Data', 'Z1', 'current'),
        ):
            with self.subTest(sheet=sheet, address=address):
                cell = book[sheet][address]
                put(book[sheet], address, replacement, cell.formula)
                with self.assertRaises(ValueError):
                    matrix.check_transition(before, stale, after)
                put(book[sheet], address, cell.value, cell.formula)

    def test_rank_witnesses(self) -> None:
        """The result metadata, displayed selectors and funding rows all show the same three IDs."""
        data, funding = Sheet('Risk_Data'), Sheet('Funding_Path_Data')
        ids = (117, 501, 909)
        for index, code in enumerate(ids):
            put(data, f'Z{12 + index}', code)
            put(data, f'AX{5 + index}', code, 'selector')
            put(funding, f'A{8 + index}', code)
        book = {sheet.title: sheet for sheet in (data, funding)}
        matrix.check_ranks(book, ids)
        for sheet, address in ((data, 'Z14'), (data, 'AX6'), (funding, 'A8')):
            cell = sheet[address]
            put(sheet, address, 500, cell.formula)
            with self.assertRaisesRegex(ValueError, 'rank'):
                matrix.check_ranks(book, ids)
            put(sheet, address, cell.value, cell.formula)
