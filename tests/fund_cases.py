"""Raw fund and mix cells for the resolver of both engines, with what each case must give.

``base()`` is a plan that both engines accept. A ``Case`` changes some of its cells and names the refusal, or nothing.
A cell is named by its sheet address, so a case reads as a person's edit.
"""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass, field

from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

import fund_layout as layout
import fund_list
from fund_risk import FUNDS
from risk_engine.funds import Cell, FundCells

ASSETS, LIST = layout.ASSET_SHEET, layout.FUND_SHEET
OWN_ROW = layout.OWN_ROWS[0]
Edits = Mapping[tuple[str, str], Cell]
DAMAGED = 'Check the correlations on Fund_List. Use an original copy of the workbook.'


@dataclass(frozen=True)
class Case:
    """One edit of the base cells, the two mix numbers and the refusal it must give, or '' for none."""

    name: str
    edits: Edits
    refusal: str = ''
    working: Cell = 1
    retirement: Cell = 2


@dataclass
class Grid:
    """The cells of the ranges the resolver reads, by sheet and address."""

    cells: dict[tuple[str, str], Cell] = field(default_factory=dict)

    def area(self, sheet: str, first: str, last: str, rows: range) -> tuple[tuple[Cell, ...], ...]:
        """The values of columns ``first`` to ``last`` on some rows."""
        columns = range(column_index_from_string(first), column_index_from_string(last) + 1)
        return tuple(tuple(self.cells.get((sheet, f'{fund_list.get_column_letter(column)}{row}')) for column in columns) for row in rows)


def _base() -> dict[tuple[str, str], Cell]:
    """The cells of a plan of five funds, with three mixes of its own."""
    cells: dict[tuple[str, str], Cell] = {}
    facts = fund_list.facts()
    risk = fund_list._by_fund(fund_list.RISK, 'fund', fund_list.FOLDER)
    table = fund_list._by_fund(fund_list.CORRELATIONS, 'fund', fund_list.FOLDER)
    for row, ticker in zip(layout.LISTED_ROWS, FUNDS, strict=True):
        fact, figures = facts[ticker], fund_list.yields(facts[ticker])
        early = 'N' if fact['type'] in {'US bonds', 'Global bonds, hedged', 'International bonds, hedged', 'Intermediate-term Treasuries', *layout.CAPPED_TYPES} else 'Y'
        values = (ticker, fact['name'], fact['type'], fund_list.RETURNS[fact['type']], round(fund_list.number(fact, 'fund_fee') / 100, 4),
                  float(fund_list.percent(risk[ticker]['volatility_pct'])), figures.ordinary, figures.qualified,
                  None, None, None, None, early, None, None, 'Y' if ticker in fund_list.TREASURY_INTEREST else 'N')
        cells.update({(LIST, f'{column}{row}'): value for column, value in zip(layout.FUND_COLUMNS, values)})
    head = layout.CORRELATION_COLUMN
    for index, ticker in enumerate(FUNDS):
        cells[LIST, f'{fund_list.get_column_letter(head + 1 + index)}{layout.CORRELATION_HEAD_ROW}'] = ticker
        cells[LIST, f'{fund_list.get_column_letter(head)}{layout.FUND_ROW + index}'] = ticker
        for other, second in enumerate(FUNDS):
            cells[LIST, f'{fund_list.get_column_letter(head + 1 + other)}{layout.FUND_ROW + index}'] = float(table[ticker][second])
    for row, (ticker, shares) in enumerate(layout.STARTERS, layout.STARTER_ROW):
        cells[ASSETS, f'A{row}'] = ticker
        cells.update({(ASSETS, f'{column}{row}'): share for column, share in zip(layout.STARTER_COLUMNS, shares)})
    for row, (ticker, _) in zip(layout.PLAN_ROWS, layout.STARTERS):
        cells[ASSETS, f'A{row}'] = ticker
    for start, shares in zip(layout.MIX_ROWS, ((.45, .19, .06, .25, .05), (.35, .15, .05, .35, .10), (.25, .11, .04, .35, .25))):
        for row, share in enumerate(shares, start):
            cells.update({(ASSETS, f'{column}{row}'): share for column in layout.ACCOUNT_COLUMNS})
    return cells


BASE = _base()


def grid(edits: Edits) -> Grid:
    """The base cells with some of them changed."""
    return Grid(BASE | dict(edits))


def raw(edits: Edits) -> FundCells:
    """The cells as the Python resolver takes them."""
    found = grid(edits)
    last = layout.PLAN_FUNDS - 1
    left, top = coordinate_from_string(layout.CORRELATION_AREA.split(':')[0])
    right, bottom = coordinate_from_string(layout.CORRELATION_AREA.split(':')[1])
    table = found.area(LIST, left, right, range(top, bottom + 1))
    first, second, third = (found.area(ASSETS, 'B', 'E', range(row, row + last + 1)) for row in layout.MIX_ROWS)
    return FundCells(tuple(row[0] for row in found.area(ASSETS, 'A', 'A', layout.PLAN_ROWS)), (first, second, third),
                     found.area(ASSETS, 'A', 'F', range(layout.STARTER_ROW, layout.STARTER_ROW + len(layout.STARTERS))),
                     found.area(LIST, 'A', 'Q', range(layout.FUND_ROW, layout.LAST_FUND_ROW + 1)),
                     table[0][1:], tuple(row[0] for row in table[1:]), tuple(row[1:] for row in table[1:]))


def listed_row(ticker: str) -> int:
    """The row of a listed fund on ``Fund_List``."""
    return layout.FUND_ROW + list(FUNDS).index(ticker)


def own(row: int = OWN_ROW, **changes: Cell) -> dict[tuple[str, str], Cell]:
    """The cells of a fund of the person's own, named OWNX, with some of them changed."""
    cells: dict[str, Cell] = {'A': 'OWNX', 'B': 'My own fund', 'C': layout.OWN_TYPE, 'D': .06, 'E': .002, 'F': .14, 'G': .01, 'H': .01,
                              'M': 'Y', 'N': 'VTI', 'O': .95, 'P': 'N'}
    return {(LIST, f'{column}{row}'): value for column, value in (cells | changes).items()}


def _asset(address: str, value: Cell) -> dict[tuple[str, str], Cell]:
    """One edit on Asset_Allocation."""
    return {(ASSETS, address): value}


def _fund(ticker: str, column: str, value: Cell) -> dict[tuple[str, str], Cell]:
    """One edit in the row of a listed fund."""
    return {(LIST, f'{column}{listed_row(ticker)}'): value}


def _account(column: str, start: int, *shares: Cell) -> dict[tuple[str, str], Cell]:
    """The first shares of one account of a mix."""
    return {(ASSETS, f'{column}{start + index}'): share for index, share in enumerate(shares)}


_OWN_PLAN = _asset('A11', 'OWNX')
_VTI = f'{fund_list.get_column_letter(layout.CORRELATION_COLUMN + 1 + list(FUNDS).index("VTI"))}{listed_row("VEA")}'
CASES = (
    Case('base', {}),
    Case('one fund in every row of the plan', {
        **{(ASSETS, f'A{row}'): ticker for row, ticker in zip(layout.PLAN_ROWS, list(FUNDS)[:10])},
        **{key: value for start in layout.MIX_ROWS[:2] for column in layout.ACCOUNT_COLUMNS
           for key, value in _account(column, start, *[.1] * 10).items()}}),
    Case('gap before the last fund', {**_asset('A7', None), **_account('B', 24, .64, 0), **_account('C', 24, .64, None),
                                      **_account('D', 24, .64, ''), **_account('E', 24, .64, 0), **_account('B', 42, .5, 0),
                                      **_account('C', 42, .5, 0), **_account('D', 42, .5, 0), **_account('E', 42, .5, 0)}),
    Case('no fund', {(ASSETS, f'A{row}'): None for row in layout.PLAN_ROWS}, 'Choose at least one fund in Funds in this plan.'),
    Case('ticker is a number', _asset('A8', 5.0), 'Row 8 needs a fund from the list.'),
    Case('ticker is a truth value', _asset('A15', True), 'Row 15 needs a fund from the list.'),
    Case('unknown ticker', _asset('A7', 'ZZZZ'), 'ZZZZ is not in Fund_List. Check its spelling and capital letters.'),
    Case('capital letters count', _asset('A7', 'vti'), 'vti is not in Fund_List. Check its spelling and capital letters.'),
    Case('no wildcard', _asset('A7', 'V*'), 'V* is not in Fund_List. Check its spelling and capital letters.'),
    Case('listed twice', _asset('A9', 'VTI'), 'VTI is listed twice. Keep one.'),
    Case('listed twice with a gap', {**_asset('A15', 'VTI')}, 'VTI is listed twice. Keep one.'),
    Case('own ticker is listed', own(A='VTI'), 'VTI is in the list. Use Your figure instead.'),
    Case('own ticker twice', {**_OWN_PLAN, **own(), **own(OWN_ROW + 7)}, 'OWNX is entered twice in Your own funds. Rename one.'),
    Case('listed ticker damaged', _fund('VOO', 'A', 'VTI'), 'VTI is twice in the listed funds. Use an original copy of the workbook.'),
    Case('own fund', {**_OWN_PLAN, **own()}),
    Case('own fund at the most closeness', {**_OWN_PLAN, **own(O=.99)}),
    Case('own fund at no closeness', {**_OWN_PLAN, **own(O=0.0)}),
    Case('own fund above the most closeness', {**_OWN_PLAN, **own(O=.9900000001)}, 'Enter how closely OWNX follows VTI, from 0 to 0.99.'),
    Case('own fund below no closeness', {**_OWN_PLAN, **own(O=-.01)}, 'Enter how closely OWNX follows VTI, from 0 to 0.99.'),
    Case('own fund without closeness', {**_OWN_PLAN, **own(O=None)}, 'Enter how closely OWNX follows VTI, from 0 to 0.99.'),
    Case('own fund like nothing', {**_OWN_PLAN, **own(N=None)}, 'OWNX needs a listed fund that it moves most like.'),
    Case('own fund like itself', {**_OWN_PLAN, **own(N='OWNX')}, 'OWNX needs a listed fund that it moves most like.'),
    Case('own fund without a return', {**_OWN_PLAN, **own(D=None)}, 'OWNX needs a return.'),
    Case('own fund without a fee', {**_OWN_PLAN, **own(E='')}, 'OWNX needs a fund fee.'),
    Case('own fund with a text volatility', {**_OWN_PLAN, **own(F='low')}, 'OWNX has a volatility that is not a number.'),
    Case('own fund with a negative yield', {**_OWN_PLAN, **own(G=-.01)}, 'OWNX needs an ordinary income yield of 0% or more.'),
    Case('own fund with a negative dividend', {**_OWN_PLAN, **own(H=-.01)}, 'OWNX needs a qualified dividend yield of 0% or more.'),
    Case('own fund with the whole fee', {**_OWN_PLAN, **own(E=1.0)}, 'OWNX needs a fund fee from 0% to less than 100%.'),
    Case('own fund without early-loss choice', {**_OWN_PLAN, **own(M=None)}, 'OWNX needs Y or N for early-loss tests.'),
    Case('own fund in small letters', {**_OWN_PLAN, **own(M='y')}, 'OWNX needs Y or N for early-loss tests.'),
    Case('own fund paying more than it earns', {**_OWN_PLAN, **own(D=0.0, G=.05)}),
    Case('an unfinished own fund outside the plan', own(D=None, N=None)),
    Case('your return', _fund('VTI', 'I', .05)),
    Case('your return of zero', _fund('VTI', 'I', 0.0)),
    Case('your return is a text', _fund('VTI', 'I', '7%'), 'VTI has a return that is not a number.'),
    Case('your return is a truth value', _fund('VTI', 'I', True), 'VTI has a return that is not a number.'),
    Case('your return loses everything', _fund('VTI', 'I', -1.0), 'VTI needs a return above -100%.'),
    Case('your volatility', _fund('VTI', 'J', 0.0)),
    Case('your volatility is negative', _fund('VTI', 'J', -.1), 'VTI needs a volatility of 0% or more.'),
    Case('your yields', {**_fund('VTI', 'K', .003), **_fund('VTI', 'L', .02)}),
    Case('listed figure missing', _fund('VTI', 'F', None), 'VTI needs a volatility.'),
    Case('income above return', _fund('SGOV', 'K', .05),
         "SGOV's income yield is above its return. Lower the yield or raise the return."),
    Case('income at a return whose last digits are lost', {**_fund('SGOV', 'I', .0245), **_fund('SGOV', 'K', .02357795)}),
    Case('income just above the return', {**_fund('SGOV', 'I', .0245), **_fund('SGOV', 'K', .02357796)},
         "SGOV's income yield is above its return. Lower the yield or raise the return."),
    Case('income just at the return', {**_fund('SGOV', 'E', 0.0), **_fund('SGOV', 'K', .035)}),
    Case('income above return on a stock fund', _fund('VTI', 'K', .5)),
    Case('your state-tax answer is N', _fund('SGOV', 'Q', 'N')),
    Case('your state-tax answer is Y', _fund('BND', 'Q', 'Y')),
    Case('your state-tax answer is cleared', _fund('SGOV', 'Q', '')),
    Case('your state-tax answer is in small letters', _fund('SGOV', 'Q', 'y'), 'SGOV needs Y or N for state tax.'),
    Case('your state-tax answer is a number', _fund('SGOV', 'Q', 0.0), 'SGOV needs Y or N for state tax.'),
    Case('listed state-tax answer missing', _fund('VTI', 'P', None), 'VTI needs Y or N for state tax.'),
    Case('listed state-tax answer missing with your own', {**_fund('BND', 'P', None), **_fund('BND', 'Q', 'N')}),
    Case('Treasury interest with a qualified yield', _fund('VTI', 'Q', 'Y'),
         'VTI is marked as Treasury interest, so its qualified dividend yield must be 0%.'),
    Case('Treasury interest with your qualified yield', _fund('SGOV', 'L', .001),
         'SGOV is marked as Treasury interest, so its qualified dividend yield must be 0%.'),
    Case('Treasury interest without a qualified yield', {**_fund('VTI', 'Q', 'Y'), **_fund('VTI', 'L', 0.0)}),
    Case('Treasury interest before income above return', {**_fund('SGOV', 'K', .05), **_fund('SGOV', 'Q', 'x')}, 'SGOV needs Y or N for state tax.'),
    Case('own fund of Treasuries', {**_OWN_PLAN, **own(H=0.0, P='Y')}),
    Case('own fund of Treasuries with a qualified yield', {**_OWN_PLAN, **own(P='Y')},
         'OWNX is marked as Treasury interest, so its qualified dividend yield must be 0%.'),
    Case('own fund without a state-tax answer', {**_OWN_PLAN, **own(P=None)}, 'OWNX needs Y or N for state tax.'),
    Case('own fund answered in the column of listed funds', {**_OWN_PLAN, **own(H=0.0, Q='Y')}),
    Case('own fund closeness before its state-tax answer', {**_OWN_PLAN, **own(O=None, P=None)}, 'Enter how closely OWNX follows VTI, from 0 to 0.99.'),
    Case('a figure of a fund outside the plan', _fund('VOO', 'I', 'x')),
    Case('shares too large to add', _account('B', 24, 1e308, 1e308), 'Taxable adds to over 1000000% in My mix 1. Make it 100%.'),
    Case('own ticker is a number', {**_asset('A11', '2800'), **own(A=2800.0)}, '2800 is not in Fund_List. Check its spelling and capital letters.'),
    Case('account below 100%', _account('D', 24, .40), 'Roth adds to 95% in My mix 1. Make it 100%.'),
    Case('account above 100% in retirement', _account('E', 42, .4512345), 'HSA adds to 110.12345% in My mix 2. Make it 100%.'),
    Case('account far above 100%', _account('B', 24, 20000.0), 'Taxable adds to over 1000000% in My mix 1. Make it 100%.'),
    Case('account within the tolerance', _account('B', 24, .4500000005)),
    Case('account past the tolerance', _account('B', 24, .4500001), 'Taxable adds to 100.00001% in My mix 1. Make it 100%.'),
    Case('share of a missing fund', _account('C', 29, .1), 'My mix 1 has 10% in row 29, but row 11 has no fund. Choose a fund or enter 0%.'),
    Case('share is a text', _account('C', 25, 'x'), 'My mix 1 has a Traditional share in row 25 that is not a number.'),
    Case('share is a truth value', _account('C', 42, True), 'My mix 2 has a Traditional share in row 42 that is not a number.'),
    Case('share is negative', _account('B', 43, -.1), 'My mix 2 has a Taxable share below 0% in row 43.'),
    Case('a broken mix that is not chosen', _account('B', 60, 'x', 5.0)),
    Case('third mix', {}, working=3, retirement=3),
    Case('every starter mix, lowest first', {}, working=4, retirement=5),
    Case('starter mixes in the middle', {}, working=6, retirement=7),
    Case('last starter mix', {}, working=8, retirement=1),
    Case('starter fund missing', _asset('A8', None), 'Add VWO to Funds in this plan, or choose one of your mixes.', 4, 4),
    Case('starter fund at zero may be missing', _asset('A10', None), '', 4, 4),
    Case('starter mix damaged', _asset('B78', .5), 'Starter 100/0 is damaged. Use an original copy of the workbook.', 4, 4),
    Case('starter share is a text', _asset('C79', 'x'), 'Starter 80/20 is damaged. Use an original copy of the workbook.', 5, 4),
    Case('starter share is negative', {**_asset('B78', 1.0), **_asset('B79', -.09), **_asset('B80', .09)},
         'Starter 100/0 is damaged. Use an original copy of the workbook.', 4, 4),
    Case('starter ticker missing', _asset('A82', None), 'Starter 100/0 is damaged. Use an original copy of the workbook.', 4, 4),
    *(Case(f'mix {value!r}', {}, 'Choose an investment mix from the list on Plan Inputs.', value, 1)
      for value in (0.0, 9.0, 1.5)),
    Case('retirement mix', {}, 'Choose an investment mix from the list on Plan Inputs.', 1, -1.0),
    Case('correlation not mirrored', {(LIST, _VTI): .5}, DAMAGED),
    Case('correlation blank', {(LIST, _VTI): None}, DAMAGED),
    Case('correlation ticker damaged', {(LIST, f'AE{listed_row("VTI")}'): 'VOO'}, DAMAGED),
    Case('correlation of a fund outside the plan', {(LIST, f'AF{listed_row("VNQ")}'): None}),
    # The order of the checks: funds row by row, then the working mix, the retirement mix and the correlations.
    Case('first of two funds', {**_asset('A7', 'ZZZZ'), **_asset('A8', 'YYYY')}, 'ZZZZ is not in Fund_List. Check its spelling and capital letters.'),
    Case('fund before account', {**_asset('A7', 'ZZZZ'), **_account('B', 24, 5.0)}, 'ZZZZ is not in Fund_List. Check its spelling and capital letters.'),
    Case('working before retirement', {**_account('B', 24, .4), **_account('B', 42, .3)}, 'Taxable adds to 95% in My mix 1. Make it 100%.'),
    Case('account before correlation', {(LIST, _VTI): .5, **_account('B', 42, .3)}, 'Taxable adds to 95% in My mix 2. Make it 100%.'),
)
