"""Where the funds, the mixes and their figures stand on ``Asset_Allocation`` and ``Fund_List``.

The builder, both engines' readers and the checks take the addresses from here. ``EngineFunds.bas`` holds the
few row numbers its messages name; a test compares them.
"""

from __future__ import annotations

import candidate_layout


def get_column_letter(index: int) -> str:
    """The letters of a column from its number. The check of a tracked workbook imports this module without openpyxl."""
    letters = ''
    while index:
        index, rest = divmod(index - 1, 26)
        letters = chr(ord('A') + rest) + letters
    return letters


ASSET_SHEET, FUND_SHEET = 'Asset_Allocation', 'Fund_List'
# A5 of Asset_Allocation tells this layout from the five asset classes of v1.8.0 and earlier.
MARKER, MARKER_TEXT, CLASS_MARKER_TEXT = 'A5', 'Fund', 'Asset class'
# The funds of the plan: ten rows, the ticker in column A.
PLAN_ROW, PLAN_FUNDS = 6, 10
PLAN_ROWS = range(PLAN_ROW, PLAN_ROW + PLAN_FUNDS)
ACCOUNTS = ('Taxable', 'Traditional', 'Roth', 'HSA')
ACCOUNT_COLUMNS = 'BCDE'
# The three mixes a person types. Each has its name two rows above the first fund, then a header row.
MIX_ROW, MIX_STRIDE = 24, 18
MY_MIXES = ('My mix 1', 'My mix 2', 'My mix 3')
MIX_ROWS = tuple(MIX_ROW + MIX_STRIDE * index for index in range(len(MY_MIXES)))
MIX_NAME_CELLS = tuple(f'A{row - 2}' for row in MIX_ROWS)
# The starter mixes: a fund a row, a mix a column, the same shares in every account. They are locked.
STARTER_ROW = 78
STARTER_COLUMNS = 'BCDEF'
STARTER_MIXES = ('Starter 100/0', 'Starter 80/20', 'Starter 60/40', 'Starter 40/60', 'Starter 20/80')
STARTERS = (
    ('VTI', (0.65, 0.52, 0.39, 0.26, 0.13)),
    ('VEA', (0.26, 0.21, 0.16, 0.10, 0.05)),
    ('VWO', (0.09, 0.07, 0.05, 0.04, 0.02)),
    ('BND', (0.0, 0.10, 0.25, 0.40, 0.55)),
    ('SGOV', (0.0, 0.10, 0.15, 0.20, 0.25)),
)
MIX_NAMES = (*MY_MIXES, *STARTER_MIXES)
# Fund_List: 35 listed funds, then eight of the person's own, in columns A to Q.
FUND_ROW, LISTED, OWN = 5, 35, 8
LISTED_ROWS = range(FUND_ROW, FUND_ROW + LISTED)
OWN_ROWS = range(FUND_ROW + LISTED, FUND_ROW + LISTED + OWN)
LAST_FUND_ROW = OWN_ROWS[-1]
FUND_COLUMNS = 'ABCDEFGHIJKLMNOPQ'
YOUR_COLUMNS = 'IJKL'
# Whether the fund pays Treasury interest, which state income tax leaves out: the listed answer (a person's own answer for
# a fund of their own), and a person's answer for a listed fund.
STATE_COLUMN, YOUR_STATE_COLUMN = 'P', 'Q'
STATUS_COLUMN, BORROWED_COLUMN = 'R', 'T'
OWN_ENTRY_COLUMNS = 'ABDEFGHMNOP'
OWN_TYPE = 'Your own fund'
# What an empty row for a fund of a person's own holds: its interest is taxed by the state until the person says otherwise.
OWN_START = {STATE_COLUMN: 'N'}
# The correlations stand to the right: the tickers in row 4 and in the first column, the figures from the next on.
CORRELATION_HEAD_ROW, CORRELATION_COLUMN = 4, 31
CORRELATION_AREA = (f'{get_column_letter(CORRELATION_COLUMN)}{CORRELATION_HEAD_ROW}:'
                    f'{get_column_letter(CORRELATION_COLUMN + LISTED)}{FUND_ROW + LISTED - 1}')
# Hidden cells to the right of the correlations, after one free column: what the plan uses of each fund, the first
# problem of its figures one by one and then of its other entries, its first problem of all, the text of its listed
# figures, what a person should know of it, and that in a few words for the report. They move with the number of
# listed funds.
_HIDDEN = ('entered', 'fee', 'volatility', 'ordinary', 'qualified', 'net', 'early', 'base', 'closeness', *[f'figure {place}' for place in range(5)],
           'entries', 'problem', 'watch', 'note', 'tag', 'exempt', 'state', 'watched')
_PLACES = {name: get_column_letter(CORRELATION_COLUMN + LISTED + 2 + place) for place, name in enumerate(_HIDDEN)}
USED = {name: _PLACES[name] for name in ('entered', 'fee', 'volatility', 'ordinary', 'qualified', 'net', 'early', 'base', 'closeness',
                                         'problem', 'watch', 'note', 'tag', 'exempt')}
# The first and the last of these hidden columns.
HIDDEN_COLUMNS = _PLACES[_HIDDEN[0]], _PLACES[_HIDDEN[-1]]
# The first problem of each of a fund's five figures, each after the one before, and then of its other entries.
FIGURE_CHECKS, ENTRY_CHECK = tuple(_PLACES[f'figure {place}'] for place in range(5)), _PLACES['entries']
# The first problem of a fund up to its state-tax answer.
STATE_CHECK = _PLACES['state']
# The texts of the listed figures, joined for a few funds at a time from the first fund row down. The run context has
# room for a limited number of cells, and one cell for each fund would not fit.
WATCHED, WATCH_GROUP = _PLACES['watched'], 7
# Hidden cells of Asset_Allocation, one row a fund of the plan (and a starter fund): its place in Fund_List, what the plan
# uses of it, and its shares in the four accounts of the two chosen mixes.
PLACE = 'X'
PLAN_USED = {'entered': 'Y', 'fee': 'Z', 'volatility': 'AA', 'ordinary': 'AB', 'qualified': 'AC', 'net': 'AD', 'early': 'AE',
             'base': 'AF', 'closeness': 'AG', 'exempt': 'BL'}
WORKING_COLUMNS, RETIREMENT_COLUMNS = ('AH', 'AI', 'AJ', 'AK'), ('AL', 'AM', 'AN', 'AO')
FUND_PROBLEM, MIX_PROBLEMS, PAIR_COLUMN, LABEL_CHECK, NOTE, SPREAD = 'AP', ('AQ', 'AR', 'AS', 'AT', 'AU'), 49, 'BG', 'BH', 'BI'
# The text the printed plan gives each fund, and below the shares in retirement the part of each account that the
# early-loss tests lower.
PRINTED, LOSS_ROW = 'BK', PLAN_ROW + PLAN_FUNDS
# The correlations of the plan's funds, shown from this column on: the tickers above and beside them.
SHOWN_COLUMN, SHOWN_HEAD_ROW = 12, 5
PROBLEM_CELL, NOTE_CELL = 'A16', 'A17'
WORKING_CHECK, RETIREMENT_CHECK, FUND_CHECK = 'B94', 'B95', 'B96'
PORTFOLIO_ROW = 112
# What a person reads when the locked correlations cannot be used together.
DAMAGED = 'Check the correlations on Fund_List. Use an original copy of the workbook.'
# A fund of these types cannot pay more interest than it earns, year after year.
CAPPED_TYPES = ('T-bills', 'Short-term Treasuries')
MOST_CLOSENESS = 0.99
START_CLOSENESS = 0.95


# The text of each starter fund's shares, watched like the listed figures.
STARTER_WATCH = 'BJ'


def tables_whole() -> str:
    """The test, for a formula on any sheet, that each pair of the plan's funds has a usable correlation and right labels."""
    first, last = get_column_letter(PAIR_COLUMN), get_column_letter(PAIR_COLUMN + PLAN_FUNDS - 1)
    top, end = PLAN_ROWS[0], PLAN_ROWS[-1]
    return (f'SUM({ASSET_SHEET}!${first}${top}:${last}${end},{ASSET_SHEET}!${LABEL_CHECK}${top}:${LABEL_CHECK}${end})='
            f'{PLAN_FUNDS * (PLAN_FUNDS + 1)}')


def shown_correlation(row: int, column: int) -> str:
    """The cell of the correlation of two funds of the plan, by their places from 0."""
    return f'{get_column_letter(SHOWN_COLUMN + 1 + column)}{PLAN_ROWS[row]}'


def printed_funds() -> str:
    """The funds of the plan with the figures to note, as one text for the printed plan."""
    return '&'.join(f'{ASSET_SHEET}!${PRINTED}${row}' for row in PLAN_ROWS)


def no_loss_held(age: str) -> str:
    """The test that no account with money from an age on holds a fund the early-loss tests lower.

    The base plan's balances are read from the year before, so the opening balance of the first year counts. With no
    such fund held, each test is the base plan again.
    """
    ages = candidate_layout.column_range('projection.primary_age')
    accounts = zip(RETIREMENT_COLUMNS, ('taxable_balance', 'traditional_balance', 'roth_balance', 'hsa_balance'), (25, 26, 27, 31))
    parts = (f'{ASSET_SHEET}!${column}${LOSS_ROW}*(SUMIF({ages},">="&{age}-1,{candidate_layout.column_range(f"projection.{balance}")})'
             f'+IF({age}<=Inputs!$B$8,Inputs!$B${opening},0)>0)' for column, balance, opening in accounts)
    return f'{"+".join(parts)}=0'


def watch_groups() -> tuple[tuple[str, tuple[int, ...]], ...]:
    """Each cell that joins the texts of some listed funds, with the rows of those funds. Every listed fund is in one."""
    rows = tuple(LISTED_ROWS)
    return tuple((f'{WATCHED}{FUND_ROW + place}', rows[start:start + WATCH_GROUP])
                 for place, start in enumerate(range(0, len(rows), WATCH_GROUP)))


def watch_cells() -> tuple[tuple[str, str], ...]:
    """The locked cells that hold, as texts, what the listed funds and each starter mix give an engine.

    The run context and the market record hold them, so a listed figure changed on an unprotected sheet marks the
    results out of date.
    """
    return (*((FUND_SHEET, cell) for cell, _ in watch_groups()),
            *((ASSET_SHEET, f'{STARTER_WATCH}{row}') for row in range(STARTER_ROW, STARTER_ROW + len(STARTERS))))


def entry_cells() -> dict[str, frozenset[str]]:
    """The cells a person fills on each of the two sheets."""
    assets = {f'A{row}' for row in PLAN_ROWS} | set(MIX_NAME_CELLS)
    assets |= {f'{column}{row + offset}' for row in MIX_ROWS for offset in range(PLAN_FUNDS) for column in ACCOUNT_COLUMNS}
    funds = {f'{column}{row}' for row in LISTED_ROWS for column in (*YOUR_COLUMNS, YOUR_STATE_COLUMN)}
    funds |= {f'{column}{row}' for row in OWN_ROWS for column in OWN_ENTRY_COLUMNS}
    return {ASSET_SHEET: frozenset(assets), FUND_SHEET: frozenset(funds)}


def context_cells() -> tuple[tuple[str, str], ...]:
    """The entry cells both engines read, in order. The names of mixes and own funds change no result."""
    names = {*((ASSET_SHEET, cell) for cell in MIX_NAME_CELLS), *((FUND_SHEET, f'B{row}') for row in OWN_ROWS)}
    cells = [(ASSET_SHEET, f'A{row}') for row in PLAN_ROWS]
    cells += [(ASSET_SHEET, f'{column}{row + offset}') for row in MIX_ROWS for offset in range(PLAN_FUNDS)
              for column in ACCOUNT_COLUMNS]
    cells += [(FUND_SHEET, f'{column}{row}') for row in LISTED_ROWS for column in (*YOUR_COLUMNS, YOUR_STATE_COLUMN)]
    cells += [(FUND_SHEET, f'{column}{row}') for row in OWN_ROWS for column in OWN_ENTRY_COLUMNS if column != 'B']
    if set(cells) != {(sheet, cell) for sheet, held in entry_cells().items() for cell in held} - names:
        raise ValueError('The context must hold every fund and mix entry an engine reads.')
    return tuple(cells)
