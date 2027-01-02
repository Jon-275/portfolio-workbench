"""Turn the funds and mixes a person chose into the assets a plan is computed from.

``resolve`` takes the raw cells of ``Asset_Allocation`` and ``Fund_List`` and gives the plan's assets, or refuses with
one sentence for the person. ``EngineFunds.bas`` does the same from the same cells, in the same order and with the same
arithmetic, so both engines give the same figures and the same refusals. Neither reads a calculated figure.

A blank weight is 0%, and the account total proves it. No other missing figure is ever taken as zero.
"""

from __future__ import annotations

import math
from collections.abc import Sequence
from dataclasses import dataclass

from fund_layout import (
    ACCOUNTS, CAPPED_TYPES, LISTED, MIX_NAMES, MIX_ROWS, MOST_CLOSENESS, MY_MIXES, PLAN_ROW,
)

Cell = float | int | str | bool | None
Cells = tuple[tuple[Cell, ...], ...]

# The places of a row of Fund_List, from column A.
TICKER, TYPE, FIGURES, YOURS, EARLY_LOSS, MOVES_LIKE, CLOSENESS, STATE_EXEMPT, YOUR_STATE_EXEMPT = 0, 2, 3, 8, 12, 13, 14, 15, 16
# The figures from column D on, and their places under Your figure. The fund fee has none.
FIGURE_NAMES = ('return', 'fund fee', 'volatility', 'ordinary income yield', 'qualified dividend yield')
YOUR_PLACES = (0, None, 1, 2, 3)
EMPTY = 'Empty'
# The last digits of a sum are no reason to refuse a yield that equals the return.
INCOME_TOLERANCE = 1e-12


class FundError(ValueError):
    """The chosen funds or mixes cannot be used. The text is written for the person."""


@dataclass(frozen=True, slots=True)
class FundCells:
    """The raw cells both engines resolve. A blank is ``None``."""

    tickers: tuple[Cell, ...]
    mixes: tuple[Cells, Cells, Cells]
    starters: Cells
    funds: Cells
    correlation_heads: tuple[Cell, ...]
    correlation_labels: tuple[Cell, ...]
    correlations: Cells


@dataclass(frozen=True, slots=True)
class Assets:
    """The assets of a plan, one for each row up to the last fund in use."""

    names: tuple[str, ...]
    means: tuple[float, ...]
    volatilities: tuple[float, ...]
    ordinary: tuple[float, ...]
    qualified: tuple[float, ...]
    early_loss: tuple[bool, ...]
    state_exempt: tuple[bool, ...]
    correlation: tuple[tuple[float, ...], ...]
    working: tuple[tuple[float, ...], ...]
    retirement: tuple[tuple[float, ...], ...]


@dataclass(frozen=True, slots=True)
class _Fund:
    """One fund with the figures the plan uses, and the listed fund its correlations come from."""

    name: str
    mean: float
    volatility: float
    ordinary: float
    qualified: float
    early_loss: bool
    state_exempt: bool
    base: int
    closeness: float


def blank(value: Cell) -> bool:
    """Whether a cell holds nothing. A cell with an empty text counts as one."""
    return value is None or value == ''


def as_number(value: Cell) -> float | None:
    """The number a cell holds, or ``None``. A logical value is not a number."""
    return None if isinstance(value, (bool, str)) or value is None else float(value)


def percent_text(value: float) -> str:
    """A share as a percentage with up to six decimals and no trailing zeros, by whole-number steps both engines share."""
    if abs(value) >= 10_000:
        return 'over 1000000%'
    units = math.floor(abs(value) * 100 * 1_000_000 + 0.5)
    whole, part = divmod(units, 1_000_000)
    text = f'{whole}.{part:06d}'.rstrip('0').rstrip('.')
    return f'{"-" if value < 0 and units else ""}{text}%'


def net_return(entered: float, fee: float) -> float:
    """The return after the fund fee. With no fee it is the entered return, to the last digit."""
    return entered if fee == 0 else (1 + entered) * (1 - fee) - 1


def mix_number(value: Cell) -> int:
    """The number of a chosen mix, 1 to 8. The reader has turned a name of ``MIX_NAMES`` into its number."""
    number = as_number(value)
    if number is not None and number in range(1, len(MIX_NAMES) + 1):
        return int(number)
    raise FundError('Choose an investment mix from the list on Plan Inputs.')


def _article(word: str) -> str:
    """A figure's name with its article."""
    return f'{"an" if word[0] in "aeiou" else "a"} {word}'


def _figure(name: str, position: int, value: Cell) -> float:
    """One figure of a fund, or the sentence that says what is wrong with it."""
    word = FIGURE_NAMES[position]
    if blank(value):
        raise FundError(f'{name} needs {_article(word)}.')
    figure = as_number(value)
    if figure is None:
        raise FundError(f'{name} has {_article(word)} that is not a number.')
    if position == 0:
        if figure <= -1:
            raise FundError(f'{name} needs a return above -100%.')
    elif position == 1:
        if not 0 <= figure < 1:
            raise FundError(f'{name} needs a fund fee from 0% to less than 100%.')
    elif figure < 0:
        raise FundError(f'{name} needs {_article(word)} of 0% or more.')
    return figure


def _match(cells: FundCells, name: str) -> tuple[int, int, int]:
    """How often the listed funds and a person's own funds hold a ticker, and the place of the last one. Letters count exactly."""
    listed = own = 0
    place = -1
    for index, row in enumerate(cells.funds):
        if isinstance(row[TICKER], str) and row[TICKER] == name:
            place = index
            if index < LISTED:
                listed += 1
            else:
                own += 1
    return listed, own, place


def _fund(cells: FundCells, name: str) -> _Fund:
    """The figures of one fund the plan names."""
    listed, own, place = _match(cells, name)
    if listed + own == 0:
        raise FundError(f'{name} is not in Fund_List. Check its spelling and capital letters.')
    if listed and own:
        raise FundError(f'{name} is in the list. Use Your figure instead.')
    if own > 1:
        raise FundError(f'{name} is entered twice in Your own funds. Rename one.')
    if listed > 1:
        raise FundError(f'{name} is twice in the listed funds. Use an original copy of the workbook.')
    row = cells.funds[place]
    figures = []
    for position, yours in enumerate(YOUR_PLACES):
        value = row[FIGURES + position]
        if listed and yours is not None and not blank(row[YOURS + yours]):
            value = row[YOURS + yours]
        figures.append(_figure(name, position, value))
    entered, fee, volatility, ordinary, qualified = figures
    if row[EARLY_LOSS] not in ('Y', 'N'):
        raise FundError(f'{name} needs Y or N for early-loss tests.')
    base, closeness = place, 1.0
    if own:
        like = row[MOVES_LIKE]
        base = next((index for index in range(LISTED) if isinstance(like, str) and like and cells.funds[index][TICKER] == like), -1)
        if base < 0:
            raise FundError(f'{name} needs a listed fund that it moves most like.')
        entered_closeness = as_number(row[CLOSENESS])
        if entered_closeness is None or not 0 <= entered_closeness <= MOST_CLOSENESS:
            raise FundError(f'Enter how closely {name} follows {like}, from 0 to {MOST_CLOSENESS}.')
        closeness = entered_closeness
    answer = row[YOUR_STATE_EXEMPT] if listed and not blank(row[YOUR_STATE_EXEMPT]) else row[STATE_EXEMPT]
    if answer not in ('Y', 'N'):
        raise FundError(f'{name} needs Y or N for state tax.')
    if answer == 'Y' and qualified != 0:
        raise FundError(f'{name} is marked as Treasury interest, so its qualified dividend yield must be 0%.')
    mean = net_return(entered, fee)
    if row[TYPE] in CAPPED_TYPES and ordinary - mean > INCOME_TOLERANCE:
        raise FundError(f"{name}'s income yield is above its return. Lower the yield or raise the return.")
    return _Fund(name, mean, volatility, ordinary, qualified, row[EARLY_LOSS] == 'Y', answer == 'Y', base, closeness)


def _plan_funds(cells: FundCells) -> list[_Fund | None]:
    """The funds of the plan by row, up to the last row in use. A row with no fund is ``None``."""
    found: list[_Fund | None] = []
    for index, value in enumerate(cells.tickers):
        if blank(value):
            found.append(None)
            continue
        if not isinstance(value, str):
            raise FundError(f'Row {PLAN_ROW + index} needs a fund from the list.')
        if any(fund is not None and fund.name == value for fund in found):
            raise FundError(f'{value} is listed twice. Keep one.')
        found.append(_fund(cells, value))
    while found and found[-1] is None:
        found.pop()
    if not found:
        raise FundError('Choose at least one fund in Funds in this plan.')
    return found


def _my_mix(number: int, rows: Cells, funds: Sequence[_Fund | None]) -> tuple[tuple[float, ...], ...]:
    """The four accounts of a mix a person typed. Each must add to 100%."""
    accounts = []
    for account, label in enumerate(ACCOUNTS):
        weights = []
        for index, row in enumerate(rows):
            weight = 0.0 if blank(row[account]) else as_number(row[account])
            if weight is None:
                raise FundError(f'{MIX_NAMES[number - 1]} has a {label} share in row {MIX_ROWS[number - 1] + index} that is not a number.')
            if weight < 0:
                raise FundError(f'{MIX_NAMES[number - 1]} has a {label} share below 0% in row {MIX_ROWS[number - 1] + index}.')
            if weight > 0 and (index >= len(funds) or funds[index] is None):
                raise FundError(f'{MIX_NAMES[number - 1]} has {percent_text(weight)} in row {MIX_ROWS[number - 1] + index}, '
                                f'but row {PLAN_ROW + index} has no fund. Choose a fund or enter 0%.')
            weights.append(weight)
        # Shares too large to add give the same refusal as any other share above 1,000,000%.
        total = max(weights) if max(weights) >= 10000 else math.fsum(weights)
        if abs(total - 1) > 1e-9:
            raise FundError(f'{label} adds to {percent_text(total)} in {MIX_NAMES[number - 1]}. Make it 100%.')
        accounts.append(tuple(weights[:len(funds)]))
    return tuple(accounts)


def _starter_mix(number: int, starters: Cells, funds: Sequence[_Fund | None]) -> tuple[tuple[float, ...], ...]:
    """The four equal accounts of a starter mix. Each of its funds must be in the plan."""
    column = number - len(MY_MIXES)
    names = [fund.name if fund is not None else None for fund in funds]
    weights = [0.0] * len(funds)
    for row in starters:
        ticker, weight = row[0], as_number(row[column])
        if not isinstance(ticker, str) or weight is None:
            raise FundError(f'{MIX_NAMES[number - 1]} is damaged. Use an original copy of the workbook.')
        if weight == 0:
            continue
        if ticker not in names:
            raise FundError(f'Add {ticker} to Funds in this plan, or choose one of your mixes.')
        weights[names.index(ticker)] = weight
    if min(weights) < 0 or abs(math.fsum(weights) - 1) > 1e-9:
        raise FundError(f'{MIX_NAMES[number - 1]} is damaged. Use an original copy of the workbook.')
    return (tuple(weights),) * len(ACCOUNTS)


def _correlation(cells: FundCells, funds: Sequence[_Fund | None]) -> tuple[tuple[float, ...], ...]:
    """The correlations of the plan's funds. A row with no fund moves with nothing."""
    damaged = FundError('Check the correlations on Fund_List. Use an original copy of the workbook.')
    for fund in funds:
        if fund is None:
            continue
        ticker = cells.funds[fund.base][TICKER]
        if cells.correlation_labels[fund.base] != ticker or cells.correlation_heads[fund.base] != ticker:
            raise damaged
    table = []
    for i, first in enumerate(funds):
        line = []
        for j, second in enumerate(funds):
            if first is None or second is None:
                line.append(1.0 if i == j else 0.0)
                continue
            value = as_number(cells.correlations[first.base][second.base])
            if value is None or value != as_number(cells.correlations[second.base][first.base]) or abs(value) > 1:
                raise damaged
            if first.base == second.base and value != 1:
                raise damaged
            line.append(1.0 if i == j else value * (first.closeness * second.closeness))
        table.append(tuple(line))
    return tuple(table)


def resolve(cells: FundCells, working: Cell, retirement: Cell) -> Assets:
    """Give the plan's assets for the two chosen mixes, or refuse with the first problem in the order a person meets them."""
    numbers = [mix_number(value) for value in (working, retirement)]
    funds = _plan_funds(cells)
    mixes = [_my_mix(number, cells.mixes[number - 1], funds) if number <= len(MY_MIXES)
             else _starter_mix(number, cells.starters, funds) for number in numbers]
    correlation = _correlation(cells, funds)
    filler = _Fund(EMPTY, 0.0, 0.0, 0.0, 0.0, False, False, 0, 1.0)
    rows = [fund or filler for fund in funds]
    return Assets(tuple(row.name for row in rows), tuple(row.mean for row in rows), tuple(row.volatility for row in rows),
                  tuple(row.ordinary for row in rows), tuple(row.qualified for row in rows), tuple(row.early_loss for row in rows),
                  tuple(row.state_exempt for row in rows), correlation, mixes[0], mixes[1])
