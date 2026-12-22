"""Price a fresh engine example for the release report or a state comparison.

The new package preserves the input package type. Its literal outcomes and
ranked histories are exact. The caller must refresh the report formula caches
before reading status or making any comparisons.
"""
from __future__ import annotations

from collections.abc import Callable
from contextlib import closing
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.utils.cell import range_boundaries
from openpyxl.utils.datetime import to_excel

import engine_context as state
import engine_view_layout as view
from risk_engine.facts import plan_facts
from risk_engine.market_batch import MarketTapeReceipt, RunSettings, _entered_number, build_captures
from risk_engine.market_layout import funding_paths as funding, trial
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.plan_inputs import PlanInputs, read_plan_inputs
from state_catalog import NATIVE_CONTEXT, NATIVE_SCHEMA
from xlsx_values import write_values


@dataclass(frozen=True)
class MarketReceipt:
    """The batch that was written, before report recalculation."""

    pairs: int
    seed: int
    outcomes: int
    context: str
    timestamp: float
    rank_ids: tuple[int, ...]
    negative_zeros: tuple[str, ...]


def _fresh_plan(book: Workbook) -> PlanInputs:
    """Read entered values and refuse even a partial batch masked by empty status caches."""
    plan = read_plan_inputs(book)
    if not 1 <= plan.risk.pairs <= trial.CAPACITY:
        raise ValueError('Enter between 1 and 1,000 paired paths.')
    areas = [(trial.SHEET, f'A{trial.FIRST}:{trial.SIGNATURE}{trial.LAST}'),
             (funding.DATA_SHEET, f'A{funding.FIRST_ROW}:{funding.SIGNATURE}{funding.LAST_ROW}'),
             ('Risk_Data', 'Z6:Z14'), (view.SHEET, view.GRID), (view.SHEET, view.CONTEXT)]
    for sheet, area in areas:
        left, top, right, bottom = range_boundaries(area)
        for row in book[sheet].iter_rows(min_row=top, max_row=bottom, min_col=left, max_col=right):
            for cell in row:
                if cell.value not in (None, ''):
                    raise ValueError(f'Clear stored market data at {sheet}!{cell.coordinate} before pricing.')
    return plan


def _named(book: Workbook, name: str) -> object:
    """Read the market controls through the same named cells as the engine."""
    if name not in book.defined_names:
        raise ValueError(f'Missing {name}.')
    (sheet, ref), = book.defined_names[name].destinations
    if ':' in ref:
        raise ValueError(f'Expected one cell for {name}.')
    return book[sheet][ref].value


def _live_market(book: Workbook, inputs: PlanInputs) -> str:
    """Require a current full base, no saved trial data and a calculated live key."""
    first, last = (_entered_number(inputs.values[row]) for row in (8, 53))
    base = book[state.STATE_SHEET]
    for key, expected in [('Engine_BaseStatus', 'current'), ('Engine_ReviewYear', None),
                          ('Engine_ReviewRule', None), ('Engine_YearCount', last - first + 1),
                          ('Engine_FirstAge', first), ('Engine_LastAge', last)]:
        if base[state.CELLS[key]].value != expected:
            raise ValueError(f'Recalculate the full base plan before pricing. Check {key}.')
    count = base[state.CELLS['Engine_ChunkCount']].value
    if type(count) not in (int, float) or not 1 <= count < state.column_index(
            state.SEGMENT_SOURCE_COLUMN) - 1 or int(count) != count:
        raise ValueError('Invalid base context width.')
    live, stored = base.iter_rows(min_row=state.LIVE_ROW, max_row=state.STORED_ROW,
                                  min_col=2, max_col=int(count) + 1, values_only=True)
    if live != stored or not all(isinstance(chunk, str) and chunk for chunk in live):
        raise ValueError('The stored base context differs from the current plan.')
    for address, expected in [('Z1', 'none'), ('Z2', NATIVE_SCHEMA), ('Z5', 'incomplete'), ('AB3', 0)]:
        if book['Risk_Data'][address].value != expected:
            raise ValueError(f'Unexpected fresh market state at Risk_Data!{address}.')
    if book[view.SHEET]['H3'].value != 'none' or _named(book, 'Engine_MarketReady') != 'OK':
        raise ValueError('A fresh path display and valid market assumptions are required.')
    context = _named(book, 'Engine_LiveMarketContext')
    if not isinstance(context, str) or not context.startswith(NATIVE_CONTEXT) or len(context) <= len(NATIVE_CONTEXT):
        raise ValueError('Missing calculated market context.')
    return context


def write_market(source: Path, destination: Path, *, timestamp: float | None = None,
                 tape: MarketTapeReceipt | None = None,
                 progress: Callable[[str], None] | None = None) -> MarketReceipt:
    """Price the entered settings once and write a new intermediate package without resaving it."""
    if destination.exists() or source.resolve() == destination.resolve():
        raise ValueError('Choose a new output path for the market reference.')
    with closing(load_workbook(source, read_only=True, keep_links=False)) as raw:
        plan = _fresh_plan(raw)
        if timestamp is None:
            timestamp = to_excel(datetime.now(), raw.epoch)
    if type(timestamp) not in (int, float) or not 1 <= timestamp < 2958466:
        raise ValueError('Use a positive Excel date for the refresh timestamp.')
    with closing(load_workbook(source, read_only=True, data_only=True, keep_links=False)) as cached:
        context = _live_market(cached, plan)
    risk = plan.risk
    settings = RunSettings(risk.pairs, risk.seed, risk.volatility, risk.vary_inflation, risk.inflation_sd,
                           risk.persistence, risk.inflation_lower, risk.inflation_upper)
    calendar = NativeAnnualModel.from_facts(plan, plan_facts(plan))
    changes = build_captures(calendar, settings, int(_entered_number(plan.values[53])), context, timestamp,
                             progress=progress, tape=tape)
    paths = changes[funding.DATA_SHEET]
    ranks = []
    for row in range(funding.FIRST_ROW, funding.LAST_ROW + 1):
        code = paths[f'A{row}']
        if type(code) is not int or not 1 <= code <= settings.count:
            raise ValueError('Each ranked history must identify a fixed path in this batch.')
        ranks.append(code)
    # The selectors must retain the original fixed-path IDs even when balances round to a tie.
    changes['Risk_Data'].update({f'Z{row}': code for row, code in enumerate(ranks, 12)})
    numbers = write_values(source, destination, changes, shared_strings=(context,))
    return MarketReceipt(settings.count, settings.seed, 2 * settings.count + 33, context, timestamp,
                         tuple(ranks), tuple(numbers.negative_zeros))
