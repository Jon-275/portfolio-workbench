"""Three rules of v1.7.0 put back into a model: its Medicare surcharge, its split of a couple's benefits and its federal deduction.

Tasks cp5-h5a and cp5-h5b replaced the rule. v1.7.0 took the floors and amounts of 2026 and indexed them from 2026, with a tier 4
amount 0.10 a month too high. With costs by person it rounded a floor to the nearest thousand once and kept no minimum.
With yearly budgets it indexed the income down instead, and an income at a floor was in the higher tier. There it also tested the income against the
floors of the year's own filing status, not that of the return, and took an income of 0 in the first two years. A plan says
that income of 0 itself (``saved_ledger.confirmed_zero``).

v1.7.0 also gave each spouse of a Missouri couple half of the taxable Social Security, whoever received it (task cp5-h1-5).

Its federal return had no deduction for people aged 65 or over beyond the standard one (task cp5-m1).

``put_back`` gives each year of a model the table of that rule, the equal halves and no such deduction, so a figure recorded from v1.7.0 can still be compared
with the engine. Everything else in the model stays this release's. Nothing under ``tools/`` imports this module.
"""

from __future__ import annotations

from bisect import bisect_right
from collections.abc import Iterator, Mapping
from contextlib import contextmanager
from copy import copy
from dataclasses import replace
from math import floor
from typing import Any, TypeVar
from unittest import mock

from risk_engine import market
from risk_engine.annual import AnnualModel
from risk_engine.facts import SurchargeTable
from risk_engine.tax import NO_SENIOR_DEDUCTION

Model = TypeVar('Model', bound=AnnualModel)
# The primary's part of a couple's taxable benefits in v1.7.0.
HALF_EACH = 0.5

# The yearly tier 4 amount of 2026, by its cell: as this release corrected it, and as v1.7.0 had it.
TIER_4, CORRECTED, OLDER = 'E93', 6355.2, 6356.4
# The table of 2026 as this release last held it, by row of Tax_Tables: the joint floor, and the monthly amounts of Part B and Part D.
# No rule of the release read it, so its cells were cleared, and a plan read from the release no longer brings it.
ROWS, SINGLE_ROWS = range(89, 95), range(182, 188)
TABLE = dict(zip(ROWS, ((0, 0, 0), (218000, 81.2, 14.5), (274000, 202.9, 37.5), (342000, 324.6, 60.4), (410000, 446.3, 83.3),
                        (750000, 487, 91)), strict=True))
SINGLE = dict(zip(SINGLE_ROWS, (0, 109000, 137000, 171000, 205000, 500000), strict=True))
RELEASED: dict[str, float] = {**{f'{column}{row}': value for row, held in TABLE.items() for column, value in zip('BCD', held, strict=True)},
                              **{f'B{row}': value for row, value in SINGLE.items()}}


class BudgetTable(SurchargeTable):
    """The table of a year with yearly budgets: its floors are those of 2026, and the income is indexed down to them."""

    index: float

    def tier(self, income: float, single: bool) -> int:
        """Return the number of floors at or below the income in prices of 2026."""
        return bisect_right(self.single if single else self.joint, income / self.index)


def yearly_amounts(tax: Mapping[str, Any]) -> tuple[float, ...]:
    """Return the yearly amounts of v1.7.0. A tax table with the corrected tier 4 amount gets the older one back.

    A workbook of v1.7.0 saved each yearly sum. A plan with entered cells alone has the monthly amounts, or none of the table.
    """
    held = with_older_table(tax)
    found = {f'E{row}': held[f'E{row}'] if f'E{row}' in held else (held[f'C{row}'] + held[f'D{row}']) * 12 for row in ROWS}
    if abs(found[TIER_4] - CORRECTED) < 0.005:
        found[TIER_4] = OLDER
    return tuple(found.values())


def with_older_table(tax: Mapping[str, Any]) -> Mapping[str, Any]:
    """Return a tax table with the older surcharge table: its own, or ``RELEASED`` when it holds no cell of one."""
    rows = {*ROWS, *SINGLE_ROWS}
    return tax if any(int(cell[1:]) in rows for cell in tax) else {**tax, **RELEASED}


def _threshold(value: float, factor: float) -> int:
    """Index a floor and round it to the nearest thousand, as v1.7.0 did."""
    return floor(value * factor / 1000 + 0.5) * 1000


def table(tax: Mapping[str, Any], year: int, index: float, rate: float, detailed: bool) -> SurchargeTable:
    """Return the surcharge table v1.7.0 used in a year, from the cells of its 2026 table."""
    tax = with_older_table(tax)
    single, joint = (tuple(tax[f'B{row}'] for row in rows[1:]) for rows in (SINGLE_ROWS, ROWS))
    amounts = tuple(value * index for value in yearly_amounts(tax))
    if not detailed:
        found = BudgetTable(single, joint, amounts)
        found.index = index
        return found
    top_index = 1 if year <= 2027 else max(1, index / (1 + rate))
    lower, top = tuple(_threshold(value, index) for value in single[:-1]), _threshold(single[-1], top_index)
    return SurchargeTable((*lower, top), (*(value * 2 for value in lower), top * 1.5), amounts)


def put_back(model: AnnualModel) -> None:
    """Give every year of a model the surcharge table, the equal split of benefits and the federal deduction of v1.7.0.

    With yearly budgets the floors are those of the year's own filing status.
    """
    model.periods = tuple(
        replace(period, surcharge=table(model.scenario.tax, period.sheet.year, period.tax_index, period.dating_rate,
                                        model.detailed_health),
                irmaa_single=period.irmaa_single if model.detailed_health else period.filing_status == 'Single',
                primary_benefit_share=HALF_EACH, year_tax=replace(period.year_tax, senior=NO_SENIOR_DEDUCTION))
        for period in model.periods)


def older(model: Model) -> Model:
    """Return a copy of a model with the rule of v1.7.0. The market keeps priced models for reuse, so those stay as they are."""
    found = copy(model)
    put_back(found)
    return found


@contextmanager
def undone() -> Iterator[None]:
    """Run the engine with the rule of v1.7.0 in every model it sets up, for the length of the block."""
    set_up = AnnualModel._set_up

    def older_set_up(model: AnnualModel, *arguments: Any) -> None:
        """Set a model up as the engine does, then give it the older tables."""
        set_up(model, *arguments)
        put_back(model)

    market._last_priced.clear()
    try:
        with mock.patch.object(AnnualModel, '_set_up', older_set_up):
            yield
    finally:
        market._last_priced.clear()
