"""Compare the years of one market trial as two calculations priced them.

The workbook no longer prices a trial in formulas (cutover unit K9-4), so nothing here reads a
workbook: ``compare_years`` and ``walk_moves`` take the years already read.
"""
from collections.abc import Mapping,Sequence
from dataclasses import dataclass
from pathlib import Path
import sys
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'tools'))
from risk_engine.annual import compared_prefix


@dataclass(frozen=True)
class TrialYears:
    """What ``compare_years`` held and what it counted as known H2 differences."""

    prefix: int
    workbook_first: int | None
    engine_first: int | None
    compared: int
    largest: float
    later: int
    later_differing: int
    later_largest: float


def compare_years(saved: Sequence[Mapping[str, Mapping[str, float]]], engine: Sequence[Mapping[str, Mapping[str, float]]],
                  trial: int) -> TrialYears:
    """Hold each value to a cent before the first yielding sale, and count the later years (ruling 2026-12-16).

    ``saved`` and ``engine`` hold, per year, the audited sheets' values by column. The first
    brokerage sale with a yield is read from both sides by ``annual.compared_prefix``, as
    ``annual.reconcile`` does: the earlier is used when the two taxable withdrawals agree
    there, and any other disagreement is refused. A plan with no yielding sale is held in
    every year.
    """
    prefix, workbook_first, engine_first = compared_prefix([year['Projection'] for year in saved],
                                                           [year['Projection'] for year in engine])
    compared = later = later_differing = 0
    largest = later_largest = 0.0
    for position, (saved_year, engine_year) in enumerate(zip(saved, engine, strict=True)):
        for sheet, values in engine_year.items():
            for column, value in values.items():
                actual = saved_year[sheet][column]
                assert isinstance(actual, (int, float)), (trial, sheet, column, position, actual)
                difference = abs(actual - value)
                if position >= prefix:
                    later += 1
                    later_differing += difference > .01
                    later_largest = max(later_largest, difference)
                    continue
                assert difference <= .01, (trial, sheet, column, position, actual, value, difference)
                largest = max(largest, difference)
                compared += 1
    return TrialYears(prefix, workbook_first, engine_first, compared, largest, later, later_differing, later_largest)


def walk_moves(shown: Sequence[Mapping[str, Mapping[str, float]]], held: Sequence[Mapping[str, Mapping[str, float]]],
               ) -> tuple[int, int, int, float]:
    """Count what whole-dollar requests move: values of ``shown`` over a cent from ``held``, of how many, in how many years, and the largest.

    ``held`` is the engine under the sheet's own cent requests, which a formula workbook's sheet
    is held to; ``shown`` is the engine as it runs (lead ruling of 2026-12-17).
    """
    differing = values = years = 0
    largest = 0.0
    for shown_year, held_year in zip(shown, held, strict=True):
        moved = False
        for sheet, cells in shown_year.items():
            for column, value in cells.items():
                values += 1
                difference = abs(value - held_year[sheet][column])
                largest = max(largest, difference)
                if difference > .01:
                    differing += 1
                    moved = True
        years += moved
    return differing, values, years, largest if differing else 0.0
