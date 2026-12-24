"""Compare the Tax_Tables source blocks of task cp4-l2b with the law fixtures, block by block.

Two people read each figure at its source: the author of the blocks and the author of
tests/reference/law.json. A block is a grid of cells as the sheet shows it. A list of figures must
stand together in a row or a column, in order; a single figure must stand somewhere in the grid. Any
other number must be a label of that block (a year, an age), so a figure nobody read is found too.
A single figure in the wrong cell of the right block is not found here.
"""
from __future__ import annotations

from collections import Counter
from collections.abc import Sequence
from fractions import Fraction
from typing import Any, NamedTuple

Grid = Sequence[Sequence[object]]
YEARS = ('2026', '2027')
CONTRIBUTIONS = ('deferral', 'catch_up', 'catch_up_60_63', 'additions', 'roth_wage_threshold', 'hsa_self_only', 'hsa_family')


class Block(NamedTuple):
    """What a block must hold: figures that stand together, single figures, and the labels it may also hold."""
    lists: tuple[tuple[Fraction, ...], ...]
    singles: tuple[Fraction, ...]
    labels: frozenset[Fraction]


def expected(law: Any, factor: Any) -> dict[str, Block]:
    """Return the blocks of the L05 plan as amended, from the fixtures; factor gives a claim factor (law, birth year, age)."""
    def one(*names: str) -> tuple[Fraction, ...]:
        """Return single fixtures."""
        return tuple(Fraction(law.value(name)) for name in names)

    def many(name: str) -> tuple[Fraction, ...]:
        """Return a list fixture."""
        return tuple(map(Fraction, law.values(name)))
    labels = frozenset(map(Fraction, (2026, 2027)))
    surcharge = tuple(many(f'medicare.surcharge.{year}.{part}') for year in YEARS for part in ('floors.single', 'floors.mfj', 'part_b', 'part_d'))
    limits = tuple(name for year in YEARS for name in (*(f'contrib.{year}.{part}' for part in CONTRIBUTIONS), 'hsa.catch_up'))
    senior = [f'fed.senior_deduction.{part}' for part in ('amount', 'phaseout_rate', 'phaseout_start.single', 'phaseout_start.mfj')]
    cohorts = [f'rmd.start_age.born_{part}' for part in ('to_1950', '1951_to_1958', '1959', 'from_1960')]
    return {
        # One step of 500 serves the deferral and both catch-ups.
        'contribution_limits': Block((), one(*limits, *(f'contrib.steps.{part}' for part in ('deferral', 'additions', 'roth_wage_threshold', 'hsa'))), labels),
        'medicare_surcharge': Block((*surcharge, many('medicare.surcharge.statutory_floors')), one('medicare.surcharge.floor_rounding'), labels),
        'social_security_claim_factors': Block((tuple(3600 * factor(law, 1960, age) for age in range(62, 71)), many('ss.full_retirement_months')), (),
                                               frozenset(map(Fraction, (*range(62, 71), *range(1957, 1961), 3600)))),
        'earnings_test_exempt': Block((), many('ss.earnings_test.monthly_exempt'), labels),
        'senior_deduction': Block((), (*one(*senior), *many('fed.senior_deduction.years')), labels),
        # 0 and 1: the status of the 1959 cohort, Law or Provisional.
        'rmd_start_age': Block((), one(*cohorts), frozenset(map(Fraction, (0, 1, 1950, 1951, 1958, 1959, 1960)))),
        'uniform_lifetime': Block((), many('rmd.uniform_lifetime.divisors.age72_to_80')[:1], frozenset({Fraction(72)})),
    }


def differences(name: str, block: Block, grid: Grid) -> list[str]:
    """List every way a grid differs from what its block must hold."""
    rows = [[None if cell is None or isinstance(cell, (str, bool)) else Fraction(str(cell)) for cell in row] for row in grid]
    width = max(map(len, rows), default=0)
    lines = [*rows, *([row[column] if column < len(row) else None for row in rows] for column in range(width))]
    found = [f'{name}: {" ".join(str(float(value)) for value in run)} do not stand together' for run in block.lists
             if not any(tuple(line[start:start + len(run)]) == run for line in lines for start in range(len(line)))]
    held = Counter(cell for row in rows for cell in row if cell is not None)
    due = Counter(value for run in (*block.lists, block.singles) for value in run)
    found += [f'{name}: {float(value):g} stands {held[value]} times, not {count}' for value, count in due.items() if held[value] < count]
    found += [f'{name}: {float(value):g} is not a fixture' for value, count in held.items() if count > due[value] and value not in block.labels]
    return found
