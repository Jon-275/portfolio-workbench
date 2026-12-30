"""Compare the Tax_Tables source blocks of task cp4-l2b with the law fixtures, cell by cell.

Two people read each figure at its source: the author of the blocks and the author of
tests/reference/law.json. LAYOUT is the one place that says what a block looks like: its id, the
column heads, the label of each row and the order of its figures. The author of the blocks follows
it. A figure in the wrong row or column is found, and so is a number that nobody read.
"""
from __future__ import annotations

from collections.abc import Sequence
from decimal import Decimal
from fractions import Fraction
from typing import Any, NamedTuple

Grid = Sequence[Sequence[object]]
Row = tuple[Fraction | None, ...]


class Layout(NamedTuple):
    """One block: the heads of the columns from B on, and the figures of each row from column B on.

    The label of a row stands in column A, spelled as here. A figure is the id of a fixture in
    law.json, with [n] for the nth of a list. 'claim factor 62' is the factor on a claim at 62 times
    3,600, for a birth from 1960. 'provisional <id>' is 1 while that fixture is provisional, or 0.
    A number stands for itself, and None is an empty cell.
    """
    heads: tuple[str, ...]
    rows: dict[str, tuple[str | int | None, ...]]


YEARS = ('2026', '2027')

# Each block has one heading row with these heads in column B on. Text in any other cell (a title, a source, a
# status) is free, so write a date or a tax year there as text: a number outside these rows is reported.
LAYOUT: dict[str, Layout] = {
    'contribution_limits': Layout(YEARS, {
        'Deferral limit': ('contrib.2026.deferral', 'contrib.2027.deferral'),
        'Catch-up limit': ('contrib.2026.catch_up', 'contrib.2027.catch_up'),
        'Catch-up limit, ages 60 to 63': ('contrib.2026.catch_up_60_63', 'contrib.2027.catch_up_60_63'),
        'Total additions limit': ('contrib.2026.additions', 'contrib.2027.additions'),
        'Roth catch-up wage threshold': ('contrib.2026.roth_wage_threshold', 'contrib.2027.roth_wage_threshold'),
        'HSA limit, self-only': ('contrib.2026.hsa_self_only', 'contrib.2027.hsa_self_only'),
        'HSA limit, family': ('contrib.2026.hsa_family', 'contrib.2027.hsa_family'),
        'HSA catch-up': ('hsa.catch_up', 'hsa.catch_up'),
        # One figure each, in column B. One step of 500 serves the deferral and both catch-ups.
        'Step: deferral and both catch-ups': ('contrib.steps.deferral',),
        'Step: total additions': ('contrib.steps.additions',),
        'Step: Roth catch-up wage threshold': ('contrib.steps.roth_wage_threshold',),
        'Step: HSA limits': ('contrib.steps.hsa',),
    }),
    'medicare_surcharge': Layout(YEARS, {
        # 'Single floor 1' to 'Single floor 5', then the same for the other three.
        **{f'{label} {place}': (f'medicare.surcharge.2026.{part}[{place}]', f'medicare.surcharge.2027.{part}[{place}]')
           for label, part in (('Single floor', 'floors.single'), ('Joint floor', 'floors.mfj'),
                               ('Part B add-on, tier', 'part_b'), ('Part D add-on, tier', 'part_d'))
           for place in range(1, 6)},
        # One figure each, in column B.
        **{f'Statutory minimum of Single floor {place}': (f'medicare.surcharge.statutory_floors[{place}]',) for place in range(1, 5)},
        'Floor rounding': ('medicare.surcharge.floor_rounding',),
    }),
    'social_security_claim_factors': Layout(('Value',), {
        **{f'Claim at {age}, factor x 3,600': (f'claim factor {age}',) for age in range(62, 71)},
        'Full retirement age in months, born 1957': ('ss.full_retirement_months[1]',),
        'Full retirement age in months, born 1958': ('ss.full_retirement_months[2]',),
        'Full retirement age in months, born 1959': ('ss.full_retirement_months[3]',),
        'Full retirement age in months, born 1960 or later': ('ss.full_retirement_months[4]',),
    }),
    'earnings_test_exempt': Layout(('2027',), {
        'Monthly exempt amount, years before full retirement age': ('ss.earnings_test.monthly_exempt[1]',),
        'Monthly exempt amount, year of full retirement age': ('ss.earnings_test.monthly_exempt[2]',),
    }),
    'senior_deduction': Layout(('Value',), {
        'Amount per person': ('fed.senior_deduction.amount',),
        'Phase-out rate': ('fed.senior_deduction.phaseout_rate',),
        'Phase-out start, Single': ('fed.senior_deduction.phaseout_start.single',),
        'Phase-out start, Joint': ('fed.senior_deduction.phaseout_start.mfj',),
        'First tax year': ('fed.senior_deduction.years[1]',),
        'Last tax year': ('fed.senior_deduction.years[2]',),
    }),
    'rmd_start_age': Layout(('First birth year', 'Last birth year', 'Start age'), {
        'Born 1950 or earlier': (None, 1950, 'rmd.start_age.born_to_1950'),
        'Born 1951 to 1958': (1951, 1958, 'rmd.start_age.born_1951_to_1958'),
        'Born 1959': (1959, 1959, 'rmd.start_age.born_1959'),
        'Born 1960 or later': (1960, None, 'rmd.start_age.born_from_1960'),
        # In column B.
        'Status of born 1959: 0 Law, 1 Provisional': ('provisional rmd.start_age.born_1959',),
    }),
    'uniform_lifetime': Layout(('Divisor',), {'Age 72': ('rmd.uniform_lifetime.divisors.age72_to_80[1]',)}),
}


def expected(law: Any, factor: Any) -> dict[str, dict[str, Row]]:
    """Return the figures of LAYOUT from the fixtures, by block and row label; factor gives a claim factor (law, birth year, age)."""
    def figure(name: str | int | None) -> Fraction | None:
        """Return one figure."""
        if name is None or isinstance(name, int):
            return None if name is None else Fraction(name)
        if name.startswith('claim factor '):
            return Fraction(3600 * factor(law, 1960, int(name.split()[-1])))
        if name.startswith('provisional '):
            return Fraction(law.fixtures[name.split()[-1]].status == 'provisional')
        fixture, _, place = name.rstrip(']').partition('[')
        return Fraction(law.values(fixture)[int(place) - 1] if place else law.value(fixture))
    return {name: {label: tuple(map(figure, row)) for label, row in block.rows.items()} for name, block in LAYOUT.items()}


def number(cell: object) -> Fraction | None:
    """Return the number a cell holds, as it is written in decimals, or None for text, a date or an empty cell."""
    held = isinstance(cell, (int, float, Decimal, Fraction)) and not isinstance(cell, bool)
    return Fraction(str(cell)) if held else None


def differences(name: str, rows: dict[str, Row], grid: Grid) -> list[str]:
    """List every way a grid differs from what its block must hold."""
    heads = LAYOUT[name].heads
    found: list[str] = []
    seen: list[str] = []
    headed = False
    for line in grid:
        label, cells = (line[0], [number(cell) for cell in line[1:]]) if line else (None, [])
        if isinstance(label, str) and label in rows:
            seen.append(label)
            due = [*rows[label], *[None] * len(cells)][:max(len(cells), len(rows[label]))]
            held = [*cells, *[None] * len(due)][:len(due)]
            found += [f'{name}: {label}, column {"BCDEFGHIJKLMNOPQRSTUVWXYZ"[place]} holds {have}, not {want}'
                      for place, (have, want) in enumerate(zip(held, due, strict=True)) if have != want]
        elif [str(cell if number(cell) is None else number(cell)) for cell in line[1:len(heads) + 1]] == list(heads):
            headed = True
        else:
            found += [f'{name}: {value} stands in a row that LAYOUT does not name' for value in (number(label), *cells) if value is not None]
    found += [f'{name}: row {label!r} stands {seen.count(label)} times, not once' for label in rows if seen.count(label) != 1]
    return found if headed else [*found, f'{name}: no heading row {" | ".join(heads)}']
