"""The Medicare income surcharge: floors, tiers, amounts and the return that is tested. Standard library only.

f is the price index of the year over that of 2027. Statuses are 'single' and 'mfj', and name
the return whose income is tested. Income is AGI plus tax-exempt interest. The forecast
indexes the 2027 floors, which are already rounded; the law indexes its base amounts and then
rounds, so a forecast floor may differ from the law's by one step of 1,000.
"""
from __future__ import annotations

from collections.abc import Mapping, Sequence
from fractions import Fraction
from math import floor

from law import Law

ONE = Fraction(1)


def floors(law: Law, status: str, f: Fraction = ONE, table: int = 2027) -> tuple[Fraction, ...]:
    """Return the five floors. At f = 1 they are the published ones of the table year.

    Floors 1 to 4 are the larger of value x f and the statutory floor, to the cent and then to the
    nearest 1,000. 42 U.S.C. 1395r(i)(5)(B) does not say which way a tie goes; it goes up here.
    Floor 5 never falls. A joint floor is a multiple of the rounded single floor: 2 for floors 1 to 4,
    1.5 for floor 5.
    """
    step = int(law.value('medicare.surcharge.floor_rounding'))
    published = [Fraction(value) for value in law.values(f'medicare.surcharge.{table}.floors.single')]
    least = [Fraction(value) for value in law.values('medicare.surcharge.statutory_floors')]
    raised = [max(value * f, minimum) for value, minimum in zip(published[:4], least, strict=True)] + [published[4] * max(ONE, f)]
    cents = [floor(value * 100 + Fraction(1, 2)) for value in raised]
    single = [Fraction((value + 50 * step) // (100 * step) * step) for value in cents]
    if status == 'single':
        return tuple(single)
    if status != 'mfj':
        raise ValueError(f"status must be 'single' or 'mfj', got {status!r}")
    lower, top = map(Fraction, law.values('medicare.surcharge.joint_multiples'))
    return (*(value * lower for value in single[:4]), single[4] * top)


def tier(limits: Sequence[Fraction], income: Fraction) -> int:
    """Return the tier from 0 to 5: income strictly above each of floors 1 to 4, and at or above floor 5."""
    return sum(income > limit for limit in limits[:4]) + (income >= limits[4])


def yearly_amounts(law: Law, f: Fraction = ONE, table: int = 2027) -> tuple[Fraction, ...]:
    """Return the yearly Part B plus Part D surcharge of one person in tiers 0 to 5, indexed and not rounded."""
    parts = zip(law.values(f'medicare.surcharge.{table}.part_b'), law.values(f'medicare.surcharge.{table}.part_d'), strict=True)
    return (Fraction(0), *(12 * (Fraction(b) + Fraction(d)) * f for b, d in parts))


def surcharge(law: Law, status: str, income: Fraction, covered: int, f: Fraction = ONE) -> Fraction:
    """Return the household surcharge of a year: the tier's yearly amount for each covered person."""
    return covered * yearly_amounts(law, f)[tier(floors(law, status, f), income)]


def covered(law: Law, ages: Sequence[int], retired: bool) -> int:
    """Return how many of the living people have Medicare in simple healthcare: 65 or over, in a retired year."""
    return sum(age >= law.value('hsa.medicare_premium_age') for age in ages) if retired else 0


def tested(law: Law, returns: Mapping[int, tuple[Fraction | None, str]], year: int) -> tuple[Fraction, str]:
    """Return the income and filing status tested in a premium year: the settled return two years before.

    Call it only when someone is covered in the premium year: with nobody covered the surcharge is 0 and
    no past income is needed. returns maps a tax year to its (income, status). An income of None is missing
    and refused. A real 0 is accepted.
    """
    back = year - int(law.value('medicare.surcharge.lookback_years'))
    income, status = returns.get(back, (None, ''))
    if income is None:
        raise ValueError(f'the income of {back} is missing')
    return income, status
