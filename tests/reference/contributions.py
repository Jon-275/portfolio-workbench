"""Yearly limits on 401(k) saving, employer money and HSA saving. Standard library only.

f is the price index of the year over that of 2027. Every function but `limits` and
`owner_split` takes one owner and one year. The two-people cases call them once a person.
"""
from __future__ import annotations

from collections.abc import Sequence
from fractions import Fraction
from typing import NamedTuple

from law import Law

ONE, ZERO = Fraction(1), Fraction(0)


class Limits(NamedTuple):
    """The indexed limits of one year."""
    deferral: Fraction
    catch_up: Fraction
    catch_up_60_63: Fraction
    additions: Fraction
    roth_wage_threshold: Fraction
    hsa_self_only: Fraction
    hsa_family: Fraction


# The fixture that holds the rounding step of each limit, in the order of Limits.
STEPS = tuple(f'contrib.steps.{part}' for part in ('deferral', 'catch_up', 'catch_up', 'additions', 'roth_wage_threshold', 'hsa', 'hsa'))


def limits(law: Law, f: Fraction = ONE, previous: Limits | None = None, table: int = 2027) -> Limits:
    """Return the limits of a year: base + step x floor(base x (f - 1) / step), never below the base or the previous year.

    The HSA law rounds to the nearest 50. The plan rounds down there too, a planning choice.
    """
    def one(name: str, step_id: str, before: Fraction | None) -> Fraction:
        """Index one limit."""
        base, step = Fraction(law.value(f'contrib.{table}.{name}')), Fraction(law.value(step_id))
        return max(before or base, base + step * ((base * f - base) // step))
    earlier: Sequence[Fraction | None] = previous or (None,) * len(Limits._fields)
    return Limits(*(one(name, step, before) for name, step, before in zip(Limits._fields, STEPS, earlier, strict=True)))


def owner_split(total: Fraction, primary_share: Fraction, two_earners: bool) -> tuple[Fraction, Fraction]:
    """Split wages, a saving request or a match between primary and spouse. One earner, or a survivor, has it all."""
    primary = total * primary_share if two_earners else total
    return primary, total - primary


def catch_up(law: Law, year: Limits, age: int, prior_wages: Fraction) -> Fraction:
    """Return the catch-up an owner may add, by the age reached in the year.

    It is 0 when last year's wages from this employer were strictly above the year's threshold:
    those catch-ups must be Roth, and the plan saves pre-tax only.
    """
    first, larger, after = law.values('contrib.catch_up_ages')
    if age < first or prior_wages > year.roth_wage_threshold:
        return ZERO
    return year.catch_up_60_63 if larger <= age < after else year.catch_up


def deferral(law: Law, year: Limits, age: int, wages: Fraction, request: Fraction, prior_wages: Fraction) -> tuple[Fraction, Fraction]:
    """Return (saved, excess). The excess stays in pay and is taxed. Wages below the request are not an excess."""
    saved = max(ZERO, min(wages, request, year.deferral + catch_up(law, year, age, prior_wages)))
    return saved, min(max(ZERO, wages), request) - saved


def first_year_prior_wages(entered: Fraction | None, salary: Fraction, share: Fraction) -> tuple[Fraction, bool]:
    """Return last year's wages for the first plan year, and whether they are an estimate.

    A blank uses the owner's share of this year's salary. An entered 0 is a real 0. In later
    years pass the plan's own wages of the year before, split as in that year.
    """
    return (salary * share, True) if entered is None else (entered, False)


def match(year: Limits, wages: Fraction, saved: Fraction, requested: Fraction) -> tuple[Fraction, Fraction]:
    """Return (employer money made, not made). Catch-up saving takes no room. Money not made is never pay."""
    room = max(ZERO, min(year.additions, wages) - min(saved, year.deferral))
    made = min(requested, room)
    return made, requested - made


def hsa(law: Law, year: Limits, *, request: Fraction, pay_left: Fraction, owner_age: int | None, family: bool | None, joint: bool,
        medicare_age: int | None = None, working: bool = True, inherited: bool = False) -> tuple[Fraction, Fraction]:
    """Return (HSA saving, excess over the limit) for a year.

    pay_left is wages less 401(k) saving. family None is a blank entry: family coverage for a joint
    return, self-only otherwise. owner_age None means that the owner has died. medicare_age None is
    65, the simple-healthcare age. Saving is 0 for the whole year in which that age is reached.
    """
    until = law.value('hsa.medicare_premium_age') if medicare_age is None else medicare_age
    asked = min(max(ZERO, pay_left), request)
    if not working or inherited or owner_age is None or owner_age >= until:
        return ZERO, asked
    limit = year.hsa_family if (joint if family is None else family) else year.hsa_self_only
    limit += Fraction(law.value('hsa.catch_up')) if owner_age >= law.value('hsa.catch_up_age') else 0
    made = min(asked, limit)
    return made, asked - made


def missouri_wages(wages: Fraction, saved: Fraction, own_hsa: Fraction) -> Fraction:
    """Return one spouse's Missouri wage income: own wages less own 401(k) saving and own HSA saving."""
    return wages - saved - own_hsa
