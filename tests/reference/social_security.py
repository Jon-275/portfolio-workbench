"""Social Security: claim ages, claim factors, one stream a person, and the earnings test. Standard library only.

An age is the age reached in the year, and a benefit is paid from the whole claim year. The law
counts a person born on the first of a month as reaching an age the day before; that can shift a
month and is not modelled here. Withheld benefits are not credited back later.
"""
from __future__ import annotations

from collections.abc import Sequence
from fractions import Fraction

from law import Law

ZERO = Fraction(0)


def claim_age(law: Law, entered: Fraction | float) -> int:
    """Return a claim age, refusing anything but a whole number from 62 to 70. A float such as 67.0 is a whole number."""
    first, last = law.values('ss.claim_ages')
    if not first <= entered <= last or entered != int(entered):
        raise ValueError(f'a claim age is a whole number from {first} to {last}, got {entered}')
    return int(entered)


def full_retirement_months(law: Law, birth_year: int) -> int:
    """Return the full retirement age in months, for births from 1957."""
    if birth_year < 1957:
        raise ValueError(f'no factor is needed for a birth in {birth_year}: from 2027 that benefit is already in payment')
    return int(law.values('ss.full_retirement_months')[min(birth_year, 1960) - 1957])


def _percent(law: Law, name: str) -> Fraction:
    """Return a monthly rate stored as the numerator and denominator of a fraction of 1 percent."""
    top, bottom = map(Fraction, law.values(name))
    return top / bottom / 100


def factor(law: Law, birth_year: int, claimed: int) -> Fraction:
    """Return the claim factor on the amount at full retirement age: reduced for early months, raised for late ones."""
    late = 12 * claimed - full_retirement_months(law, birth_year)
    if late >= 0:
        return 1 + late * _percent(law, 'ss.delayed.rate')
    first = min(-late, int(law.value('ss.early.first_months')))
    return 1 - first * _percent(law, 'ss.early.first_rate') - (-late - first) * _percent(law, 'ss.early.further_rate')


def yearly_amount(law: Law, amount: Fraction, basis: int | None, birth_year: int, claimed: int, opening_age: int) -> Fraction:
    """Return the yearly benefit in opening-year dollars.

    Basis 1: quoted at the claim age, so no factor. Basis 2: quoted at full retirement age. A blank
    basis with an amount is refused, and so is basis 2 for a benefit in payment at the opening.
    """
    if amount == 0 or basis == 1:
        return amount
    if basis != 2 or opening_age >= claimed:
        raise ValueError('state the basis of the amount: 1, or 2 for a benefit that has not started')
    return amount * factor(law, birth_year, claimed)


def price_index(prices: Sequence[Fraction], claimed: int, opening_age: int, step: int) -> Fraction:
    """Return the benefit index in plan step `step` (opening year 0), or 0 before the claim year.

    It is the highest price index from the claim year on, so a benefit never falls.
    """
    first = max(0, claimed - opening_age)
    return max(prices[first:step + 1]) if step >= first else ZERO


def survivor_amount(share: Fraction, primary: Fraction, spouse: Fraction) -> Fraction:
    """Return the survivor's yearly amount before the primary's index: the share of both amounts together."""
    return share * (primary + spouse)


def exempt(law: Law, f: Fraction = Fraction(1), previous: tuple[Fraction, Fraction] | None = None) -> tuple[Fraction, Fraction]:
    """Return the yearly exempt amounts (years before the year of 67, the year of 67).

    The monthly amounts are indexed by f, the price index over that of 2027, rounded to the
    nearest 10, a tie up (42 U.S.C. 403(f)(8)(B)), and never fall below previous, the yearly amounts
    of the year before. The law uses the wage index, so this is a forecast.
    """
    step = Fraction(law.value('ss.earnings_test.exempt_rounding'))
    base = tuple(map(Fraction, law.values('ss.earnings_test.monthly_exempt')))
    before = previous or tuple(12 * value for value in base)
    lower, higher = (max(least, 12 * step * ((value * f / step + Fraction(1, 2)) // 1)) for value, least in zip(base, before, strict=True))
    return lower, higher


def withheld(law: Law, exempt_amounts: tuple[Fraction, Fraction], *, gross: Fraction, wages: Fraction, birth_year: int, age: int,
             claimed: int, birth_month: int | None) -> Fraction:
    """Return the benefit withheld in a year for one person's own wages.

    Wages are before 401(k) saving and direct HSA deposits; a payroll cafeteria-plan deposit is not wages.
    Nothing is withheld without a benefit or without wages, or on a claim at 67 or later, which has no
    month before full retirement age. Only past that, and only in the year of 67, is the birth month
    needed: it is 1 to 12, and a blank (None) is refused, never estimated.
    """
    if age < claimed or age > 67 or claimed >= 67 or gross == 0 or wages <= 0:
        return ZERO
    if birth_year < 1960:
        raise ValueError(f'born in {birth_year}: age {age} is before 2027')
    before, during = map(Fraction, law.values('ss.earnings_test.dollars_per_dollar'))
    if age < 67:
        return min(gross, Fraction(max(ZERO, wages - exempt_amounts[0]) / before // 1))
    if birth_month is None or not 1 <= birth_month <= 12:
        raise ValueError(f'enter the birth month, 1 to 12, got {birth_month}')
    months = birth_month - 1
    return min(gross * months / 12, Fraction(max(ZERO, wages * months / 12 - exempt_amounts[1]) / during // 1))


def split_taxable(taxable: Fraction, primary_received: Fraction, spouse_received: Fraction) -> tuple[Fraction, Fraction]:
    """Split a couple's taxable benefits by what each received; the spouse has the remainder."""
    received = primary_received + spouse_received
    primary = taxable * primary_received / received if received else ZERO
    return primary, taxable - primary if received else ZERO
