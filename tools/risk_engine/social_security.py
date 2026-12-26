"""Social Security for one person and one year: claim factors, the gross benefit, the earnings test and a couple's split.

Pure functions. The facts of a year take the gross benefit of each person and of a survivor from here, with the claim factor
of an amount at full retirement age, the exempt amounts and what is withheld. The annual model takes the primary's part of
what a couple receives, for Missouri.
``EngineSocialSecurity.bas`` has the same functions with the same order of arithmetic.

Every law figure is an argument. The caller takes it from the source blocks of ``Tax_Tables``. The table of full
retirement ages is keyed by birth year, its last row for that year and later. The table of claim factors is keyed by
claim age, and its figures are factors times 3,600 for the last full retirement age of the first table. A figure or
an entry outside its domain raises ``ValueError``: the caller refuses such an entry by name before it comes here.
An age is the age reached in the year, and a benefit is paid from the whole claim year.
"""
from __future__ import annotations

from collections.abc import Mapping
from math import floor

# The claim factors of Tax_Tables are printed times this number, so that each is whole. The rates a month are 5/9 of 1% for the
# first 36 months before full retirement age, 5/12 of 1% beyond (20 CFR 404.410) and 2/3 of 1% after it (20 CFR 404.313):
# 20, 15 and 24 parts of 3,600.
FACTOR_SCALE = 3600


def full_retirement_months(birth_year: int, months: Mapping[int, float]) -> float:
    """Return the full retirement age in months. Later births than the table's last year have that year's age."""
    if birth_year < min(months):
        raise ValueError(f'The table of full retirement ages starts with births in {min(months)}, not {birth_year}.')
    return months[min(birth_year, max(months))]


def claim_numerator(claim_age: int, own_months: float, table_months: float, numerators: Mapping[int, float]) -> float:
    """Return the claim factor times 3,600 for a person whose full retirement age is ``own_months``.

    A person who reaches full retirement age some months before the table's does is that much later on it, so the figure lies
    that many months on from the claim age: along the year that follows it, and along the last year for the last age.
    """
    if claim_age not in numerators or not 0 <= table_months - own_months <= 12:
        raise ValueError(f'No claim factor for age {claim_age} and a full retirement age of {own_months} months.')
    start = claim_age if claim_age < max(numerators) else claim_age - 1
    step = (numerators[start + 1] - numerators[start]) / 12
    return numerators[claim_age] + (table_months - own_months) * step


def claim_amount(amount: float, basis: int, numerator: float) -> float:
    """Return the yearly benefit at the claim age, in opening-year dollars.

    Basis 1: the amount was quoted at the claim age. Basis 2: at full retirement age, so the claim factor applies.
    An amount above zero needs one of the two. A blank basis is 0.
    """
    if amount == 0 or basis == 1:
        return amount
    if basis != 2:
        raise ValueError(f'A benefit needs a basis of 1 or 2, not {basis}.')
    return amount * (numerator / FACTOR_SCALE)


def gross(amount: float, basis: int, numerator: float, index: float) -> float:
    """Return a year's benefit before the earnings test: the amount at the claim age times this person's own index."""
    return claim_amount(amount, basis, numerator) * index


def survivor_gross(share: float, primary: float, spouse: float, index: float) -> float:
    """Return the survivor's benefit: the share of both claim amounts together, times the survivor's index."""
    return share * (primary + spouse) * index


def monthly_exempt(base: float, index: float, base_index: float, step: float, previous: float) -> float:
    """Return a monthly exempt amount: indexed, rounded to the nearest step with a tie up, and never below last year's."""
    return max(previous, step * floor(base * index / base_index / step + 0.5))


def tested(gross: float, wages: float, age: int, claim_age: int, retirement_age: int) -> bool:
    """Return whether the earnings test applies this year. In the year of full retirement age it then needs a birth month."""
    return gross > 0 and wages > 0 and claim_age <= age <= retirement_age and claim_age < retirement_age


def withheld(gross: float, wages: float, age: int, claim_age: int, retirement_age: int, birth_month: int,
             exempt_before: float, exempt_during: float, dollars_before: float, dollars_during: float) -> float:
    """Return the benefit withheld for one person's own wages, with yearly exempt amounts (twelve times the monthly ones).

    One dollar is withheld for each ``dollars_before`` above the exempt amount, in the years before the year of full retirement
    age. In that year only the months before the birth month count, for wages and benefit alike, and the rate is one for each
    ``dollars_during``. The excess is rounded down to a whole dollar, and never more than the benefit is withheld.
    """
    if not tested(gross, wages, age, claim_age, retirement_age):
        return 0.0
    if age < retirement_age:
        return min(gross, _excess(wages, exempt_before, dollars_before))
    if not 1 <= birth_month <= 12:
        raise ValueError(f'The earnings test needs a birth month from 1 to 12, not {birth_month}.')
    months = birth_month - 1
    return min(gross * months / 12, _excess(wages * months / 12, exempt_during, dollars_during))


def received(gross: float, taken: float) -> float:
    """Return the benefit paid: the gross benefit less what is withheld."""
    return gross - taken


def primary_share(primary: float, spouse: float) -> float:
    """Return the primary's part, from 0 to 1, of the benefits a couple receives. The spouse has the rest.

    Missouri splits a couple's taxable benefits by it. A person who receives all has exactly 1, and nothing received is 0.
    """
    total = primary + spouse
    return primary / total if total else 0.0


def _excess(wages: float, exempt: float, dollars: float) -> float:
    """Return the excess earnings: the wages above the exempt amount over the rate, rounded down to a whole dollar."""
    return float(floor(max(0.0, wages - exempt) / dollars))
