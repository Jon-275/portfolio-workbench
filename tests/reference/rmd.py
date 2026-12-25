"""Required withdrawals from a traditional account, from the law fixtures. Standard library only.

An age is the age reached in the calendar year. Every function takes one person and one
year, so a test can price any year from that year's own opening balance. The joint-life
table, the delay of the first payment to 1 April and the still-working exception are not here.
"""
from __future__ import annotations

from fractions import Fraction
from typing import NamedTuple

from law import Law

LATEST_ENTERED_AGE = 120


class Start(NamedTuple):
    """The age required withdrawals start in the plan, the age the law gives, and how the two relate."""
    age: int
    law_age: int
    basis: str


def law_start_age(law: Law, birth_year: int) -> int:
    """Return the age the law gives for a birth year.

    Before 1 July 1949 the law says 70 1/2. Everyone born to 1950 is past either age in 2027, so 72 stands for both.
    """
    if birth_year <= 1950:
        cohort = 'born_to_1950'
    elif birth_year <= 1958:
        cohort = 'born_1951_to_1958'
    else:
        cohort = 'born_1959' if birth_year == 1959 else 'born_from_1960'
    return int(law.value(f'rmd.start_age.{cohort}'))


def start(law: Law, birth_year: int, entered: Fraction | float | None = None) -> Start:
    """Return the start age: the entered whole number from 72 to 120, or the law's age when the entry is blank.
    A float such as 75.0 is a whole number.

    The basis is Hypothetical when the entry differs from the law. Otherwise it is Provisional
    for a cohort whose fixture is provisional (1959), and Law for the rest.
    """
    law_age = law_start_age(law, birth_year)
    if entered is not None and (not law.value('rmd.start_age.born_to_1950') <= entered <= LATEST_ENTERED_AGE or entered != int(entered)):
        raise ValueError(f'a start age is a whole number from 72 to 120, got {entered}')
    age = law_age if entered is None else int(entered)
    unsettled = birth_year == 1959 and law.fixtures['rmd.start_age.born_1959'].status == 'provisional'
    return Start(age, law_age, 'Hypothetical' if age != law_age else 'Provisional' if unsettled else 'Law')


def divisor(law: Law, age: int) -> Fraction:
    """Return the Uniform Lifetime divisor for an age from 72; 120 and over share the last one."""
    table = (*law.values('rmd.uniform_lifetime.divisors.age72_to_80'), *law.values('rmd.uniform_lifetime.divisors.age81_to_120'))
    if age < 72:
        raise ValueError(f'the table has no divisor for age {age}')
    return Fraction(table[min(age, 120) - 72])


def required(law: Law, owner_age: int, start_age: int, opening_balance: Fraction) -> Fraction:
    """Return the required withdrawal of a year: the opening balance over the divisor, or 0 before the start age."""
    return opening_balance / divisor(law, owner_age) if owner_age >= start_age else Fraction(0)


def forced(opening_balance: Fraction, equal_payments: Fraction, required_withdrawal: Fraction) -> Fraction:
    """Return the least draw of a year: the larger of a series of equal payments and the required withdrawal, never their sum."""
    return min(opening_balance, max(equal_payments, required_withdrawal))


def draw(opening_balance: Fraction, forced_draw: Fraction, requested: Fraction) -> Fraction:
    """Return the traditional draw: the request, but at least the forced draw and at most the balance."""
    return min(opening_balance, max(forced_draw, requested))


def conversion_room(opening_balance: Fraction, chosen_draw: Fraction) -> Fraction:
    """Return the most that can be converted after the draw, which already holds the forced draw once."""
    return opening_balance - chosen_draw
