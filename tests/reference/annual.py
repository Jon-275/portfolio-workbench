"""Price a whole plan of the July 2026 audit year by year. Standard library only, exact fractions.

Every year opens with what the year before closed with, so an amount of year 60 rests on the entered values, the law
fixtures and the rules stated here, and on no figure of the engine. The rules are those of ``docs/model-methods.md``:

- A step ``k`` is the opening year plus ``k``. Entered amounts rise with prices, (1 + inflation) ** k, healthcare budgets with
  medical prices and pay with wage growth.
- Tax brackets, deductions and the wage limit of a later year are those of 2027 times the prices since 2027. The amounts for
  taxing benefits, for the surtaxes and for the senior deduction do not rise.
- A year draws the forced withdrawal, then the brokerage account, then traditional savings, then Roth savings. It takes the
  smallest legal total that pays the year (``legal_requests``).
- Cash pays taxes, then what is overdue, then the year's bills. What is not paid is carried without interest. Cash that is left
  goes to the Roth target of a working year, then to the brokerage account.

Not held, and refused by name rather than estimated: a capital loss, pay above the Social Security limit, a couple with pay or a
Roth target, a year in which the minimum tax could be due, a Roth target or income near the limits on Roth saving, and Oregon
tax for anyone but a couple of 65 or over without inflation. The rules ``Plan`` has no entry for are not here at all: conversions,
withdrawal order 2, equal payments, a first death, two earners, detailed premiums, Marketplace credits, tax-exempt interest, a
fixed mortgage, one-time expenses, a workplace Roth, loss carryforwards and the other states. The caller must check that a plan
has none of them. A claim age is priced as entered, also one the release refuses.
"""
from __future__ import annotations

import math
from collections.abc import Callable, Iterator, Mapping, Sequence
from dataclasses import dataclass
from fractions import Fraction
from itertools import accumulate, pairwise

import brokerage
import cash
import contributions
import hsa
import medicare
import rmd
import social_security as ss
from law import Law

F = Fraction
ZERO, ONE = F(0), F(1)
PAYS = F(-1, 10 ** 9)     # owner decision A8: a year pays with a cash margin of at least -1e-9
PLACES = 10 ** 30         # closing amounts are kept to 30 decimals, or their fractions would double each year
ACCESS_AGE = 60           # whole-year stand-in for age 59 1/2, for traditional and Roth savings
SURTAX_START = {'single': 200_000, 'mfj': 250_000}    # 26 U.S.C. 3101(b)(2) and 1411(b): fixed amounts, not indexed
WAGE_SURTAX, INVESTMENT_SURTAX = F('0.009'), F('0.038')
# 2026, IRS Rev. Proc. 2025-32: exemption, the income above which it falls by half of the rest, and
# the end of the 26% rate. Those of 2027 are higher, so these find every year in which the tax could be due.
MINIMUM_TAX = {'single': (90_100, 500_000, 244_500), 'mfj': (140_200, 1_000_000, 244_500)}
ROTH_LIMIT, ROTH_INCOME = 7_500, 153_000    # Single, 2026 (IRS Notice 2025-67): the limit, and the income at which it starts to fall
ACCOUNTS = ('brokerage', 'traditional', 'roth')


@dataclass(frozen=True)
class Plan:
    """The entered values of one plan. Rates and yields are pairs: working years, then retirement."""
    age: int
    retirement_age: int
    end_age: int
    returns: tuple[Fraction, Fraction]
    interest: tuple[Fraction, Fraction]
    dividends: tuple[Fraction, Fraction]
    inflation: Fraction
    medical_inflation: Fraction
    wage_growth: Fraction
    salary: Fraction
    working_spending: Fraction
    retired_spending: Fraction
    budgets: tuple[Fraction, Fraction]          # healthcare a year before 65 and from 65, for the household
    budget_shares: tuple[Fraction, Fraction]    # the part of each that an HSA may pay
    brokerage: Fraction
    basis: Fraction
    traditional: Fraction
    roth: Fraction
    roth_access: Fraction                       # Roth savings that may be drawn before 60
    hsa: Fraction
    deferral: Fraction
    match: Fraction
    hsa_saving: Fraction
    roth_saving: Fraction
    benefit: Fraction
    claim_age: int
    other_income: Fraction
    care: tuple[int, Fraction, int]             # long-term care: first age, yearly cost, years
    care_share: Fraction
    past_income: tuple[Fraction, Fraction]      # the returns of the year before the opening year and of the opening year
    start_age: int | None = None                # an entered start of required withdrawals; None takes the law's
    spouse_age: int | None = None               # a second person files jointly
    oregon: bool = False
    opening_year: int = 2026


@dataclass(frozen=True)
class Year:
    """One priced year. Draws are by account; balances are at the close, after returns."""
    year: int
    age: int
    prices: Fraction
    wages: Fraction
    deferral: Fraction
    hsa_saving: Fraction
    match: Fraction
    benefit: Fraction
    required: Fraction
    surcharge: Fraction
    qualified: Fraction         # the cost the HSA may pay
    hsa_paid: Fraction
    draws: Mapping[str, Fraction]
    interest: Fraction
    dividends: Fraction
    agi: Fraction
    tax: Fraction
    unpaid: Fraction            # at the close, with what earlier years left unpaid
    deposit: Fraction
    roth_saved: Fraction
    brokerage: Fraction
    basis: Fraction
    traditional: Fraction
    roth: Fraction
    hsa: Fraction

    @property
    def draw(self) -> Fraction:
        """The year's total draw from the three accounts."""
        return sum(self.draws.values(), ZERO)

    @property
    def real_savings(self) -> Fraction:
        """Savings at the close in opening-year prices, before anything unpaid."""
        return (self.brokerage + self.traditional + self.roth + self.hsa) / self.prices


@dataclass(frozen=True)
class Taxed:
    """What one draw is taxed at."""
    interest: Fraction
    dividends: Fraction
    agi: Fraction
    total: Fraction
    minimum: bool    # the minimum tax could be due, which ``total`` leaves out


def _kept(value: Fraction) -> Fraction:
    """Round a closing amount to 30 decimals."""
    return F(round(value * PLACES), PLACES)


def split(total: Fraction, forced: Fraction, room: Mapping[str, Fraction]) -> dict[str, Fraction]:
    """Split a total draw: the forced traditional draw, then what each account has left, in the order of ``ACCOUNTS``."""
    left, found = total - forced, {}
    for name in ACCOUNTS:
        found[name] = min(left, room[name])
        left -= found[name]
    if left:
        raise ValueError(f'a draw of {float(total)} is more than the accounts allow')
    found['traditional'] += forced
    return found


def taxes(law: Law, plan: Plan, year: int, ages: list[int], income: Fraction, wages: Fraction, benefit: Fraction,
          held: tuple[Fraction, Fraction], index: Fraction, rates: tuple[Fraction, Fraction], draws: Mapping[str, Fraction]) -> Taxed:
    """Return the tax of a year at one split of its draw.

    ``income`` is pay after saving plus other income, ``held`` the opening brokerage value and basis. A sale takes the same
    share of the basis, and what stays invested pays the interest and dividends.
    """
    status, aged = 'single' if plan.spouse_age is None else 'mfj', cash.aged_people(law, ages)
    value, basis = held
    kept, gain = value - draws['brokerage'], draws['brokerage'] - brokerage.basis_sold(value, basis, draws['brokerage']) if value else ZERO
    if gain < 0:
        raise ValueError(f'{year}: a capital loss is not priced')
    interest, dividends = kept * rates[0], kept * rates[1]
    ordinary = income + interest + draws['traditional']
    gains = gain + dividends
    ordinary += cash.taxable_benefits(law, status, benefit, ordinary + gains)
    agi = ordinary + gains
    allowed = cash.deduction(law, status, aged) * index + cash.senior_deduction(law, status, agi, aged, year)
    taxable, taxed_gains = max(ZERO, ordinary - allowed), max(ZERO, gains - max(ZERO, allowed - ordinary))
    floors, brackets = _scaled(law, f'fed.ordinary.floors.{status}', index), law.values('fed.ordinary.rates')
    gain_floors = _scaled(law, f'fed.gain.floors.{status}', index)
    at_gain_rates = cash.bracket_tax(taxed_gains, gain_floors, law.values('fed.gain.rates'), taxable)
    # 26 U.S.C. 1(h)(1): the gain rates only cap the tax, so the ordinary rates apply where they are lower.
    federal = min(cash.bracket_tax(taxable, floors, brackets) + at_gain_rates, cash.bracket_tax(taxable + taxed_gains, floors, brackets))
    if wages > F(law.value('ss.wage_base')) * index:
        raise ValueError(f'{year}: pay above the Social Security limit is not priced')
    exemption, falls, higher = MINIMUM_TAX[status]
    base = max(ZERO, agi - max(ZERO, exemption * index - max(ZERO, agi - falls * index) / 2))
    other = base - min(base, gains)
    minimum = (F('0.26') * other + F('0.02') * max(ZERO, other - higher * index)
               + cash.bracket_tax(min(base, gains), gain_floors, law.values('fed.gain.rates'), taxable)) > federal
    total = (federal + wages * F(law.value('payroll.social_security_rate.employee') + law.value('payroll.medicare_rate.employee'))
             + WAGE_SURTAX * max(ZERO, wages - SURTAX_START[status])
             + INVESTMENT_SURTAX * min(interest + gains, max(ZERO, agi - SURTAX_START[status])))
    if plan.oregon:
        total += cash.oregon_joint_tax(law, agi, federal, 'dor')
    return Taxed(interest, dividends, agi, total, minimum)


def _scaled(law: Law, name: str, index: Fraction) -> list[Fraction]:
    """Return a row of 2027 floors at a later year's prices."""
    return [F(value) * index for value in law.values(name)]


def smallest(points: Sequence[Fraction], margin: Callable[[Fraction], Fraction], beyond: Callable[[Fraction], bool]) -> Fraction:
    """Return the smallest legal total draw that pays the year, or all there is when none does.

    A legal total is the forced draw, a whole dollar, a point at which an account is empty (``points``, from the forced draw
    up), or a cent on either side of a cutoff, which ``beyond`` marks. Between two of these the margin only rises.
    """
    marks = set(points)
    for low, high in pairwise(points):
        if beyond(low) != beyond(high):
            cents = _first(math.floor(low * 100), math.ceil(high * 100), lambda cent: beyond(F(cent, 100)) == beyond(high))
            marks |= {point for point in (F(cents - 1, 100), F(cents, 100)) if low < point < high}
    ordered = sorted(marks)
    if margin(ordered[0]) >= PAYS:
        return ordered[0]
    for low, high in pairwise(ordered):
        if margin(high) >= PAYS:
            return min(high, F(_first(math.floor(low), math.ceil(high), lambda dollars: dollars >= high or margin(F(dollars)) >= PAYS)))
    return ordered[-1]


def _first(low: int, high: int, holds: Callable[[int], bool]) -> int:
    """Return the first whole number after ``low`` at which a condition holds; it holds at ``high`` and from there back to the first."""
    while high - low > 1:
        middle = (low + high) // 2
        low, high = (low, middle) if holds(middle) else (middle, high)
    return high


def project(law: Law, plan: Plan, end_age: int | None = None) -> list[Year]:
    """Price every year from the one after the opening year to the end age, the plan's own unless another is given."""
    if plan.spouse_age is not None and (plan.salary and plan.retirement_age > plan.age + 1 or plan.roth_saving):
        raise ValueError('a couple with pay or a Roth target is not priced')
    if plan.oregon and (plan.inflation or plan.spouse_age is None or min(plan.age, plan.spouse_age) < 64):
        raise ValueError('Oregon tax is priced only for a couple of 65 or over, without inflation')
    return list(_years(law, plan, plan.end_age if end_age is None else end_age))


def first_gap(years: Sequence[Year]) -> int | None:
    """Return the age in the first year that leaves something unpaid, or None."""
    return next((year.age for year in years if year.unpaid), None)


def _years(law: Law, plan: Plan, end_age: int) -> Iterator[Year]:
    """Yield the priced years; each opens with the amounts the one before closed with."""
    brokerage_value, basis, traditional, roth, hsa_value = plan.brokerage, plan.basis, plan.traditional, plan.roth, plan.hsa
    access, unpaid, limits, exempt = plan.roth_access, ZERO, None, None
    status = 'single' if plan.spouse_age is None else 'mfj'
    returns = {plan.opening_year - 1 + place: (income, status) for place, income in enumerate(plan.past_income)}
    credit_end = 2 * F(law.value('or.exemption_credit.federal_agi_limit_per_filer'))
    prices, start = [ONE], rmd.start(law, plan.opening_year - plan.age, plan.start_age).age
    for step in range(1, end_age - plan.age + 1):
        year, age, working = plan.opening_year + step, plan.age + step, plan.age + step < plan.retirement_age
        phase, medical = 0 if working else 1, (ONE + plan.medical_inflation) ** step
        prices.append((ONE + plan.inflation) ** step)
        index = prices[step] / prices[1]
        ages = [age] if plan.spouse_age is None else [age, plan.spouse_age + step]
        # Pay and saving. Last year's pay for the first year is the entered salary.
        wages = plan.salary * (ONE + plan.wage_growth) ** step if working else ZERO
        limits = contributions.limits(law, index, limits)
        saved = contributions.deferral(law, limits, age, wages, plan.deferral * prices[step] if working else ZERO,
                                       plan.salary * (ONE + plan.wage_growth) ** (step - 1))[0]
        matched = contributions.match(limits, wages, saved, plan.match * prices[step] if working else ZERO)[0]
        to_hsa = contributions.hsa(law, limits, request=plan.hsa_saving * prices[step], pay_left=wages - saved, owner_age=age, family=None,
                                   joint=plan.spouse_age is not None, working=working)[0]
        # The benefit received after the earnings test.
        gross = plan.benefit * ss.price_index(prices, plan.claim_age, plan.age, step)
        exempt = ss.exempt(law, index, exempt)
        benefit = gross - ss.withheld(law, exempt, gross=gross, wages=wages, birth_year=plan.opening_year - plan.age, age=age,
                                      claimed=plan.claim_age, birth_month=None)
        # What has to be paid before the year's own tax, and what the HSA pays of it.
        covered = medicare.covered(law, ages, not working)
        surcharge = medicare.surcharge(law, status, medicare.tested(law, returns, year)[0], covered, index) if covered else ZERO
        care = plan.care[1] * prices[step] if plan.care[0] <= age < plan.care[0] + plan.care[2] else ZERO
        (before, later), (before_share, later_share) = plan.budgets, plan.budget_shares
        whole = hsa.budget_portion(law, ages, (before, ONE), (later, ONE), index=medical)
        marked = hsa.budget_portion(law, ages, (before, before_share), (later, later_share), index=medical)
        health = ZERO if working else whole + surcharge
        allowed = ZERO if working else hsa.qualified(law, health + care, marked, care * plan.care_share, surcharge, age)
        paid = hsa.paid(hsa_value, allowed)
        bills = (plan.working_spending if working else plan.retired_spending) * prices[step] + health + care - paid
        # The draw.
        required = rmd.forced(traditional, ZERO, rmd.required(law, age, start, traditional))
        room = {'brokerage': brokerage_value, 'traditional': traditional - required if age >= ACCESS_AGE and not working else ZERO,
                'roth': roth if age >= ACCESS_AGE else min(roth, access)}
        income = wages - saved - to_hsa + plan.other_income * prices[step]

        def tax(total: Fraction) -> Taxed:
            """Tax this year at a total draw."""
            return taxes(law, plan, year, ages, income, wages, benefit, (brokerage_value, basis), index,
                         (plan.interest[phase], plan.dividends[phase]), split(total, required, room))

        def margin(total: Fraction) -> Fraction:
            """Return the cash left at a total draw once taxes, what is overdue and the year's bills are paid."""
            return income + benefit + total - tax(total).total - unpaid - bills

        points = list(accumulate((room[name] for name in ACCOUNTS), initial=required))
        total = smallest(points, margin, lambda draw: plan.oregon and tax(draw).agi > credit_end)
        draws, taxed, left = split(total, required, room), tax(total), margin(total)
        if taxed.minimum:    # a smaller draw priced too low still did not pay, so only the chosen one matters
            raise ValueError(f'{year}: a year in which the minimum tax could be due is not priced')
        unpaid, left = (_kept(-left), ZERO) if left < PAYS else (ZERO, max(ZERO, left))
        # What is left is saved: the Roth target of a working year, then the brokerage account.
        to_roth = min(left, plan.roth_saving * prices[step]) if working else ZERO
        if to_roth and (to_roth > ROTH_LIMIT * prices[step] or taxed.agi > ROTH_INCOME * prices[step]):
            raise ValueError(f'{year}: a Roth target near the limits on Roth saving is not priced')
        # Closing amounts: returns come after deposits and withdrawals.
        growth = ONE + plan.returns[phase]
        held = brokerage.year(value=brokerage_value, basis=basis, sale=draws['brokerage'], interest_yield=plan.interest[phase],
                              dividend_yield=plan.dividends[phase], total_return=plan.returns[phase], deposit=left - to_roth)
        brokerage_value, basis = _kept(held.closing_value), _kept(held.closing_basis)
        traditional = _kept((traditional - draws['traditional'] + saved + matched) * growth)
        roth = _kept((roth - draws['roth'] + to_roth) * growth)
        access = max(ZERO, access - draws['roth']) + to_roth
        hsa_value = _kept((hsa_value - paid + to_hsa) * growth)
        returns[year] = (taxed.agi, status)
        yield Year(year, age, prices[step], wages, saved, to_hsa, matched, benefit, required, surcharge, allowed, paid, draws,
                   taxed.interest, taxed.dividends, taxed.agi, taxed.total, unpaid, left - to_roth, to_roth, brokerage_value,
                   basis, traditional, roth, hsa_value)
