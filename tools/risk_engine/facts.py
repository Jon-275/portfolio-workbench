"""Per-year facts of a plan, computed from entered inputs and law literals.

A fact is anything about a year that does not depend on that year's withdrawal, tax, balances
or returns. The v1.7.0 engine read its facts from the calculated cells of a saved workbook.
This module computes the same cells from the entered inputs, each in its formula's own order
of operations (``saved_rows``, ``input_rows``, ``law_cells``), and then builds the facts from
them with the arithmetic the v1.7.0 engine applied to the saved ones (``plan_facts``).

Every value is computed at full precision. A v1.7.0 workbook saved each calculated cell with
at most 15 significant digits and the v1.7.0 engine read those; nothing here rounds that
way. The rounding survives only in a test-side oracle, and ``tests/precision_moves.py``
counts the last-digit moves its removal causes. Two rules hold for every fact: a price index
is ``compound(base, n)``, and a total is added left to right from zero (``_total``); no host
power function, exact fraction or compensated sum is used. The VBA engine is written against
``compound``, ``plan_facts``, ``law_cells``, ``input_rows``, ``assumptions`` and the fields
of ``YearFacts``, ``OpeningFacts`` and ``Assumptions``, so these are frozen. Each market
path is priced from facts computed at its own prices (``market.priced_model``), so its price
tape and its ledger read one price factor, made by ``compound``.

One saved cell the v1.7.0 engine read is not a fact. With the simple healthcare budget,
``Healthcare!P`` includes the year's Medicare surcharge (``Healthcare!L``), which follows
from income two years earlier. ``saved_rows`` gives the budget before any surcharge and has
no ``Healthcare!L``; the model adds the surcharge of the year's tier.
"""

from __future__ import annotations

from collections.abc import Iterable, Iterator, Mapping, Sequence
from dataclasses import dataclass
from math import floor, inf, isfinite
from sys import float_info
from types import MappingProxyType
from typing import NamedTuple

from filing_profile import PROFILE_ROW
from input_order import (AT_CLAIM_AGE, AT_FULL_RETIREMENT_AGE, BENEFIT_ROW, BENEFITS, BIRTH_MONTH_ROWS, CLAIM_AGE_ROW, FULL_RETIREMENT_AGE,
                         OLDEST_CLAIM, ROWS, SHEET, SPOUSE_BENEFIT_ROW, SPOUSE_CLAIM_AGE_ROW, SURVIVOR_SHARE_ROW, YOUNGEST_CLAIM, Benefit)
from irmaa_history import HISTORY, MEDICARE_AGE, older_return_status, projected_return_status, record_error
from roth_contributions import annual_limits

from .paths import AccountReturns
from .plan_inputs import Conventions, PlanInputs, RiskSettings
from .scenario import (CACHED_INPUT_ROWS, HSA_RETURN_ROWS, OLDEST_START, START_AGE_ROW, YOUNGEST_START, Cell, Scenario,
                       ScenarioError, claim_age_allowed)
from .social_security import (claim_amount, claim_numerator, full_retirement_months, gross, monthly_exempt, received, survivor_gross,
                              tested, withheld)
from .tax import SeniorDeductionLaw

Cells = dict[tuple[str, str], Cell]

BASE_YEAR = 2026
RETURN_ROWS = ((17, 18), (19, 20), (21, 22), (134, 135))  # taxable, traditional, Roth, HSA
PORTFOLIO_ROWS = (23, 24)
QUALIFIED_ROWS, INTEREST_ROWS = (63, 64), (65, 66)
PLAN_ROWS = 70
BALANCE_ROWS = (25, 26, 27, 31)
# Each federal and California bracket table: first row and length. Column D holds the rate steps.
BRACKET_TABLES = ((6, 7), (17, 3), (30, 9), (144, 7), (154, 3), (160, 9))
OLDER_SURCHARGE_SUMS = range(89, 95)  # Column E of a workbook up to v1.7.0: formulas of a 2026 surcharge table that no rule reads.
COVERAGE = ('None', 'Marketplace', 'Other', 'COBRA', 'Marketplace')
# The age required withdrawals start. The rows of the law block on Tax_Tables hold the first and last birth year of a
# cohort (columns B and C, blank for no bound) and its age (D); the 1959 cohort is provisional while its status is 1.
# Each cohort starts the year after the one above it ends, so every birth year has one start age.
START_AGE_COHORTS = range(521, 525)
UNSETTLED_COHORT, START_AGE_STATUS = 523, 'B525'
# The Uniform Lifetime divisors by age from 72 to 120. The last one stands for every later age.
DIVISOR_72 = 'B535'
DIVISOR_CELLS = (*(f'B{row}' for row in range(99, 132)), *(f'H{row}' for row in range(99, 114)))

# The Medicare surcharge of 2027, in column C of its block on Tax_Tables: the Single floors, and the monthly Part B amounts
# with the Part D ones five rows below them. The law's minimum of floors 1 to 4 and the rounding are in column B.
SURCHARGE_FLOORS, SURCHARGE_PART_B = range(441, 446), range(451, 456)
SURCHARGE_MINIMA, SURCHARGE_STEP = range(461, 465), 'B465'
SURCHARGE_BASE_YEAR = 2027

# The yearly limits on workplace and health saving, in their block on Tax_Tables: for each figure of ``SavingLimits`` the cell
# of its 2027 amount and that of the step its increases are rounded down to. The law does not index the last one.
LIMIT_CELLS: tuple[tuple[str, str | None], ...] = (
    ('C413', 'B421'), ('C414', 'B421'), ('C415', 'B421'), ('C416', 'B422'), ('C417', 'B423'), ('C418', 'B424'), ('C419', 'B424'), ('C420', None))
LIMITS_BASE_YEAR = 2027
# The deduction for people aged 65 or over, in its block on Tax_Tables: the amounts and the rate, then its first and last tax year.
SENIOR_AMOUNTS, SENIOR_YEARS = ('B507', 'B508', 'B509', 'B510'), ('B511', 'B512')

# From the first age on a person may save a catch-up above the limit on deferrals. From the second to before the third it is larger.
CATCH_UP_AGE, LARGER_CATCH_UP_AGE, LARGER_CATCH_UP_END = 50, 60, 64
NOT_SAVING, WITHIN_LIMITS, ABOVE_LIMIT = 'Not saving', 'Within limits', 'Above the limit'
MUST_BE_ROTH, WAGES_ESTIMATED = 'Catch-up must be Roth', ' (wages estimated)'
# The Social Security claim factors, times 3,600, by claim age, and the full retirement age in months by birth year, the last row
# for that year and later (20 CFR 404.409, .410 and .313). The law counts a person born on 1 January with the births of the year before.
# The plan asks for a year only, and uses it as entered.
CLAIM_FACTOR_CELLS = {age: f'B{476 + age - YOUNGEST_CLAIM}' for age in range(YOUNGEST_CLAIM, OLDEST_CLAIM + 1)}
RETIREMENT_AGE_CELLS = {born: f'B{485 + born - 1957}' for born in range(1957, 1961)}
CLAIM_FACTOR_REFUSAL = ('The claim factors in Tax_Tables!B476:B484 must be numbers above 0, and the full retirement ages in '
                        'Tax_Tables!B485:B488 at most 12 months below the last of them.')
# The owner of a health savings account may save more from this age on, and nothing from Medicare age on. An entered 126 is never.
HSA_CATCH_UP_AGE, NEVER_ENROLLED = 55, 126
WITHIN_LIMIT, COVERAGE_ASSUMED = 'Within limit', ' (coverage assumed)'
AT_MEDICARE_AGE, AFTER_OWNER_DEATH = 'Stopped at Medicare age', "Stopped at the owner's death"
# The Social Security earnings test (42 USC 403(b) and (f)), for wages while a benefit claimed before full retirement age is paid.
# The monthly exempt amounts of 2027 are in their block on Tax_Tables: for the years before the year of full retirement age, and
# for the months of that year before the birth month. Later ones follow the plan's prices and are rounded to the nearest step
# (42 USC 403(f)(8)(B)). One dollar is withheld for each two above the first amount, or each three above the second (403(f)(3)).
EXEMPT_CELLS, EXEMPT_BASE_YEAR, EXEMPT_STEP = ('B498', 'B499'), 2027, 10
DOLLARS_BEFORE, DOLLARS_DURING = 2, 3
# What the plan says of a person's benefit in a year.
NOT_CLAIMED, PAID, REDUCED, WITHHELD_IN_FULL = 'Not claimed', 'Paid', 'Reduced by earnings', 'Withheld in full'
ENDED, NO_BENEFIT = 'Ended', 'No benefit'


@dataclass(frozen=True, slots=True)
class Assumptions:
    """Plan-wide investment assumptions: account returns and brokerage yields by phase.

    Returns are in taxable, traditional, Roth and health savings account order. Yields are
    the qualified dividend yield and the interest yield of the brokerage account, and
    ``state_exempt_yields`` the part of the interest yield, working and retired, that comes
    from Treasury interest. ``years`` counts the plan years after the opening year.
    """

    returns_working: AccountReturns
    returns_retired: AccountReturns
    yields_working: tuple[float, float]
    yields_retired: tuple[float, float]
    state_exempt_yields: tuple[float, float]
    years: int


@dataclass(frozen=True, slots=True)
class OpeningFacts:
    """Balances and carried amounts at the start of the first plan year."""

    year: int
    taxable: float
    basis: float
    traditional: float
    hsa: float
    roth: tuple[float, float, float, float]
    regular: tuple[float, float]
    conversions: tuple[float, float]
    seasoned: tuple[float, float]
    first_ira_year: tuple[int, int]
    federal_loss: float
    state_loss: float
    irmaa_lookback: tuple[float, float]
    tax_payable: float


class SavingLimits(NamedTuple):
    """What the law lets one person save in a year, with the catch-up from 50 on and the one of ages 60 to 63.

    ``annual_additions`` limits that saving without catch-ups and the employer's money together. A catch-up must be Roth when
    the person's wages of the year before were above ``roth_catch_up_wage_threshold``. The last three limit what goes to a
    health savings account: by its owner's coverage, and what the owner may add from 55 on. After 2027 each but that last one
    is an estimate that follows prices.
    """

    deferral: float
    catch_up: float
    catch_up_60_63: float
    annual_additions: float
    roth_catch_up_wage_threshold: float
    hsa_self_only: float
    hsa_family: float
    hsa_catch_up: float


class EarningsExempt(NamedTuple):
    """The wages of a year that take nothing from a Social Security benefit claimed before full retirement age.

    ``before`` is for the years before the year of full retirement age, and ``during`` for that year. Each is twelve times a
    monthly amount. After 2027 each is an estimate that follows prices.
    """

    before: float
    during: float


class PriorWages(NamedTuple):
    """One person's wages of the year before from this employer, and whether they are an estimate for a blank entry."""

    amount: float
    estimated: bool


class OwnerSaving(NamedTuple):
    """One person's 401(k) saving of a year: what is saved before tax, and what was asked for above the limit and stays in pay.

    ``must_be_roth`` says that the person has no catch-up for that reason, and ``estimated`` that an estimate of last year's
    wages decided on it.
    """

    saved: float
    excess: float
    must_be_roth: bool = False
    estimated: bool = False

    @property
    def status(self) -> str:
        """Say how the saving stands to the limit. Half a cent or less is what the split of a request leaves in the last bits."""
        if self.excess * 200 > 1:
            said = MUST_BE_ROTH if self.must_be_roth else ABOVE_LIMIT
        elif self.saved > 0:
            said = WITHIN_LIMITS
        else:
            return NOT_SAVING
        return said + WAGES_ESTIMATED if self.estimated else said


class HsaSaving(NamedTuple):
    """A year's saving to the health savings account: what is saved, and what was asked for, could be paid and stays in pay.

    ``stopped`` says why the owner may not save at all, and is empty when they may. ``assumed`` says that no coverage was entered.
    """

    saved: float
    excess: float
    stopped: str = ''
    assumed: bool = False

    @property
    def status(self) -> str:
        """Say how the saving stands to the limit. Half a cent or less is what earlier steps leave in the last bits of pay."""
        above = self.excess * 200 > 1
        if not above and self.saved * 200 <= 1:
            return NOT_SAVING
        if self.stopped:
            return self.stopped
        said = ABOVE_LIMIT if above else WITHIN_LIMIT
        return said + COVERAGE_ASSUMED if self.assumed else said


@dataclass(frozen=True, slots=True)
class YearFacts:
    """One plan year's facts: every field of ``annual.Period`` that is not a tax quote.

    ``Period.sheet``, ``year_tax``, ``payroll`` and ``sdi`` are absent: the policy step binds
    them in ``AnnualModel.from_facts``. ``household`` is ``Single``, ``Joint`` or ``Survivor``.
    ``fixed_spending`` is ``core_spending - flexible_base``, the part a guardrail cannot cut.
    ``dating_rate`` is the inflation rate that dates the published tax amounts: an amount
    published for 2027 is priced at ``tax_index / (1 + dating_rate)``. It is the entered rate,
    or the first rate of the price path when the plan opens in 2026, as in v1.7.0.
    ``deferral_by_owner`` is what the primary and the spouse save of ``deferral``. ``primary_hsa_contribution`` is
    ``hsa_contribution`` when the primary owns that account, and 0 when a living spouse does. ``social_security`` is what
    the household receives, after the earnings test, and ``benefit_by_owner`` is the primary's and the spouse's part of it. A
    survivor's benefit is the primary's part.
    """

    year: int
    step: int
    household: str
    age: int
    spouse_age: int
    owner_age: int
    working: bool
    filing_status: str
    survivor: bool
    has_spouse: bool
    cpi: float
    tax_index: float
    medical_index: float
    baseline: AccountReturns
    wages: float
    primary_wages: float
    spouse_wages: float
    deferral: float
    hsa_contribution: float
    match: float
    social_security: float
    other_income: float
    exempt: float
    cash_income: float
    core_spending: float
    fixed_spending: float
    flexible_base: float
    one_off: float
    medical: float
    qualified_medical: float
    long_term_care: float
    medicare_count: int
    surcharge_qualifies: bool
    legacy_irmaa_count: int
    irmaa_single: bool
    aca: tuple[float, float, float]
    roth_target: float
    savings_capacity: tuple[float, float]
    roth_phaseout: tuple[float, float] | None
    savings_share: float
    rmd_divisor: float
    sepp_window: bool
    dating_rate: float
    deferral_by_owner: tuple[float, float]
    primary_hsa_contribution: float
    benefit_by_owner: tuple[float, float]
    contribution_limits: SavingLimits
    earnings_test_exempt: EarningsExempt


class RmdStart(NamedTuple):
    """The age required withdrawals start in the plan, the age the law gives, and how the two relate.

    ``basis`` is ``Hypothetical`` when the entered age is not the law's, ``Provisional`` when the law's age is not
    settled yet, else ``Law``.
    """

    age: int
    law_age: int
    basis: str


@dataclass(frozen=True, slots=True)
class PlanFacts:
    """The facts of a whole plan: assumptions, the opening position and each year in order."""

    assumptions: Assumptions
    opening: OpeningFacts
    years: tuple[YearFacts, ...]


def scenario_inputs(scenario: Scenario) -> PlanInputs:
    """Return the entered inputs and law literals a loaded scenario holds; no calculated cell passes.

    The calculated ``Inputs`` rows, the tax table's formula cells and the saved annual rows
    are left behind: facts are computed again from what was entered. A scenario holds no
    market run settings, so the pairs, seed and inflation variation read zero here; a market
    run loads its inputs with ``load_plan_inputs``.

    Two older layouts are refused, because their v1.7.0 figures do not follow from entered
    inputs by the release's rules: one without the Social Security price index when the entered
    inflation rate is negative, and one without a health savings account return when that
    account's mix differs from the Roth mix.

    A layout without the dated Medicare return history is not refused. Its saved status of
    each lookback return followed from entered inputs, and ``_year_facts`` computes it with
    ``irmaa_history.older_return_status``.
    """
    calculated = {*CACHED_INPUT_ROWS, *HSA_RETURN_ROWS}
    values = {row: value for row, value in scenario.inputs.items() if row not in calculated}
    if not scenario.benefit_floor and _real(values.get(14), 'Inputs row 14') < 0:
        raise ScenarioError('Projection!CG4: rebuild this workbook to plan with falling prices.')
    mix = scenario.allocation
    if HSA_RETURN_ROWS[0] not in scenario.inputs and (mix.working[3], mix.retirement[3]) != (mix.working[2], mix.retirement[2]):
        raise ScenarioError('Inputs!B134: rebuild this workbook to give the health savings account its own return.')
    formulas = {f'D{row}' for start, length in BRACKET_TABLES for row in range(start, start + length)}
    formulas |= {f'E{row}' for row in OLDER_SURCHARGE_SUMS}
    law = {place: value for place, value in scenario.tax.items() if place not in formulas}
    sequence = scenario.sequence
    risk = RiskSettings(
        int(sequence.get(5, 0)), (sequence.get(6, 0.0), sequence.get(7, 0.0), sequence.get(8, 0.0)),
        scenario.return_basis, scenario.stress_returns, 0, 0, 1.0, False, 0.0, 0.0, 0.0, 0.0)
    conventions = Conventions(scenario.real_wage_growth, scenario.benefit_floor, scenario.retained_investment_basis)
    return PlanInputs(MappingProxyType(values), MappingProxyType(dict(scenario.one_offs)), mix, MappingProxyType(law),
                      risk, scenario.state_policy, conventions, scenario.digest, scenario.sources, scenario.early_loss,
                      scenario.state_exempt)


def _real(value: Cell, place: str) -> float:
    """Return a number; refuse text, a blank or a truth value."""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError(f'{place} needs a number.')
    return value


def _number(inputs: PlanInputs, row: int) -> float:
    """Return an entered number of the selected scenario."""
    return _real(inputs.values.get(row), f'Inputs row {row}')


def _law(inputs: PlanInputs, address: str) -> float:
    """Return a numeric law literal."""
    return _real(inputs.law.get(address), f'Tax_Tables!{address}')


def _source(inputs: PlanInputs, address: str) -> float:
    """Return a number of the law source blocks; a workbook without them has none, and is refused by the cell."""
    return _real(inputs.sources.get(address), f'Tax_Tables!{address}')


def _start_age(value: float, place: str) -> int:
    """Return a start age, a whole number from 72 to 120, or refuse it."""
    if value % 1 or not YOUNGEST_START <= value <= OLDEST_START:
        raise ValueError(f'{place} needs a whole age from {YOUNGEST_START} to {OLDEST_START}.')
    return int(value)


def _owner(inputs: PlanInputs) -> int:
    """Return the owner of the traditional account: 1 for the primary, 2 for the spouse."""
    owner = _number(inputs, 97)
    if owner not in (1, 2):
        raise ValueError('The account owner must be the primary or the spouse.')
    return int(owner)


def _opening_year(inputs: PlanInputs) -> int:
    """Return the entered opening year; a layout without one opens in 2026."""
    return int(_number(inputs, 130)) if 130 in inputs.values else BASE_YEAR


def _last_birth_year(inputs: PlanInputs, row: int, before: float) -> float:
    """Return the last birth year of a cohort, given the last one of the cohort above it. The last cohort has no end."""
    if row > START_AGE_COHORTS[0] and _source(inputs, f'B{row}') != before + 1:
        raise ValueError(f'Tax_Tables!B{row} needs the year after Tax_Tables!C{row - 1}.')
    if row == START_AGE_COHORTS[-1]:
        return inf
    last = _source(inputs, f'C{row}')
    if last % 1 or last <= before:
        raise ValueError(f'Tax_Tables!C{row} needs a whole year that is not before the first birth year of its row.')
    return last


def rmd_start(inputs: PlanInputs) -> RmdStart:
    """Return the age at which the owner's required withdrawals start.

    The owner was born in the opening year less the age reached in it, and the law block gives the age of that birth
    year. An entered age replaces it. It is the owner's own age, so it does not change when the owner dies.
    """
    birth = _opening_year(inputs) - int(_number(inputs, 7 + _owner(inputs)))
    found = law_age = 0
    last = -inf
    # Every figure is checked, so a wrong one stops each plan and not only the plans of its birth years.
    for row in START_AGE_COHORTS:
        last = _last_birth_year(inputs, row, last)
        age = _start_age(_source(inputs, f'D{row}'), f'Tax_Tables!D{row}')
        if birth <= last and not found:
            found, law_age = row, age
    status = _source(inputs, START_AGE_STATUS)
    if status not in (0, 1):
        raise ValueError(f'Tax_Tables!{START_AGE_STATUS} needs 0 for law or 1 for provisional.')
    unsettled = found == UNSETTLED_COHORT and status == 1
    entered = inputs.values.get(START_AGE_ROW)
    age = law_age if entered is None else _start_age(_number(inputs, START_AGE_ROW), f'Inputs row {START_AGE_ROW}')
    return RmdStart(age, law_age, 'Hypothetical' if age != law_age else 'Provisional' if unsettled else 'Law')


def rmd_divisors(inputs: PlanInputs) -> tuple[float, ...]:
    """Return the Uniform Lifetime divisors for ages 72 to 120, each a number above 0."""
    divisors = (_source(inputs, DIVISOR_72), *(_law(inputs, cell) for cell in DIVISOR_CELLS))
    for cell, divisor in zip((DIVISOR_72, *DIVISOR_CELLS), divisors, strict=True):
        if not divisor > 0:
            raise ValueError(f'Tax_Tables!{cell} needs a number above 0.')
    return divisors


class SurchargeLaw(NamedTuple):
    """The Medicare surcharge figures of 2027: the Single floors, the law's minimum of floors 1 to 4, the rounding and the yearly amounts."""

    floors: tuple[float, ...]
    minima: tuple[float, ...]
    step: float
    yearly: tuple[float, ...]


class SurchargeTable(NamedTuple):
    """One year's Medicare surcharge: the five floors of each kind of return, and a person's yearly amount in tiers 0 to 5."""

    single: tuple[float, ...]
    joint: tuple[float, ...]
    amounts: tuple[float, ...]

    def tier(self, income: float, single: bool) -> int:
        """Return the tier of an income: the number of floors 1 to 4 it is above, and one more when it reaches floor 5."""
        *lower, top = self.single if single else self.joint
        return [income > limit for limit in lower].count(True) + (income >= top)


def surcharge_law(inputs: PlanInputs) -> SurchargeLaw:
    """Read the surcharge figures of 2027. A person in a tier pays its Part B and its Part D amount in each of 12 months.

    A figure no plan can use is refused by the name of its cell: a blank, a floor that is not above 0 and the floor before
    it, an amount below 0, and a minimum floor or a rounding that is not above 0.
    """
    def positive(cell: str) -> float:
        """Return a figure that is above 0."""
        value = _source(inputs, cell)
        if not value > 0:
            raise ValueError(f'Tax_Tables!{cell} needs a number above 0.')
        return value

    floors = [positive(f'C{SURCHARGE_FLOORS[0]}')]
    for row in SURCHARGE_FLOORS[1:]:
        value = _source(inputs, f'C{row}')
        if not value > floors[-1]:
            raise ValueError(f'Tax_Tables!C{row} needs a number above Tax_Tables!C{row - 1}.')
        floors.append(value)
    amounts = {}
    for row in range(SURCHARGE_PART_B.start, SURCHARGE_PART_B.stop + 5):
        amounts[row] = _source(inputs, f'C{row}')
        if amounts[row] < 0:
            raise ValueError(f'Tax_Tables!C{row} needs a number of 0 or more.')
    return SurchargeLaw(tuple(floors), tuple(positive(f'B{row}') for row in SURCHARGE_MINIMA), positive(SURCHARGE_STEP),
                        tuple((amounts[row] + amounts[row + 5]) * 12 for row in SURCHARGE_PART_B))


def surcharge_table(law: SurchargeLaw, factor: float) -> SurchargeTable:
    """Return the surcharge of a year with ``factor`` times the prices of 2027: the published one at 1, a forecast otherwise.

    Floors 1 to 4 follow prices, but not below the law's minimum, and floor 5 never falls. A floor is rounded to the cent
    and then to the nearest thousand, a half up both times. A joint floor is a multiple of the rounded Single one: twice
    floors 1 to 4 and one and a half times floor 5. The amounts follow prices and are not rounded.
    """
    def rounded(value: float) -> float:
        """Round a floor to the cent and then to the step of the law."""
        return floor((floor(value * 100 + 0.5) + 50 * law.step) / (100 * law.step)) * law.step

    *published, top = law.floors
    lower = tuple(rounded(max(value * factor, minimum)) for value, minimum in zip(published, law.minima, strict=True))
    highest = rounded(top * max(1.0, factor))
    return SurchargeTable((*lower, highest), (*(value * 2 for value in lower), highest * 1.5),
                          (0.0, *(amount * factor for amount in law.yearly)))


def _positive(inputs: PlanInputs, address: str) -> float:
    """Return a number above 0 of the law source blocks."""
    value = _source(inputs, address)
    if not value > 0:
        raise ValueError(f'Tax_Tables!{address} needs a number above 0.')
    return value


def _whole_year(inputs: PlanInputs, address: str) -> int:
    """Return a tax year of the law source blocks."""
    value = _source(inputs, address)
    if value % 1:
        raise ValueError(f'Tax_Tables!{address} needs a whole year.')
    return int(value)


def senior_law(inputs: PlanInputs) -> SeniorDeductionLaw:
    """Read the deduction for people aged 65 or over, in the block's order: what it is and the tax years that have it."""
    amount, rate, single, joint = (_positive(inputs, address) for address in SENIOR_AMOUNTS)
    first, last = (_whole_year(inputs, address) for address in SENIOR_YEARS)
    if last < first:
        raise ValueError(f'Tax_Tables!{SENIOR_YEARS[1]} needs a year that is not before Tax_Tables!{SENIOR_YEARS[0]}.')
    return SeniorDeductionLaw(amount, rate, single, joint, first, last)


def _raised(published: float, step: float, factor: float, before: float, year: int) -> float:
    """Return a limit at ``factor`` times the prices of 2027: whole steps above the published one, and never below ``before``."""
    steps = (published * factor - published) / step
    if not isfinite(steps):
        raise ValueError(f'The contribution limits cannot be represented in {year}.')
    return max(before, published + step * float(floor(steps)))


def saving_limits(inputs: PlanInputs, rows: Sequence[_Row]) -> tuple[SavingLimits, ...]:
    """Return the limits of each plan year in order: the published ones of 2027, then a forecast that follows prices."""
    # Every limit is checked before the first step, as the sheet reader of the workbook does.
    limits: tuple[float, ...] = tuple(float(_positive(inputs, figure)) for figure, _ in LIMIT_CELLS)
    published, found = tuple(zip(limits, [None if step is None else _positive(inputs, step) for _, step in LIMIT_CELLS], strict=True)), []
    for row in rows:
        factor = row.tax_index / (1 + row.dating_rate)
        limits = tuple(figure if step is None else _raised(figure, step, factor, before, row.year)
                       for (figure, step), before in zip(published, limits, strict=True))
        found.append(SavingLimits(*limits))
    return tuple(found)


def earnings_exempt(inputs: PlanInputs, rows: Sequence[_Row]) -> tuple[EarningsExempt, ...]:
    """Return the exempt amounts of the earnings test for each plan year in order. They follow prices and never fall."""
    published, found = tuple(float(_positive(inputs, cell)) for cell in EXEMPT_CELLS), []
    monthly = published
    for row in rows:
        base_index = 1 + row.dating_rate
        if not all(isfinite(12 * (figure * row.tax_index / base_index)) for figure in published):
            raise ValueError(f'The exempt amounts of the earnings test cannot be represented in {row.year}.')
        monthly = tuple(monthly_exempt(figure, row.tax_index, base_index, EXEMPT_STEP, before)
                        for figure, before in zip(published, monthly, strict=True))
        found.append(EarningsExempt(12.0 * monthly[0], 12.0 * monthly[1]))
    return tuple(found)


def compound(base: float, n: int) -> float:
    """Return ``base`` compounded ``n`` times: start at 1.0 and multiply by ``base`` n times, in order.

    This is the one rule for a price index, in this engine and in the workbook's own. Each
    multiplication rounds once, so the result is the same on every machine and equals a
    running product that multiplies by the same rate each year. It is not the correctly
    rounded power, and no host power function is used. A negative ``n`` is refused.
    """
    if n < 0:
        raise ValueError('A price index cannot be compounded a negative number of times.')
    result = 1.0
    for _ in range(n):
        result *= base
    return result


def _total(amounts: Iterable[float]) -> float:
    """Add amounts one at a time, left to right, starting from zero: the one rule for a total."""
    total = 0.0
    for amount in amounts:
        total += amount
    return total


def _sum_product(weights: Sequence[float], amounts: Sequence[float]) -> float:
    """Add the products in sheet order, as ``SUMPRODUCT`` does."""
    total = 0.0
    for weight, amount in zip(weights, amounts, strict=True):
        total += weight * amount
    return total


def input_rows(inputs: PlanInputs) -> dict[int, float]:
    """Compute the ``Inputs`` rows v1.7.0 read from calculated cells, by row.

    They are the account returns after the fee, the return on the opening balances, the
    brokerage yields and the number of plan rows.
    """
    mix = inputs.allocation
    fee = _number(inputs, 131) if 131 in inputs.values else 0
    balances = [_number(inputs, row) for row in BALANCE_ROWS]
    total = _total(balances)
    rows: dict[int, float] = {}
    for phase, weights in enumerate((mix.working, mix.retirement)):
        returns = [(1 + _sum_product(account, mix.means)) * (1 - fee) - 1 for account in weights]
        for pair, rate in zip(RETURN_ROWS, returns, strict=True):
            rows[pair[phase]] = rate
        rows[QUALIFIED_ROWS[phase]] = _sum_product(weights[0], mix.qualified_yields)
        rows[INTEREST_ROWS[phase]] = _sum_product(weights[0], mix.ordinary_yields)
        weighted = _total(balance * rate for balance, rate in zip(balances, returns))
        rows[PORTFOLIO_ROWS[phase]] = weighted / total if total else returns[0]
    rows[PLAN_ROWS] = int(_number(inputs, 53)) - int(_number(inputs, 8)) + 1
    return rows


def state_exempt_yields(inputs: PlanInputs) -> tuple[float, float]:
    """The taxable account's yield of Treasury interest, working and retired: the interest yield over the marked assets alone.

    An asset that is not marked adds zero, so with every asset marked it is the interest yield, to the last digit.
    """
    mix, marks = inputs.allocation, inputs.state_exempt
    if marks is None:
        return 0.0, 0.0
    if not all(isinstance(mark, bool) for mark in marks):
        raise ValueError('Each asset of the plan is Treasury interest or not: true or false.')
    exempt = [rate if marked else 0.0 for rate, marked in zip(mix.ordinary_yields, marks, strict=True)]
    return _sum_product(mix.working[0], exempt), _sum_product(mix.retirement[0], exempt)


def assumptions(inputs: PlanInputs) -> Assumptions:
    """Compute the account returns, yields and plan length from the allocation and inputs."""
    rows = input_rows(inputs)
    (taxable, traditional, roth, hsa), (later_taxable, later_traditional, later_roth, later_hsa) = (
        tuple(rows[pair[phase]] for pair in RETURN_ROWS) for phase in (0, 1))
    return Assumptions(
        (taxable, traditional, roth, hsa), (later_taxable, later_traditional, later_roth, later_hsa),
        (rows[QUALIFIED_ROWS[0]], rows[INTEREST_ROWS[0]]), (rows[QUALIFIED_ROWS[1]], rows[INTEREST_ROWS[1]]),
        state_exempt_yields(inputs),
        int(rows[PLAN_ROWS]) - 1)


def law_cells(inputs: PlanInputs) -> dict[str, Cell]:
    """Return the tax table the engine prices from: the law literals and its 38 formula cells.

    The formula cells are each bracket table's rate steps (column D), computed here from the
    literals beside them.
    """
    cells: dict[str, Cell] = dict(inputs.law)
    for start, length in BRACKET_TABLES:
        prior: float | None = None
        for row in range(start, start + length):
            rate = _law(inputs, f'B{row}')
            cells[f'D{row}'] = rate if prior is None else rate - prior
            prior = rate
    return cells


class BenefitQuote(NamedTuple):
    """One person's yearly Social Security as entered, which age the amount is for, and the factor of their claim age times 3,600.

    ``numerator`` is 0 where no factor applies: with an amount at the claim age, or none.
    """

    amount: float
    basis: int
    numerator: float


@dataclass(frozen=True, slots=True)
class _Row:
    """One plan row's calendar and indexes, unrounded, as the workbook holds them in memory."""

    step: int
    year: int
    age: int
    spouse_age: int
    household: str
    phase: str
    cpi: float
    tax_index: float
    prior_tax_index: float
    medical_index: float
    benefit_indexes: tuple[float, float]
    wage_index: float
    dating_rate: float
    quotes: tuple[BenefitQuote, BenefitQuote]
    claims: tuple[int, int]

    @property
    def working(self) -> bool:
        """Say whether this is a working year."""
        return self.phase == 'Working'

    @property
    def filing(self) -> str:
        """Return the filing status: joint only while both are alive."""
        return 'MFJ' if self.household == 'Joint' else 'Single'


def _phase(age: int, retirement_age: float) -> str:
    """Name the plan phase of a year after the opening row."""
    if age < retirement_age:
        return 'Working'
    return 'Bridge' if age < 60 else 'Pre-Medicare' if age < 65 else 'Medicare'


def projection_age(value: float) -> int:
    """Validate the primary opening or ending age before allocating any annual series."""
    if type(value) not in (int, float) or not 0 <= value <= 125 or int(value) != value:
        raise ValueError('Projection ages must be whole numbers from 0 to 125.')
    return int(value)


def _claim_age(inputs: PlanInputs, row: int) -> int:
    """Return an entered Social Security claim age, refusing anything but a whole number from 62 to 70."""
    age = _number(inputs, row)
    if not claim_age_allowed(age):
        raise ValueError(f'Inputs row {row} needs a whole Social Security claim age from {YOUNGEST_CLAIM} to {OLDEST_CLAIM}.')
    return int(age)


def _check_benefits(inputs: PlanInputs, single: bool) -> None:
    """Refuse a yearly benefit below 0 and, for a couple, a survivor's share outside 0 to 1. A Single plan reads no spouse row."""
    for row in (BENEFIT_ROW,) if single else (BENEFIT_ROW, SPOUSE_BENEFIT_ROW):
        if _number(inputs, row) < 0:
            raise ValueError(f'Inputs row {row} needs a yearly Social Security benefit of 0 or more.')
    if not single and not 0 <= _number(inputs, SURVIVOR_SHARE_ROW) <= 1:
        raise ValueError(f'Inputs row {SURVIVOR_SHARE_ROW} needs a survivor share of Social Security from 0 to 1.')


def _claim_factor(inputs: PlanInputs, birth_year: int, claim_age: int) -> float:
    """Return the claim factor times 3,600 of a birth year and a claim age. Any figure of the block that cannot be used is refused."""
    numerators = {age: _source(inputs, cell) for age, cell in CLAIM_FACTOR_CELLS.items()}
    months = {born: _source(inputs, cell) for born, cell in RETIREMENT_AGE_CELLS.items()}
    last = months[max(months)]
    if not (all(figure > 0 for figure in numerators.values()) and all(own > 0 and 0 <= last - own <= 12 for own in months.values())):
        raise ValueError(CLAIM_FACTOR_REFUSAL)
    return claim_numerator(claim_age, full_retirement_months(birth_year, months), last, numerators)


def _quote(inputs: PlanInputs, benefit: Benefit, opening_age: int, claim_age: int) -> BenefitQuote:
    """Return one person's benefit as entered, with its claim factor. An amount needs its basis, and nothing is assumed for a blank.

    An amount at full retirement age is refused when the claim age is reached by the opening year, paid or not.
    So a birth year that needs a factor is never before 1957, the first of the table.
    """
    amount, blank = _number(inputs, benefit.amount), inputs.values.get(benefit.basis) is None
    basis = 0 if blank else _number(inputs, benefit.basis)
    if basis not in (AT_CLAIM_AGE, AT_FULL_RETIREMENT_AGE) and (amount or not blank):
        raise ValueError(f'Inputs row {benefit.basis} needs 1 or 2, for a benefit in row {benefit.amount} at the claim age or at '
                         'full retirement age.')
    if not amount or basis == AT_CLAIM_AGE:
        return BenefitQuote(amount, AT_CLAIM_AGE, 0)
    if opening_age >= claim_age:
        raise ValueError(f'Inputs row {benefit.basis} needs 1, and row {benefit.amount} the yearly amount before anything is '
                         'withheld for wages, or the amount at the claim age if it is not claimed yet: the claim age is reached by the opening year.')
    return BenefitQuote(amount, AT_FULL_RETIREMENT_AGE, _claim_factor(inputs, _opening_year(inputs) - opening_age, claim_age))


def _benefit_index(before: float, cpi: float, started: bool) -> float:
    """Return a person's benefit index: the highest price index from their claim year to now, or 0 while they have no benefit."""
    return max(before, cpi) if started else 0


def _benefits(inputs: PlanInputs, row: _Row) -> tuple[float, float]:
    """Return a year's benefit of the primary and of the spouse, before the earnings test.

    Each person has their own amount, times their own claim factor, on their own index. A survivor has the entered share of
    both amounts together, each with its own factor, on the primary's index, and the spouse's benefit ends. The benefit is 0
    before the claim.
    """
    (yours, theirs), (first, second) = row.benefit_indexes, row.quotes
    if row.household == 'Survivor':
        share = _number(inputs, SURVIVOR_SHARE_ROW)
        return survivor_gross(share, claim_amount(*first), claim_amount(*second), yours) if yours else 0, 0
    return gross(*first, yours) if yours else 0, gross(*second, theirs) if theirs else 0


def _birth_month(inputs: PlanInputs, row: int) -> int:
    """Return a birth month the earnings test needs. Nothing is assumed for a blank.

    A longevity stress can reach the year that needs it when the plan as entered does not, so the message speaks of the run.
    """
    month = 0 if inputs.values.get(row) is None else _number(inputs, row)
    if month not in range(1, 13):
        raise ValueError(f'Enter a birth month from 1 to 12 on {SHEET} row {ROWS[row]}. This run has wages in the year this person '
                         f'reaches {FULL_RETIREMENT_AGE}, and they claim Social Security before it.')
    return int(month)


def _withheld(inputs: PlanInputs, row: _Row, benefits: tuple[float, float], wages: tuple[float, float],
              exempt: EarningsExempt) -> tuple[float, float]:
    """Return what each person's own wages, before any saving, take from their own benefit. A survivor's benefit is the primary's.

    The birth month is looked at only in the year a person reaches full retirement age, and only when the test applies to them.
    """
    def of(person: int, age: int) -> float:
        """Return what is withheld from one person."""
        benefit, pay, claim = benefits[person], wages[person], row.claims[person]
        if not tested(benefit, pay, age, claim, FULL_RETIREMENT_AGE):
            return 0
        month = _birth_month(inputs, BIRTH_MONTH_ROWS[person]) if age == FULL_RETIREMENT_AGE else 0
        return withheld(benefit, pay, age, claim, FULL_RETIREMENT_AGE, month, *exempt, DOLLARS_BEFORE, DOLLARS_DURING)

    return of(0, row.age), of(1, row.spouse_age)


def _timing(entitled: float, claimed: bool, benefit: float, held: float) -> str:
    """Say how a person's benefit of a year stands. ``entitled`` is what they claim, in any units, and 0 for no benefit."""
    if not entitled:
        return NO_BENEFIT
    if not claimed:
        return NOT_CLAIMED
    if not held:
        return PAID
    return REDUCED if held < benefit else WITHHELD_IN_FULL


def _timings(inputs: PlanInputs, row: _Row, benefits: tuple[float, float], held: tuple[float, float]) -> tuple[str, str]:
    """Say how the benefits of the primary and the spouse stand in a year. A spouse's own benefit ends when they die."""
    (first, second), (yours, theirs) = row.quotes, row.benefit_indexes
    if row.household == 'Survivor':
        entitled = _number(inputs, SURVIVOR_SHARE_ROW) * (first.amount + second.amount)
        return _timing(entitled, yours > 0, benefits[0], held[0]), ENDED if second.amount else NO_BENEFIT
    return _timing(first.amount, yours > 0, benefits[0], held[0]), _timing(second.amount, theirs > 0, benefits[1], held[1])


def _index(value: float, field: str, year: int) -> float:
    """Require a positive normal binary64 price before it is used or written."""
    if not float_info.min <= value <= float_info.max:
        raise ValueError(f'The {field} cannot be represented in {year}.')
    return value


def _calendar(inputs: PlanInputs, inflation: Sequence[float] | None, end_age: int | None) -> list[_Row]:
    """Build every plan row's calendar and price indexes, the opening row first.

    With no inflation path, or one that repeats a single rate, an index is that rate
    compounded (``compound``); otherwise it compounds year by year, which is the same rule. Healthcare prices move with the path as they
    do with the entered rate. Pay follows the entered rate on every path. The entered rate
    and every rate of the path must be finite and greater than -100%. Even a positive
    annual factor can compound outside the range of a normal binary64 index. A claim age that is not a whole number
    from 62 to 70 stops the plan here, before any year is built, and so does a benefit or a survivor's share that cannot
    be used, or whose basis is missing. A spouse's entries are looked at in a Joint plan only.
    """
    opening_age = projection_age(_number(inputs, 8))
    years = projection_age(_number(inputs, 53) if end_age is None else end_age) - opening_age
    opening_year = _opening_year(inputs)
    base = _number(inputs, 14)
    if not isfinite(base) or base <= -1:
        raise ValueError('The entered inflation rate must be finite and greater than -100%.')
    medical = _number(inputs, 132) if 132 in inputs.values else base
    single = inputs.values.get(PROFILE_ROW) == 'Single'
    claims = _claim_age(inputs, CLAIM_AGE_ROW), 0 if single else _claim_age(inputs, SPOUSE_CLAIM_AGE_ROW)
    _check_benefits(inputs, single)
    rates = tuple(inflation) if inflation is not None else (base,) * max(0, years)
    if len(rates) != years:
        raise ValueError('The inflation path must give one rate for each plan year.')
    if any(not isfinite(rate) or rate <= -1 for rate in rates):
        raise ValueError('Each inflation rate must be finite and greater than -100%.')
    constant = len(set(rates)) <= 1
    opening_index = _index(compound(1 + base, opening_year - BASE_YEAR), 'opening tax index', opening_year)
    opening_ages = opening_age, 0 if single else int(_number(inputs, 9))
    yours, theirs = BENEFITS
    quotes = (_quote(inputs, yours, opening_ages[0], claims[0]),
              BenefitQuote(0, AT_CLAIM_AGE, 0) if single else _quote(inputs, theirs, opening_ages[1], claims[1]))
    # A benefit in payment at the opening rises from the opening prices.
    in_payment = (float(opening_ages[0] >= claims[0]), float(not single and opening_ages[1] >= claims[1]))
    rows = [_Row(0, opening_year, *opening_ages, 'Single' if single else 'Joint', 'Start', 1.0, opening_index, opening_index,
                 1.0, in_payment, 1.0, base, quotes, claims)]
    dating_rate = rates[0] if rates and opening_year == BASE_YEAR else base
    cpi = medical_index = 1.0
    for step, rate in enumerate(rates, 1):
        age, year = opening_age + step, opening_year + step
        cpi = _index(compound(1 + rate, step) if constant else cpi * (1 + rate), 'CPI', year)
        medical_rate = medical if rate == base else (1 + medical) * (1 + rate) / (1 + base) - 1
        factor = _index(1 + medical_rate, 'medical price factor', year)
        medical_index = _index(compound(factor, step) if constant else medical_index * factor,
                               'medical index', year)
        tax_index = _index(compound(1 + base, year - BASE_YEAR) if constant and rate == base else cpi * opening_index,
                           'tax index', year)
        wage_index = _index(compound(1 + base, step), 'wage index', year) if inputs.conventions.real_wage_growth else 1.0
        household = 'Single' if single else 'Survivor' if age > _number(inputs, 54) else 'Joint'
        spouse_age = 0 if single else opening_ages[1] + step
        before, their_before = rows[-1].benefit_indexes
        rows.append(_Row(
            step, year, age, spouse_age, household,
            _phase(age, _number(inputs, 10)), cpi, tax_index, rows[-1].tax_index, medical_index,
            (_benefit_index(before, cpi, age >= claims[0]),
             _benefit_index(their_before, cpi, household == 'Joint' and spouse_age >= claims[1])),
            wage_index, dating_rate, quotes, claims))
    return rows


def _start_cells(start: RmdStart) -> Cells:
    """Return the three cells every plan row shows about the start of required withdrawals."""
    return {('Projection', 'DC'): start.law_age, ('Projection', 'DD'): start.age, ('Projection', 'DE'): start.basis}


def _opening_cells(inputs: PlanInputs, first: _Row) -> Cells:
    """Compute the opening row: balances, carried losses and each person's Roth amounts."""
    single = first.household == 'Single'
    share = 1 if single else _number(inputs, 90)
    balance, basis, kind = _number(inputs, 27), _number(inputs, 30), _number(inputs, 28)
    # The workbook places the balance only for type 1 (Roth IRA) or 2 (workplace Roth); any other type gives zero.
    ira, plan, regular = (balance if kind == 1 else 0), (balance if kind == 2 else 0), (basis if kind == 1 else 0)
    cells: Cells = {
        ('Projection', 'B'): first.year, ('Projection', 'AG'): 0, ('Projection', 'AK'): 0,
        ('Projection', 'BC'): _number(inputs, 25), ('Projection', 'BD'): _number(inputs, 51),
        ('Projection', 'BE'): _number(inputs, 26), ('Projection', 'BG'): _number(inputs, 31),
        ('Projection', 'BW'): _number(inputs, 127), ('Projection', 'BY'): _number(inputs, 128),
        ('Roth_Access', 'N'): _number(inputs, 29), ('Roth_Access', 'O'): 0 if single else _number(inputs, 92),
        ('Roth_Access', 'AC'): regular * share, ('Roth_Access', 'AD'): regular * (1 - share),
        ('Roth_Access', 'AI'): ira * share, ('Roth_Access', 'AJ'): ira * (1 - share),
        ('Roth_Access', 'AK'): plan * share, ('Roth_Access', 'AL'): plan * (1 - share),
    }
    return cells | {('Roth_Access', column): 0 for column in ('AE', 'AF', 'AG', 'AH')}


def _budget(inputs: PlanInputs, household: str, age: int, spouse_age: int, medical_index: float, *,
            qualified: bool = False) -> float:
    """Return the simple healthcare budget of a retired year before any Medicare surcharge, or the part an HSA may pay."""
    def person(years: int) -> float:
        """Pick the budget before or from age 65, times the qualified share of the same age when asked for."""
        budget, share = (42, 144) if years < 65 else (43, 145)
        return _number(inputs, budget) * _number(inputs, share) if qualified else _number(inputs, budget)

    if household == 'Single':
        mix = person(age)
    elif household == 'Survivor':
        mix = person(age) * _number(inputs, 57)
    else:
        mix = (person(age) + person(spouse_age)) / 2
    return mix * medical_index


def _care(inputs: PlanInputs, age: int, medical_index: float) -> float:
    """Return the long-term care cost of a year inside the care window."""
    start = _number(inputs, 58)
    return _number(inputs, 59) * medical_index if start <= age < start + _number(inputs, 60) else 0


def _health(inputs: PlanInputs, row: _Row, care: float) -> Cells:
    """Compute one year's ``Healthcare`` cells: coverage, premiums, Marketplace amounts, Medicare counts."""
    def entered(number: int) -> float:
        """Return an entered number by row."""
        return _number(inputs, number)

    detailed, joint, index = entered(101) == 1, row.household == 'Joint', row.medical_index
    priced = detailed and not row.working
    primary = int(priced and entered(104) < 126 and row.age >= entered(104))
    spouse = int(joint and priced and entered(105) < 126 and row.spouse_age >= entered(105))

    def coverage(medicare: int, choice: int) -> str:
        """Name a person's coverage for the year; an entered choice that is not 0, 1, 2, 3 or 4 is refused."""
        if not detailed:
            return 'Legacy budget'
        if row.working or medicare:
            return 'Working budget' if row.working else 'Medicare'
        entered_choice = entered(choice)
        if entered_choice not in range(len(COVERAGE)):
            raise ValueError('An entered coverage choice must be a whole number from 0 to 4.')
        return COVERAGE[int(entered_choice)]

    def premium(medicare: int, parts: tuple[int, int], choice: int, quote: int) -> float:
        """Price one person's premium: the Medicare parts, or the entered quote unless uncovered."""
        if medicare:
            return (entered(parts[0]) + entered(parts[1])) * index
        return (0 if entered(choice) == 0 else entered(quote)) * index

    first, second = coverage(primary, 102), coverage(spouse, 103) if joint else 'Not covered'
    own = premium(primary, (108, 110), 102, 106) if priced else 0
    partner = premium(spouse, (109, 111), 103, 107) if priced and joint else 0
    exchange = int(first == 'Marketplace' and entered(116) == 1 and (row.age < 65 or entered(102) == 4))
    partner_exchange = int(joint and second == 'Marketplace' and entered(117) == 1
                           and (row.spouse_age < 65 or entered(103) == 4) and row.spouse_age >= entered(72))
    actual = (own if exchange else 0) + (partner if partner_exchange else 0)
    quote = 118 if exchange + partner_exchange == 2 else 119 if exchange else 120
    benchmark = (entered(quote) if exchange or partner_exchange else 0) * index
    guideline: float = 0
    if actual > 0 and benchmark > 0:
        column = 'C' if joint else 'B'
        guideline = (_law(inputs, f'{column}214') if row.year <= _law(inputs, 'A214')
                     else _law(inputs, f'{column}215') * row.prior_tax_index)
    cells: Cells = {
        ('Healthcare', 'D'): first, ('Healthcare', 'E'): second, ('Healthcare', 'F'): own, ('Healthcare', 'G'): partner,
        ('Healthcare', 'H'): entered(112) * index if priced else 0,
        ('Healthcare', 'I'): entered(113) * index if priced and joint else 0,
        ('Healthcare', 'J'): (entered(114) + (entered(115) if joint else 0)) * index if priced else 0,
        ('Healthcare', 'K'): care, ('Healthcare', 'M'): actual, ('Healthcare', 'N'): benchmark,
        ('Healthcare', 'O'): guideline, ('Healthcare', 'W'): primary, ('Healthcare', 'X'): spouse,
        # What an HSA may pay of the simple budget and of long-term care. A working year pays for care from its spending.
        ('Healthcare', 'AG'): 0 if detailed or row.working else _budget(inputs, row.household, row.age, row.spouse_age, index,
                                                                        qualified=True),
        ('Healthcare', 'AH'): 0 if row.working else care * entered(124),
    }
    if not detailed:
        budget = _budget(inputs, row.household, row.age, row.spouse_age, index)
        cells['Healthcare', 'P'] = (0 if row.working else budget + 0) + care
    return cells


def _catch_up(age: int, limits: SavingLimits) -> float:
    """Return what a person may save above the limit on deferrals in the year they reach this age."""
    if age < CATCH_UP_AGE:
        return 0.0
    return limits.catch_up_60_63 if LARGER_CATCH_UP_AGE <= age < LARGER_CATCH_UP_END else limits.catch_up


def _owner_saving(age: int, wages: float, asked: float, prior: PriorWages, limits: SavingLimits) -> OwnerSaving:
    """Return what a person of this age saves of what they ask for. Pay below the request is no excess.

    The plan saves before tax only, so a catch-up that must be Roth is not made (26 USC 414(v)(7)).
    """
    may_catch_up = age >= CATCH_UP_AGE
    must_be_roth = may_catch_up and prior.amount > limits.roth_catch_up_wage_threshold
    saved = max(0.0, min(wages, asked, limits.deferral + (0.0 if must_be_roth else _catch_up(age, limits))))
    return OwnerSaving(saved, min(max(0.0, wages), asked) - saved, must_be_roth, may_catch_up and prior.estimated)


def _unmade(saved: float, wages: float, asked: float, limits: SavingLimits) -> float:
    """Return what an employer is asked to add for a person but may not. It is never pay.

    The person's own saving and the employer's money share one limit, or pay if that is less. A catch-up takes none of it.
    """
    room = max(0.0, min(limits.annual_additions, wages) - min(saved, limits.deferral))
    return asked - min(asked, room)


def _first_share(inputs: PlanInputs, joint: bool, total: float) -> float:
    """Return the primary's part of an amount that two earners split as they split pay. One earner, or a survivor, has it all."""
    return total * _number(inputs, 126) if joint and _number(inputs, 11) != 1 else total


def first_year_prior_wages(inputs: PlanInputs) -> tuple[PriorWages, PriorWages]:
    """Return the wages of the opening year from this employer, of the primary and the spouse, for the first plan year.

    A blank entry takes the person's part of this year's salary, as an estimate. An entered 0 is 0. In the opening year both
    people of a couple are alive.
    """
    salary = _number(inputs, 12)
    first = _first_share(inputs, inputs.values.get(PROFILE_ROW) != 'Single', salary)

    def of(row: int, own: float) -> PriorWages:
        """Return one person's wages: the entry, or their own salary where it is blank."""
        return PriorWages(own, True) if inputs.values.get(row) is None else PriorWages(_number(inputs, row), False)

    return of(152, first), of(153, salary - first)


def _savings(inputs: PlanInputs, working: bool, joint: bool, ages: tuple[int, int], wages: tuple[float, float],
             prior: tuple[PriorWages, PriorWages], cpi: float, limits: SavingLimits) -> tuple[OwnerSaving, OwnerSaving]:
    """Return the 401(k) saving of the primary and the spouse in a year. Two earners split the request as they split pay."""
    if not working:
        return OwnerSaving(0.0, 0.0), OwnerSaving(0.0, 0.0)
    asked = _number(inputs, 32) * cpi
    first = _first_share(inputs, joint, asked)
    return (_owner_saving(ages[0], wages[0], first, prior[0], limits),
            _owner_saving(ages[1], wages[1], asked - first, prior[1], limits))


def _employer_unmade(inputs: PlanInputs, working: bool, joint: bool, savings: tuple[OwnerSaving, OwnerSaving],
                     wages: tuple[float, float], cpi: float, limits: SavingLimits) -> tuple[float, float]:
    """Return what the employer is asked to add in a year but may not, for the primary and the spouse."""
    if not working:
        return 0.0, 0.0
    asked = _number(inputs, 33) * cpi
    first = _first_share(inputs, joint, asked)
    return _unmade(savings[0].saved, wages[0], first, limits), _unmade(savings[1].saved, wages[1], asked - first, limits)


def _hsa_saving(inputs: PlanInputs, row: _Row, pay_left: float, limits: SavingLimits) -> HsaSaving:
    """Return what is saved to the health savings account in a year, of the pay that 401(k) saving leaves (26 USC 223(b)).

    A survivor saves nothing to an account that came from the spouse. A blank coverage is an estimate: family while both live,
    self-only otherwise. An entered one is never changed. The owner is taken to be eligible in all months of each year before
    the one of Medicare age, and in none of that year.
    """
    asked = min(max(0, pay_left), _number(inputs, 34) * row.cpi) if row.working else 0
    owner_first, joint = _number(inputs, 121) == 1, row.household == 'Joint'
    age = row.age if owner_first else row.spouse_age
    until = MEDICARE_AGE if _number(inputs, 101) == 0 else _number(inputs, 104 if owner_first else 105)
    stopped = AFTER_OWNER_DEATH if not (owner_first or joint) else AT_MEDICARE_AGE if until != NEVER_ENROLLED and age >= until else ''
    assumed = not stopped and inputs.values.get(143) is None
    limit: float = 0
    if not stopped:
        family = joint if assumed else _number(inputs, 143) == 2
        limit = (limits.hsa_family if family else limits.hsa_self_only) + (limits.hsa_catch_up if age >= HSA_CATCH_UP_AGE else 0.0)
    saved = min(asked, limit)
    return HsaSaving(saved, max(asked - saved, 0.0), stopped, assumed)


def _year_cells(inputs: PlanInputs, row: _Row, limits: SavingLimits, exempt: EarningsExempt,
                prior: tuple[PriorWages, PriorWages]) -> Cells:
    """Compute one plan year's cells, each in its workbook formula's order. ``prior`` has the wages of the year before.

    The ``social_security`` cell is what the household receives: the benefits less what the earnings test withholds.
    """
    def entered(number: int) -> float:
        """Return an entered number by row."""
        return _number(inputs, number)

    working, survivor, joint = row.working, row.household == 'Survivor', row.household == 'Joint'
    wages = entered(12) * row.wage_index * compound(1 + entered(13), row.step) if working else 0
    primary = wages if row.filing == 'Single' or entered(11) == 1 else wages * entered(126)
    first, second = _savings(inputs, working, joint, (row.age, row.spouse_age), (primary, wages - primary), prior, row.cpi, limits)
    unmade = _employer_unmade(inputs, working, joint, (first, second), (primary, wages - primary), row.cpi, limits)
    # The household's saving is its request less what is above the limits, so it is the request bit for bit where no limit binds.
    deferral = min(max(0, wages), entered(32) * row.cpi) - (first.excess + second.excess) if working else 0
    hsa = _hsa_saving(inputs, row, wages - deferral, limits)
    fixed = entered(38) if row.year < entered(39) else entered(38) * entered(40) / 12 if row.year == entered(39) else 0
    spending = (max(0, entered(36 if working else 37) - entered(38)) * row.cpi + fixed) * (entered(56) if survivor else 1)
    care = _care(inputs, row.age, row.medical_index)
    yours, theirs = _benefits(inputs, row)
    held = _withheld(inputs, row, (yours, theirs), (primary, wages - primary), exempt)
    paid = received(yours, held[0]), received(theirs, held[1])
    timing = _timings(inputs, row, (yours, theirs), held)
    cells: Cells = {
        ('Projection', 'A'): row.step, ('Projection', 'B'): row.year, ('Projection', 'C'): row.age,
        ('Projection', 'D'): row.spouse_age, ('Projection', 'E'): row.phase, ('Projection', 'F'): row.filing,
        ('Projection', 'G'): row.cpi, ('Projection', 'H'): row.tax_index, ('Projection', 'I'): wages,
        ('Projection', 'J'): deferral,
        ('Projection', 'K'): hsa.saved,
        # The last bits of the split can put the two amounts above the entry.
        ('Projection', 'L'): max(entered(33) * row.cpi - (unmade[0] + unmade[1]), 0.0) if working else 0,
        ('Projection', 'N'): paid[0] + paid[1],
        ('Projection', 'O'): entered(52) * row.cpi if entered(87) <= row.age <= entered(88) else 0,
        ('Projection', 'AG'): entered(46) * row.cpi, ('Projection', 'AW'): spending,
        ('Projection', 'AX'): inputs.one_offs.get(row.year, 0) * row.cpi, ('Projection', 'AY'): care,
        ('Projection', 'BT'): primary, ('Projection', 'BU'): wages - primary,
        ('Projection', 'CH'): row.household,
        ('Projection', 'CI'): first.excess, ('Projection', 'CJ'): second.excess, ('Projection', 'CK'): hsa.excess,
        ('Projection', 'CL'): unmade[0], ('Projection', 'CM'): unmade[1],
        ('Projection', 'CN'): first.status, ('Projection', 'CO'): second.status, ('Projection', 'CP'): hsa.status,
        ('Projection', 'CQ'): row.benefit_indexes[0], ('Projection', 'CR'): row.benefit_indexes[1],
        ('Projection', 'CS'): yours, ('Projection', 'CT'): theirs, ('Projection', 'CY'): yours + theirs,
        ('Projection', 'CU'): held[0], ('Projection', 'CV'): held[1], ('Projection', 'CZ'): held[0] + held[1],
        ('Projection', 'CW'): paid[0], ('Projection', 'CX'): paid[1],
        ('Projection', 'DA'): timing[0], ('Projection', 'DB'): timing[1],
    }
    return cells | _health(inputs, row, care)


def _plan_years(inputs: PlanInputs, rows: Sequence[_Row]
                ) -> Iterator[tuple[_Row, SavingLimits, EarningsExempt, tuple[PriorWages, PriorWages], Cells]]:
    """Compute the cells of each plan year in order, with its limits, its exempt amounts and the wages of the year before.

    From the second plan year on those wages are the plan's own, shared between the two people as in that year.
    """
    prior = first_year_prior_wages(inputs)
    for row, limits, exempt in zip(rows, saving_limits(inputs, rows), earnings_exempt(inputs, rows), strict=True):
        cells = _year_cells(inputs, row, limits, exempt, prior)
        yield row, limits, exempt, prior, cells
        first, second = (PriorWages(_real(cells['Projection', column], f'Projection!{column}'), False) for column in ('BT', 'BU'))
        prior = first, second


def saved_rows(inputs: PlanInputs, inflation: Sequence[float] | None = None, *,
               end_age: int | None = None) -> tuple[Cells, tuple[Cells, ...]]:
    """Compute the annual cells the v1.7.0 engine read from a saved workbook: the opening row, then one row a year.

    Each row maps ``(sheet, column)`` to the cell's value at full precision. With the simple
    healthcare budget a retired year's ``Healthcare!P`` is the budget and care cost before any
    Medicare surcharge, and ``Healthcare!L`` is absent: the surcharge is a result, not a fact.
    """
    first, *rows = _calendar(inputs, inflation, end_age)
    start = _start_cells(rmd_start(inputs))
    return _opening_cells(inputs, first) | start, tuple(cells | start for *_, cells in _plan_years(inputs, rows))


def entry_rows(inputs: PlanInputs) -> tuple[Cells, ...]:
    """Compute the annual cells that follow from the entries, one row for each plan year, without the start age of withdrawals.

    The reader of a saved workbook uses it, so a figure that cannot be used is refused as an error of the workbook.
    """
    try:
        _, *rows = _calendar(inputs, None, None)
        return tuple(cells for *_, cells in _plan_years(inputs, rows))
    except ValueError as error:
        raise ScenarioError(str(error)) from error


def _opening_facts(inputs: PlanInputs, cells: Cells) -> OpeningFacts:
    """Build the opening position from the opening row, as the v1.7.0 engine did."""
    def cell(sheet: str, column: str) -> float:
        """Return a numeric opening cell."""
        return _real(cells[sheet, column], f'{sheet}!{column}')

    def pair(first: str, second: str) -> tuple[float, float]:
        """Return two ``Roth_Access`` cells."""
        return cell('Roth_Access', first), cell('Roth_Access', second)

    lookback = _number(inputs, HISTORY[0].magi), _number(inputs, HISTORY[1].magi)
    return OpeningFacts(
        int(cell('Projection', 'B')), cell('Projection', 'BC'), cell('Projection', 'BD'),
        cell('Projection', 'BE'), cell('Projection', 'BG'), (*pair('AI', 'AJ'), *pair('AK', 'AL')),
        pair('AC', 'AD'), pair('AE', 'AF'), pair('AG', 'AH'),
        (int(cell('Roth_Access', 'N')), int(cell('Roth_Access', 'O'))),
        cell('Projection', 'BW'), cell('Projection', 'BY'), lookback, 0.0)


def _year_facts(inputs: PlanInputs, cells: Cells, rates: Mapping[int, float], tax: Mapping[str, Cell],
                medical_index: float, dating_rate: float, start_age: int, divisors: Sequence[float],
                saving: SavingLimits, exempt: EarningsExempt, prior: tuple[PriorWages, PriorWages]) -> YearFacts:
    """Build one year's facts from its cells, with the arithmetic of the v1.7.0 engine's period.

    From ``start_age`` on, the year's ``rmd_divisor`` is the one of the owner's age; before it, 0. ``saving`` holds the
    limits on what each person saves, ``exempt`` the amounts of the earnings test and ``prior`` their wages of the year before.
    """
    def p(column: str) -> float:
        """Return a numeric ``Projection`` cell."""
        return _real(cells['Projection', column], f'Projection!{column}')

    def h(column: str) -> float:
        """Return a numeric ``Healthcare`` cell."""
        return _real(cells['Healthcare', column], f'Healthcare!{column}')

    def entered(row: int) -> float:
        """Return an entered number by row."""
        return _number(inputs, row)

    def tested_as_single(covered: bool) -> bool:
        """Say whether the return two years back, whose income the year's surcharge tests, is a Single one."""
        # A workbook without the dated return history has the status its own formula gave.
        return (projected_return_status(i, step) if HISTORY[0].status in i
                else older_return_status(i, step, covered=covered)) == 'Single'

    i = inputs.values
    step, year, age, spouse_age = int(p('A')), int(p('B')), int(p('C')), int(p('D'))
    owner = _owner(inputs) - 1
    owner_age = (age, spouse_age)[owner]
    working, filing_status = cells['Projection', 'E'] == 'Working', str(cells['Projection', 'F'])
    single_filer = filing_status == 'Single'
    primary_only = i.get(PROFILE_ROW) == 'Single'
    survivor = not primary_only and step > 0 and age > entered(54)
    has_spouse = not (primary_only or survivor)
    retired = int(not working)
    baseline = (rates[17 + retired], rates[19 + retired], rates[21 + retired], rates[134 + retired])
    fixed = entered(38) * (1 if year < entered(39) else entered(40) / 12 if year == entered(39) else 0)
    fixed *= entered(56) if survivor else 1
    wages, deferral, hsa_contribution, match = (p(c) for c in ('I', 'J', 'K', 'L'))
    ss, other, exempt_interest = (p(c) for c in ('N', 'O', 'AG'))
    cash_income = wages - deferral - hsa_contribution + ss + other * entered(86) + exempt_interest * entered(89)
    # When a spouse who owned the health savings account dies, it is the survivor's from the next year (26 USC 223(f)(8)(A)).
    spouse_owns_hsa = entered(121) == 2 and has_spouse
    hsa_owner_age = spouse_age if spouse_owns_hsa else age
    surcharge_qualifies = not working and hsa_owner_age >= 65
    qualified: float = 0
    if entered(101) == 1:
        medicare_count = int(h('W') + h('X'))
        medical = _total(h(c) for c in 'FGHIJK')
        if not working:
            qualified = h('H') + h('I') + h('AH')
            qualified += h('F') if cells['Healthcare', 'D'] == 'COBRA' else 0
            qualified += h('G') if cells['Healthcare', 'E'] == 'COBRA' else 0
            if surcharge_qualifies:
                qualified += (h('W') * entered(108) + h('X') * entered(109)) * medical_index
        legacy_irmaa_count = 0
    else:
        medicare_count = 0
        # With yearly budgets everyone alive has Medicare from 65 on in a retired year.
        legacy_irmaa_count = retired * (int(age >= MEDICARE_AGE) + int(has_spouse and spouse_age >= MEDICARE_AGE))
        medical = p('AY') if working else h('P')
        # The order of the terms is that of the budget and care cost, so with every share at 100% the two are the same number.
        qualified = h('AG') + h('AH')
    irmaa_single = tested_as_single(medicare_count + legacy_irmaa_count > 0)
    divisor = divisors[min(owner_age, OLDEST_START) - YOUNGEST_START] if owner_age >= start_age else 0
    sepp_owner_age = int(entered(8 + owner)) + max(1, int(entered(10)) - int(entered(8)))
    sepp = entered(68) == 1 and not working and sepp_owner_age < 60 and owner_age < max(60, sepp_owner_age + 5)
    limits = annual_limits(tax, year, p('H'), dating_rate, single_filer)
    roth_phaseout: tuple[float, float] | None = None
    if limits is None:
        limit, catchup = (_law(inputs, c) * p('G') for c in ('B61', 'B62'))
    else:
        limit, catchup, low, high = limits
        roth_phaseout = (low, high)
    first, second = _savings(inputs, working, not single_filer, (age, spouse_age), (p('BT'), p('BU')), prior, p('G'), saving)
    core = p('AW')
    flexible = max(0, core - fixed)
    return YearFacts(
        year=year, step=step, household=str(cells['Projection', 'CH']), age=age, spouse_age=spouse_age,
        owner_age=owner_age, working=working, filing_status=filing_status, survivor=survivor, has_spouse=has_spouse,
        cpi=p('G'), tax_index=p('H'), medical_index=medical_index, baseline=baseline, wages=wages,
        primary_wages=p('BT'), spouse_wages=p('BU'), deferral=deferral, hsa_contribution=hsa_contribution,
        match=match, social_security=ss, other_income=other, exempt=exempt_interest, cash_income=cash_income,
        core_spending=core, fixed_spending=core - flexible, flexible_base=flexible, one_off=p('AX'),
        medical=medical, qualified_medical=qualified, long_term_care=h('K'), medicare_count=medicare_count,
        surcharge_qualifies=surcharge_qualifies, legacy_irmaa_count=legacy_irmaa_count, irmaa_single=irmaa_single,
        aca=(h('M'), h('N'), h('O')), roth_target=entered(35) * p('G') if working else 0,
        savings_capacity=(limit + (catchup if age >= 50 else 0),
                          limit + (catchup if spouse_age >= 50 else 0) if has_spouse else 0),
        roth_phaseout=roth_phaseout, savings_share=entered(91) if has_spouse else 1, rmd_divisor=divisor,
        sepp_window=sepp, dating_rate=dating_rate, deferral_by_owner=(first.saved, second.saved),
        primary_hsa_contribution=0.0 if spouse_owns_hsa else hsa_contribution,
        benefit_by_owner=(p('CW'), p('CX')), contribution_limits=saving, earnings_test_exempt=exempt)


def _check_returns(inputs: PlanInputs, years: Sequence[YearFacts]) -> None:
    """Refuse a plan with someone on Medicare in its first two years when the return that year tests has no income or status.

    The income is never estimated and never read as 0. A 0 that a person entered is an income of 0.
    """
    for entry, year in zip(HISTORY, years, strict=False):
        filed = inputs.values.get(entry.status) if HISTORY[0].status in inputs.values else 'MFJ'
        if record_error(inputs.values.get(entry.magi), filed, year.year, year.year,
                        year.medicare_count + year.legacy_irmaa_count):
            raise ValueError(f'Someone has Medicare in plan year {entry.year_offset + 2}. Enter the income and the filing status of '
                             f'the {entry.name} (Inputs rows {entry.magi} and {entry.status}).')


def plan_facts(inputs: PlanInputs, inflation: Sequence[float] | None = None, *,
               end_age: int | None = None) -> PlanFacts:
    """Compute every year's facts at full precision; pure, so equal arguments give equal results.

    ``inflation`` is one rate a plan year; ``None`` means the entered rate in every year, and
    a path of the entered rate gives the same facts bit for bit. ``end_age`` replaces the
    entered last age (the longevity stresses), and the shared years do not change with it.
    """
    first, *rows = _calendar(inputs, inflation, end_age)
    rates = input_rows(inputs)
    tax = law_cells(inputs)
    base = assumptions(inputs)
    start_age, divisors = rmd_start(inputs).age, rmd_divisors(inputs)
    years = tuple(_year_facts(inputs, cells, rates, tax, row.medical_index, row.dating_rate, start_age, divisors, limits,
                              exempt, prior)
                  for row, limits, exempt, prior, cells in _plan_years(inputs, rows))
    _check_returns(inputs, years)
    return PlanFacts(
        Assumptions(base.returns_working, base.returns_retired, base.yields_working, base.yields_retired,
                    base.state_exempt_yields, len(rows)),
        _opening_facts(inputs, _opening_cells(inputs, first)), years)
