"""Hold the Roth conversion comparison (P-6) to its states and invariants.

States: the active plan's run; the selected year (age 0 is the first retirement year); the
opening, the funding question the active plan asked in that year; each candidate, the opening
with only the requested conversion and its allowance replaced, solved alone with the conversion
policy (``exact=True``, no retry); a row's status: Funded, Request not fully funded, Cash
shortfall or Check funding calculation.

Invariants (design CP2 part 3, I9, as written into the P-6 pull request):

- I9a every candidate starts from the active plan's opening of the year (equal digest), and the
  opening's digest is the same after every candidate;
- I9b results are equal by hex run forward, reversed, shuffled and each alone;
- I9c a custom request on the grid equals that grid row by hex;
- I9d a reduced conversion never meets the request;
- I9e each candidate is one pass with the conversion policy;
- I9f where the active plan asked the same request with the same allowance and did not retry,
  the comparison reproduces the active plan's year by hex;
- the grid is the v1.7 grid (``tools/targeting.py``): 0, then ``ROUND(k * L / 50, 2)``;
- P-6c: ``active_summary(opening)`` is the active plan's column B24:B29, equal by hex to the audit
  row, read from the opening alone (so it is shown when the custom request is refused or above the
  cap), and ``_summary``'s column 2.

It also counts and names what the walk moves in the comparison against the workbook's request
rule (the cent search, test side only), and records the cost of a comparison against its 0.5 s
provisional budget (record only). All data is fictional.
"""

from __future__ import annotations

import copy
import random
import statistics
import time
from decimal import ROUND_DOWN, ROUND_HALF_UP, Decimal
from fractions import Fraction
from math import inf, nextafter
from collections import Counter
from collections.abc import Callable
from dataclasses import fields, replace
from functools import cache
from typing import Any, cast
from unittest import TestCase, mock

import funding_s3
import python_baseline
import python_baseline_model
from risk_engine import conversion
from risk_engine.annual import AnnualModel
from risk_engine.funding import solve_funding
from risk_engine.money_cap import MONEY_CAP, InputAboveCap
from risk_engine.conversion import (
    Comparison, ConversionRequestRefused, ConversionYearRefused, Opening, Row, compare, excel_round, grid_requests,
    opening_of, upper_bound,
)

SEEN: Counter[str] = Counter()
# ROUND(x, 2) as LibreOffice Calc gave it (r7/p6-council/check.xlsx, 2026-12-18): k * L / 50 for
# (L, k) = (142,500.05, 45), (84,644.15, 45), (138,181.05, 15); the 17-digit form would give .04, .73, .31.
CALC_ROUNDS = {128250.04499999998: 128250.05, 76179.73499999999: 76179.74, 41454.314999999995: 41454.32}
# x-ks-joint-survivor-health's grid rows 26 to 50 on L = 176,075 (Calc's ROUNDDOWN); the 17-digit
# rule gave L = 176,074.99 and each of these one cent lower.
KS_MOVED = {
    26: 91559.00, 27: 95080.50, 28: 98602.00, 29: 102123.50, 30: 105645.00, 31: 109166.50, 32: 112688.00,
    33: 116209.50, 34: 119731.00, 35: 123252.50, 36: 126774.00, 37: 130295.50, 38: 133817.00, 39: 137338.50,
    40: 140860.00, 41: 144381.50, 42: 147903.00, 43: 151424.50, 44: 154946.00, 45: 158467.50, 46: 161989.00,
    47: 165510.50, 48: 169032.00, 49: 172553.50, 50: 176075.00,
}
BUDGET = 0.5  # seconds per comparison, provisional and record only (lead ruling, K-8)
# B37 probes where L / 50 and L * (1 / 50) differ in the last bit (P-6b review): the first cent values
# from $0.50 and three of the households' default-year L.
SPACING_PROBES = (0.52, 0.61, 0.66, 760.0, 46965.0, 69458.73)
# K-8 design's large-L probe: ROUND(k * L / 50, 2) and ROUND(k * (L / 50), 2) differ in one of the 50 rows.
LARGE_L = 883029411562.02
LARGE_LIMIT = 1e12


def tearDownModule() -> None:
    """Print what the module measured, so every figure in the pull request is printed by a test."""
    if SEEN:
        print('\ntest_risk_conversion_grid: ' + '; '.join(f'{key} {value:,}' for key, value in sorted(SEEN.items())))


def hexes(value: Any) -> Any:
    """Return a value with every float spelled as its hex, for comparisons by hex."""
    if isinstance(value, float):
        return value.hex()
    if isinstance(value, tuple):
        return tuple(hexes(item) for item in value)
    if isinstance(value, Row):
        return tuple((item.name, hexes(getattr(value, item.name))) for item in fields(Row) if item.compare)
    return value


@cache
def household(name: str) -> AnnualModel:
    """Build one recorded household's base-plan model from its inputs as stored, which the pinned counts were made on."""
    return python_baseline_model.model(python_baseline.read(name), as_recorded=True)


@cache
def default_opening(name: str) -> Opening:
    """Return a recorded household's opening at its first retirement year."""
    return opening_of(household(name))


def names() -> tuple[str, ...]:
    """Return the 52 recorded households."""
    return tuple(item.name for item in python_baseline.households())


def convertible() -> tuple[str, ...]:
    """Return the households whose default year has a grid past the $0 row."""
    return tuple(name for name in names() if len(grid_requests(upper_bound(default_opening(name)))) > 1)


@cache
def audited_run(name: str) -> dict[int, Any]:
    """Return a recorded household's own audited run, by age: (year, audit row, previous audit row)."""
    model = household(name)
    run = model.run(model.baseline_returns, audit=True)
    before: Any = None
    rows = {}
    for row in run.years:
        rows[row.age] = (row.year, row.audit, before)
        before = row.audit
    return rows


def opening_problems(model: AnnualModel, opening: Opening, age: int) -> list[str]:
    """Return every way an opening differs from the audit row of the age asked, by Income_Targeting cell; empty when none.

    B8 year, B9 age, B10 opening traditional (Projection BE of the year before, when the run has
    one), B11 forced distributions (Projection T), B12 cash income (Cash_Flow AB), B13 required
    spending (Cash_Flow D), B14 tax payable (Cash_Flow F), B15 HSA payment (Cash_Flow E), B16 and
    B17 the active plan's conversion and tax (Projection AA, AV), B32 gross healthcare (Healthcare P).
    """
    name = next(item for item in names() if household(item) is model)
    year, audit, before = audited_run(name)[age]
    projection, cash_flow = audit['Projection'], audit['Cash_Flow']
    pairs = {
        'B8 year': (opening.year, year), 'B9 age': (opening.age, age),
        'B11 forced distributions': (opening.cash.mandatory, projection['T']),
        'B12 cash income': (opening.cash.cash_income, cash_flow['AB']),
        'B13 required spending': (opening.cash.required_spending, cash_flow['D']),
        'B14 tax payable': (opening.cash.opening_tax_payable, cash_flow['F']),
        'B15 HSA payment': (opening.cash.hsa_paid, cash_flow['E']),
        'B16 active conversion': (opening.active.conversion, projection['AA']),
        'B17 active tax': (float(opening.active.total_tax), projection['AV']),
        'B32 gross healthcare': (opening.gross_healthcare, audit['Healthcare']['P']),
    }
    if before is not None:
        pairs['B10 opening traditional'] = (opening.cash.opening_traditional, before['Projection']['BE'])
    return [f'{cell}: {mine!r} against {audited!r}' for cell, (mine, audited) in pairs.items() if mine != audited]


@cache
def default_comparison(name: str) -> Comparison:
    """Return a recorded household's default-year comparison with no custom request."""
    return compare(default_opening(name))


def column_problems(comparison: Comparison) -> list[str]:
    """Return every Conversion Detail value (columns B, D to S and V) that differs from its own formula; empty when none.

    Each value is recomputed by the workbook's formula from a direct ``solve_funding`` of the same
    request (the plain solver, not the counted one the module calls): B = AA, D = AK, E = AK + AG +
    MAX(0, N - AI), F = E / poverty line, G = AI, H = V, I = W, J = Y, K = credit, L = gross
    healthcare - K when Funded, M = AN + AO, N = AQ (AMT), O = AP (NIIT), P = AT, Q = AV, R =
    MAX(0, -margin), S = Q + L when Funded, V = MAX(0, opening traditional - I - B).
    """
    opening = comparison.opening
    problems = []
    for row in comparison.rows:
        if row.status == 'Check funding calculation':
            continue
        result = solve_funding(opening.year_tax, opening.income, conversion.candidate_inputs(opening, row.requested),
                               exact=True)
        tax = result.tax
        magi = tax.agi + opening.income.tax_exempt_interest + max(0.0, opening.income.social_security - tax.taxable_ss)
        funded = row.status == 'Funded'
        net = opening.gross_healthcare - result.premium_credit
        expected = {
            'B modeled': result.conversion, 'D agi': tax.agi, 'G taxable_ss': tax.taxable_ss,
            'H taxable_draw': result.taxable_draw, 'I traditional_draw': result.traditional_draw,
            'J roth_draw': result.roth_draw, 'K premium_credit': result.premium_credit,
            'L net_healthcare': net if funded else None,
            'M federal_regular': tax.federal_ordinary + tax.federal_gains, 'N amt': tax.amt, 'O niit': tax.niit,
            'P state_tax': tax.state_income_tax, 'Q current_tax': float(result.total_tax),
            'R shortfall': max(0.0, -float(result.margin)),
            'S tax_and_net_healthcare': float(result.total_tax) + net if funded else None,
            'V traditional_left': max(0.0, opening.cash.opening_traditional - result.traditional_draw
                                      - result.conversion),
        }
        for column, value in expected.items():
            if getattr(row, column.split(' ')[1]) != value:
                problems.append(f'{row.requested:,.2f} {column}: {getattr(row, column.split(" ")[1])!r} against {value!r}')
        if abs(row.aca_magi - magi) > 1e-9 * max(1.0, abs(magi)):
            problems.append(f'{row.requested:,.2f} E aca_magi: {row.aca_magi!r} against {magi!r}')
        fpl = opening.cash.aca_fpl
        ratio = row.aca_magi / fpl if fpl > 0 else None
        if row.poverty_ratio != ratio:
            problems.append(f'{row.requested:,.2f} F poverty_ratio: {row.poverty_ratio!r} against {ratio!r}')
    return problems


def summary_problems(comparison: Comparison, audit: Any) -> list[str]:
    """Return every Income_Targeting row 24 to 29 that differs from its formula; empty when none.

    Column B is the active plan's audit row (Projection AA, AV, Z and V + W + Y; Healthcare R and
    AV + MAX(0, P - R)); column C is the custom row (Q + gross healthcare - K for row 27); column
    D is C - B only when both are Funded, and blank otherwise.
    """
    projection, health = audit['Projection'], audit['Healthcare']
    custom = comparison.custom
    shown = custom.status not in ('Check funding calculation',)
    active = (projection['AA'], projection['AV'], health['R'], projection['AV'] + max(0.0, health['P'] - health['R']),
              projection['Z'], projection['V'] + projection['W'] + projection['Y'])
    asked = (custom.modeled, custom.current_tax, custom.premium_credit,
             custom.current_tax + comparison.opening.gross_healthcare - custom.premium_credit if shown else None,
             custom.shortfall, custom.taxable_draw + custom.traditional_draw + custom.roth_draw if shown else None)
    both = comparison.opening.active.status == 'Funded' and custom.status == 'Funded'
    problems = []
    for number, (line, now, requested) in enumerate(zip(comparison.summary, active, asked), start=24):
        change = requested - now if both else None
        if line[1:] != (now, requested, change):
            problems.append(f'row {number} {line[0]}: {line[1:]!r} against {(now, requested, change)!r}')
    return problems


def check(comparison: Comparison) -> list[str]:
    """Return every broken I9 invariant of one comparison, by name; empty when it holds."""
    problems = []
    opening = comparison.opening
    for row in (comparison.custom, *comparison.rows):
        if row.opening_digest != opening.digest:
            problems.append(f'I9a: the {row.requested} candidate started from another opening')
        if row.status == 'Funded' and abs(row.modeled - row.requested) > 0.005:
            problems.append(f'I9d: {row.requested} counted a reduced conversion of {row.modeled} as met')
        if row.status != 'Check funding calculation' and row.passes != 1:
            problems.append(f'I9e: the {row.requested} candidate ran {row.passes} passes')
    if comparison.opening_digest_after != opening.digest:
        problems.append('I9a: the opening changed while the candidates ran')
    return problems


def spacing_problems() -> list[str]:
    """Return each B37 probe where ``conversion.spacing`` is not ``L / 50`` by hex (one IEEE division)."""
    return [f'spacing({value!r})' for value in SPACING_PROBES
            if conversion.spacing(value).hex() != (value / conversion.GRID_STEPS).hex()]


def large_grid_problems() -> list[str]:
    """Return each row of the large-L grid that is not ``ROUND(k * L / 50, 2)`` (a multiply then a divide) by hex."""
    expected = (0, *(excel_round(step * LARGE_L / 50) for step in range(1, 51)))
    requests = conversion.grid_requests(LARGE_L, display_limit=LARGE_LIMIT)
    if len(requests) != len(expected):
        return [f'{len(requests)} requests']
    return [f'row {k}' for k, (got, want) in enumerate(zip(requests, expected))
            if float(got).hex() != float(want).hex()]


def tie_problems() -> list[str]:
    """Return each signed-zero case of B35 where ``largest_shown`` breaks ``min``'s tie rule (the first argument wins)."""
    cases = {(0.0, -0.0): 0.0, (-0.0, 0.0): -0.0, (1000.0, -0.0): -0.0, (-0.0, -0.0): -0.0, (0.0, 0.0): 0.0}
    return [f'largest_shown{pair!r}' for pair, want in cases.items()
            if conversion.largest_shown(*pair).hex() != want.hex()]


def default_limit_problems() -> list[str]:
    """Return a problem if ``largest_shown``'s default display limit is not B36's $250,000."""
    return [] if conversion.largest_shown(300000.0) == 250000.0 else ['default display limit']


class GridTests(TestCase):
    """The v1.7 grid, by hand: Income_Targeting B34, B35 and Conversion Detail column A."""

    def test_excel_rounding_takes_fifteen_digits_half_away_from_zero(self) -> None:
        """ROUND(2.675, 2) is 2.68 in the sheet, where Python's round gives 2.67; ROUNDDOWN cuts; both on 15 digits."""
        self.assertEqual(excel_round(2.675), 2.68)
        self.assertEqual(excel_round(1.005), 1.01)
        self.assertEqual(excel_round(0.125), 0.13)
        self.assertEqual(excel_round(12345.674999), 12345.67)
        self.assertEqual(excel_round(2.679, down=True), 2.67)
        self.assertEqual(excel_round(0.0), 0.0)
        self.assertEqual(grid_requests(133.75)[1], 2.68)  # 133.75 / 50 is the double just below 2.675
        # Measured in LibreOffice Calc (r7/p6-council/check.xlsx): each double sits just below a tie whose
        # shortest form keeps 17 digits; Calc rounds the 15-digit form, up.
        for value, cents in CALC_ROUNDS.items():
            self.assertEqual(excel_round(value), cents, repr(value))
        self.assertEqual(excel_round(176074.99999999997, down=True), 176075.0)  # ROUNDDOWN, measured in Calc

    def test_the_grid_of_x_ks_joint_survivor_health(self) -> None:
        """Its bound 176,074.99999999997 gives L = 176,075 in Calc, so 25 requests end in .00 or .50, not .99 or .49."""
        opening = default_opening('x-ks-joint-survivor-health')
        self.assertEqual(upper_bound(opening), 176074.99999999997)
        requests = grid_requests(upper_bound(opening))
        self.assertEqual(requests[-1], 176075.0)
        self.assertEqual({k: requests[k] for k in KS_MOVED}, KS_MOVED)

    def test_grid_of_fifty_steps_rounds_each_request_to_the_cent(self) -> None:
        """L = 12,345.67 gives 51 requests: 0, then ROUND(k * L / 50, 2), the last equal to L."""
        requests = grid_requests(12345.67)
        self.assertEqual(len(requests), 51)
        self.assertEqual(requests[0], 0)
        self.assertEqual(requests[1], 246.91)   # 246.9134
        self.assertEqual(requests[25], 6172.84)  # 6172.835, a tie, rounds up
        self.assertEqual(requests[-1], 12345.67)
        self.assertEqual(list(requests), sorted(requests))

    def test_small_and_empty_ranges(self) -> None:
        """L = 0 gives the $0 row alone; L < 0.50 gives 0 and L; L = 0.50 gives the full grid."""
        self.assertEqual(grid_requests(0.0), (0,))
        self.assertEqual(grid_requests(0.49), (0, 0.49))
        self.assertEqual(grid_requests(0.004), (0,))  # ROUNDDOWN(0.004, 2) is 0
        self.assertEqual(len(grid_requests(0.5)), 51)

    def test_display_limit_bounds_the_grid_and_is_rounded_down(self) -> None:
        """L = ROUNDDOWN(MIN(U, display limit), 2); the default display limit is $250,000."""
        self.assertEqual(grid_requests(300000.0)[-1], 250000)
        self.assertEqual(grid_requests(300000.0, display_limit=1000.009)[-1], 1000.0)
        self.assertEqual(grid_requests(999.999)[-1], 999.99)
        for limit in (-1.0, float('nan'), float('inf')):
            with self.assertRaises(ConversionRequestRefused):
                grid_requests(1000.0, display_limit=limit)

    def test_upper_bound_follows_sepp_order_and_forced_distribution(self) -> None:
        """U = 0 under SEPP; else max(0, min(T - M, H if order 2 else T))."""
        opening = default_opening(convertible()[0])
        cash = opening.cash
        bounded = replace(opening, cash=replace(cash, opening_traditional=10000.0, mandatory=2500.0, headroom=4000.0,
                                                order=1))
        self.assertEqual(upper_bound(bounded), 7500.0)
        self.assertEqual(upper_bound(replace(bounded, cash=replace(bounded.cash, order=2))), 4000.0)
        self.assertEqual(upper_bound(replace(bounded, cash=replace(bounded.cash, order=2, headroom=9000.0))), 7500.0)
        self.assertEqual(upper_bound(replace(bounded, sepp=1.0)), 0)
        self.assertEqual(upper_bound(replace(bounded, cash=replace(bounded.cash, mandatory=10000.0))), 0)


class SelectionTests(TestCase):
    """The selected year and the request are refused by name, as the sheet blanks them."""

    def test_age_zero_is_the_first_retirement_year(self) -> None:
        """Age 0 selects max(opening age + 1, retirement age)."""
        for name in ('tx-single', 'audit-age-65', 'x-tx-single-late-open'):
            model = household(name)
            first = max(model.opening_age + 1, model.retirement_age)
            self.assertEqual(default_opening(name).age, first, name)
            self.assertEqual(opening_of(model, age=first).digest, default_opening(name).digest, name)

    def test_taking_the_question_changes_no_run(self) -> None:
        """The question is taken on a copy: the model's own run is equal by value before and after, and to the copy's run."""
        model = household('x-tx-single-aca')
        before = model.run(model.baseline_returns, audit=True)
        run, *_ = model.asked_in(default_opening('x-tx-single-aca').year, model.baseline_returns)
        self.assertIsNone(model._asked_year)
        self.assertEqual(run, before)
        self.assertEqual(model.run(model.baseline_returns, audit=True), before)
        with self.assertRaises(ValueError):
            model.asked_in(1900, model.baseline_returns)

    def test_ages_outside_the_window_are_refused(self) -> None:
        """An age before the first retirement year, after the last age, not whole, not finite or a truth value is refused."""
        model = household('tx-single')
        first = max(model.opening_age + 1, model.retirement_age)
        for age in (first - 1, model.ages[-1] + 1, first + 0.5, -1, inf, -inf, float('nan'), True, '65'):
            with self.assertRaises(ConversionYearRefused, msg=repr(age)):
                opening_of(model, age=age)  # type: ignore[arg-type]

    def test_requests_must_be_nonnegative_finite_amounts(self) -> None:
        """A negative, NaN, infinite or truth-value custom request is refused with the sheet's own words."""
        opening = default_opening(convertible()[0])
        for request in (-0.01, float('nan'), float('inf'), True):
            with self.assertRaises(ConversionRequestRefused) as refused:
                compare(opening, custom=request)
            self.assertIn('Enter a nonnegative amount', str(refused.exception))

    def test_requests_and_display_limits_above_the_money_cap_are_refused(self) -> None:
        """B21 and B36 are typed money inputs: above $1e12 each is InputAboveCap (owner ruling, round 3, item 2)."""
        opening = default_opening('x-tx-single-aca')
        for amount in (nextafter(MONEY_CAP, inf), 2e12, 1e300):
            with self.assertRaises(InputAboveCap, msg=amount) as refused:
                conversion.candidate(opening, amount)
            self.assertIn('Income_Targeting!B21', str(refused.exception))
            with self.assertRaises(InputAboveCap, msg=amount) as refused:
                grid_requests(1000.0, display_limit=amount)
            self.assertIn('Income_Targeting!B36', str(refused.exception))
        self.assertEqual(conversion.candidate(opening, MONEY_CAP).requested, MONEY_CAP)  # exactly the cap is admitted
        self.assertEqual(grid_requests(1000.0, display_limit=MONEY_CAP)[-1], 1000.0)

    def test_the_opening_is_the_selected_years_own_question(self) -> None:
        """The opening's age, year and question facts are those of the audit row for the age asked (Income_Targeting B8 to B17).

        The audit row comes from a separate run of the plan, found by its own age, so a wrong period or a
        question taken from another year is red here.
        """
        checked = 0
        for name in names():
            model = household(name)
            first = max(model.opening_age + 1, model.retirement_age)
            for age in sorted({first, min(first + 3, model.ages[-1])}):
                self.assertEqual(opening_problems(model, opening_of(model, age=age), age), [], (name, age))
                checked += 1
        SEEN['openings checked against the audit row'] = checked

    def test_owned_brokerage_plans_are_refused_by_name(self) -> None:
        """An owned-brokerage plan (or the Missouri preview) has no comparison; it is refused, not priced."""
        model = copy.copy(household('tx-single'))
        model.scenario = replace(model.scenario, brokerage_ownership=object())
        with self.assertRaises(ConversionYearRefused) as refused:
            opening_of(model)
        self.assertIn('owned brokerage', str(refused.exception))


class SelectionAndSetupTests(TestCase):
    """P-6b (K-8 design Q11): B5 is refused as ISNUMBER refuses it, and B35 and B37 are public functions.

    v1.7's B6 refuses a B5 that is not a number (``ISNUMBER``: blank, TRUE, FALSE and text) before it
    reads B5 = 0 as the first retirement year; B35 is ``ROUNDDOWN(MIN(B34, B36), 2)`` and B37 is
    ``IF(B35 < 0.50, B35, B35 / 50)`` (``tools/targeting.py``).
    """

    def test_b5_that_is_not_a_number_selects_no_year(self) -> None:
        """FALSE, TRUE, blank and text are refused, FALSE among them although ``False == 0`` holds in Python.

        ``Decimal('0')`` and ``Fraction(0)`` are no cell value either and also equal 0, so they are
        refused by the same check. 0, 0.0 and -0.0 still select the first retirement year.
        """
        model = household('tx-single')
        first = max(model.opening_age + 1, model.retirement_age)
        refused: tuple[Any, ...] = (False, True, None, '', '0', '60', Decimal('0'), Fraction(0))
        for age in refused:
            with self.assertRaises(ConversionYearRefused, msg=repr(age)) as caught:
                opening_of(model, age=cast(Any, age))
            self.assertIn(f'Choose a retirement age from {first}', str(caught.exception))
        for age in (0, 0.0, -0.0):
            self.assertEqual(opening_of(model, age=age).age, first, repr(age))
        SEEN['B5 values refused as not a number'] = len(refused)
        # On every recorded household: each value is refused, and the ones equal to 0 (FALSE, Decimal('0'),
        # Fraction(0)) are the outcomes P-6b moves, from the first retirement year to refused.
        moved = 0
        for name in names():
            for age in refused:
                with self.assertRaises(ConversionYearRefused, msg=(name, age)):
                    opening_of(household(name), age=cast(Any, age))
                moved += age == 0
        SEEN['B5 refusals on the households'] = len(names()) * len(refused)
        SEEN['B5 refusals on the households that P-6 read as 0'] = moved

    def test_largest_shown_is_b35(self) -> None:
        """L = ROUNDDOWN(MIN(bound, display limit), 2) on 15 digits; a refused limit is refused before the cap."""
        largest = conversion.largest_shown
        self.assertEqual(largest(300000.0, 250000.0), 250000.0)
        self.assertEqual(largest(300000.0, 1000.009), 1000.0)
        self.assertEqual(largest(999.999, conversion.DISPLAY_LIMIT), 999.99)
        self.assertEqual(largest(999.999), 999.99)
        self.assertEqual(default_limit_problems(), [])  # the default display limit is B36's $250,000
        self.assertEqual(largest(176074.99999999997, 250000.0), 176075.0)  # Calc's ROUNDDOWN on 15 digits
        self.assertEqual(largest(0.004, 250000.0), 0.0)
        self.assertEqual(largest(1000.0, -0.0).hex(), (-0.0).hex())  # the transport keeps -0 (K-8 design 2.2)
        # min keeps its first argument on a tie: a +0.0 bound (a SEPP year) with a -0.0 limit gives +0.0.
        self.assertEqual(tie_problems(), [])
        self.assertEqual(largest(0.0, -0.0).hex(), (0.0).hex())
        self.assertEqual(conversion.spacing(largest(0.0, -0.0)).hex(), (0.0).hex())
        self.assertEqual(conversion.spacing(largest(1000.0, -0.0)).hex(), (-0.0).hex())
        limits: tuple[Any, ...] = (-1.0, -2e12, float('nan'), inf, -inf, True, False, None, '100')
        for limit in limits:
            with self.assertRaises(ConversionRequestRefused, msg=repr(limit)):
                largest(1000.0, cast(Any, limit))
        with self.assertRaises(InputAboveCap) as above:
            largest(1000.0, nextafter(MONEY_CAP, inf))
        self.assertIn('Income_Targeting!B36', str(above.exception))
        self.assertEqual(largest(1000.0, MONEY_CAP), 1000.0)

    def test_spacing_is_b37(self) -> None:
        """The spacing is L below $0.50 and L / 50 otherwise, unrounded (display only)."""
        spacing = conversion.spacing
        self.assertEqual(spacing(0.0), 0.0)
        self.assertEqual(spacing(-0.0).hex(), (-0.0).hex())
        self.assertEqual(spacing(0.49), 0.49)
        self.assertEqual(spacing(0.5), 0.01)
        self.assertEqual(spacing(12345.67).hex(), (12345.67 / 50).hex())
        # Where L / 50 and L * (1 / 50) differ in the last bit, B37 is the division (K-8 compares B37 by hex).
        self.assertEqual(spacing_problems(), [])
        self.assertTrue(all((value / 50).hex() != (value * (1 / 50)).hex() for value in SPACING_PROBES))
        self.assertEqual(spacing(250000.0), 5000.0)
        self.assertEqual(spacing(176075.0), 3521.5)

    def test_the_setup_functions_agree_with_the_grid(self) -> None:
        """On every recorded household's default year and the hand cases, the grid ends at L and starts at the spacing.

        L = 0 gives the $0 row alone; L < 0.50 gives 0 and L, the spacing; otherwise 51 requests whose
        last is L and whose first step is ROUND(spacing, 2) (1 * L / 50 is L / 50 exactly).
        """
        cases = [(upper_bound(default_opening(name)), conversion.DISPLAY_LIMIT) for name in names()]
        cases += [(133.75, 250000.0), (12345.67, 250000.0), (0.0, 250000.0), (0.49, 250000.0), (0.004, 250000.0),
                  (0.5, 250000.0), (300000.0, 250000.0), (300000.0, 1000.009), (999.999, 250000.0),
                  (176074.99999999997, 250000.0), (1000.0, -0.0), (0.0, -0.0), (LARGE_L, LARGE_LIMIT)]
        for bound, limit in cases:
            requests = grid_requests(bound, display_limit=limit)
            largest = conversion.largest_shown(bound, limit)
            step = conversion.spacing(largest)
            if largest == 0:
                self.assertEqual(requests, (0,), (bound, limit))
            elif largest < 0.5:
                self.assertEqual(requests, (0, largest), (bound, limit))
                self.assertEqual(step, largest)
            else:
                self.assertEqual(len(requests), 51, (bound, limit))
                self.assertEqual(requests[-1], largest, (bound, limit))
                self.assertEqual(requests[1], excel_round(step), (bound, limit))
                self.assertEqual(step.hex(), (largest / 50).hex(), (bound, limit))
        SEEN['setup cases checked against the grid'] = len(cases)

    def test_the_grid_multiplies_then_divides(self) -> None:
        """At the K-8 design's large L, ROUND(k * L / 50, 2) differs from ROUND(k * (L / 50), 2) in one row: the grid is the first."""
        self.assertEqual(large_grid_problems(), [])
        divided_first = [excel_round(step * (LARGE_L / 50)) for step in range(1, 51)]
        moved = sum(a != b for a, b in zip(conversion.grid_requests(LARGE_L, display_limit=LARGE_LIMIT)[1:],
                                           divided_first))
        self.assertGreaterEqual(moved, 1)
        SEEN['large-L grid rows where dividing first differs'] = moved

    def test_the_grid_takes_l_from_largest_shown(self) -> None:
        """Plant a different L: the grid follows it, so grid_requests and B35's function cannot drift apart."""
        self.assertEqual(grid_follows_problems(), [])
        SEEN['planted L followed by the grid'] += 1


def grid_follows_problems() -> list[str]:
    """Return a problem if ``conversion.grid_requests`` does not take its L from ``conversion.largest_shown``."""
    with mock.patch.object(conversion, 'largest_shown', lambda bound, display_limit=0.0: 100.0):
        return [] if conversion.grid_requests(5000.0)[-1] == 100.0 else ['grid does not follow largest_shown']


class InvariantTests(TestCase):
    """I9a-I9f on every recorded household at its default year."""

    def test_every_household_holds_i9(self) -> None:
        """Each household's comparison, with a custom request on the grid, breaks no invariant."""
        statuses: Counter[str] = Counter()
        for name in names():
            opening = default_opening(name)
            requests = grid_requests(upper_bound(opening))
            comparison = compare(opening, custom=requests[len(requests) // 2])
            self.assertEqual(check(comparison), [], name)
            on_grid = replace(comparison.rows[len(requests) // 2], cost_change=None, incremental_rate=None)
            self.assertEqual(hexes(comparison.custom), hexes(on_grid), name)  # I9c, before the derived columns
            statuses.update(row.status for row in comparison.rows)
            SEEN['comparisons checked'] += 1
            SEEN['grid rows checked'] += len(comparison.rows)
        for status, count in statuses.items():
            SEEN[f'rows {status}'] = count

    def test_isolation_forward_reversed_shuffled_and_alone(self) -> None:
        """I9b: the rows are equal by hex in any order and each on its own."""
        shuffle = random.Random(20261218)
        for name in convertible():
            opening = default_opening(name)
            requests = grid_requests(upper_bound(opening))
            forward = conversion.candidates(opening, requests)
            backward = conversion.candidates(opening, requests[::-1])[::-1]
            order = list(range(len(requests)))
            shuffle.shuffle(order)
            mixed = dict(zip(order, conversion.candidates(opening, tuple(requests[k] for k in order))))
            self.assertEqual(hexes(forward), hexes(backward), name)
            self.assertEqual(hexes(forward), hexes(tuple(mixed[k] for k in range(len(requests)))), name)
            for k in (0, len(requests) // 3, len(requests) - 1):
                self.assertEqual(hexes(forward[k]), hexes(conversion.candidate(opening, requests[k])), name)
            SEEN['households run in four orders'] += 1

    def test_the_comparison_reproduces_the_active_plans_year(self) -> None:
        """I9f: same request, same allowance, no retry: the candidate is the active plan's year by hex."""
        matched = 0
        apart: list[str] = []
        for name in names():
            opening = default_opening(name)
            active = opening.active
            asked = opening.cash
            same = replace(asked, conversion_allowed=not opening.working and opening.sepp == 0)
            if same != asked or len(active.walk) != 1:
                apart.append(f'{name} ({"retried" if len(active.walk) != 1 else "allowance differs"})')
                continue
            row = conversion.candidate(opening, asked.requested_conversion)
            for field_name in ('taxable_draw', 'traditional_draw', 'roth_draw', 'conversion', 'premium_credit'):
                self.assertEqual(float(getattr(row, conversion.ROW_OF_RESULT[field_name])).hex(),
                                 float(getattr(active, field_name)).hex(), (name, field_name))
            self.assertEqual(float(row.current_tax).hex(), float(active.total_tax).hex(), name)
            self.assertEqual(row.shortfall.hex(), max(0.0, -float(active.margin)).hex(), name)
            matched += 1
        self.assertEqual(matched + len(apart), 52)
        self.assertEqual(len(apart), 4, apart)
        SEEN['I9f households reproduced by hex'] = matched
        print(f'\nI9f: {matched} households reproduce the active plan by hex; not comparable: {", ".join(apart)}')

    def test_a_reduced_conversion_is_not_funded(self) -> None:
        """I9d: a request above the traditional balance converts less and is 'Request not fully funded'."""
        name = convertible()[0]
        opening = default_opening(name)
        request = excel_round(opening.cash.opening_traditional + 1000.0)
        row = conversion.candidate(opening, request)
        self.assertLess(row.modeled, request - 0.005)
        self.assertIn(row.status, ('Request not fully funded', 'Cash shortfall'))

    def test_the_age_limit_does_not_apply_and_the_request_is_not_indexed(self) -> None:
        """The comparison converts past the plan's age limit and takes selected-year dollars as entered."""
        for name in convertible():
            opening = default_opening(name)
            cash = conversion.candidate_inputs(opening, 1234.56)
            self.assertEqual(cash.requested_conversion, 1234.56)
            self.assertEqual(cash.conversion_allowed, not opening.working and opening.sepp == 0)
            others = {item.name for item in fields(cash)} - {'requested_conversion', 'conversion_allowed'}
            for field_name in others:
                self.assertEqual(repr(getattr(cash, field_name)), repr(getattr(opening.cash, field_name)))

    def test_no_retry_on_a_cash_shortfall(self) -> None:
        """I9e: an opening that cannot pay keeps its conversion policy and shows a cash shortfall."""
        name = convertible()[0]
        opening = default_opening(name)
        poor = replace(opening, cash=replace(opening.cash, required_spending=opening.cash.required_spending + 1e9))
        row = conversion.candidate(poor, 1000.0)
        self.assertEqual(row.status, 'Cash shortfall')
        self.assertEqual(row.passes, 1)
        self.assertGreater(row.shortfall, 0)

    def test_derived_columns(self) -> None:
        """T is against the $0 row, U against the row before, L and S only when Funded, V the balance left."""
        for name in convertible()[:5]:
            comparison = compare(default_opening(name))
            first = comparison.rows[0]
            for before, row in zip(comparison.rows, comparison.rows[1:]):
                if row.status == 'Funded' and first.status == 'Funded':
                    self.assertEqual(row.cost_change, row.tax_and_net_healthcare - first.tax_and_net_healthcare)
                if row.status == before.status == 'Funded' and row.modeled > before.modeled:
                    self.assertEqual(row.incremental_rate, (row.tax_and_net_healthcare - before.tax_and_net_healthcare)
                                     / (row.modeled - before.modeled))
                else:
                    self.assertIsNone(row.incremental_rate)
                if row.status != 'Funded':
                    self.assertIsNone(row.net_healthcare)
                    self.assertIsNone(row.tax_and_net_healthcare)
                self.assertEqual(row.traditional_left, max(0, comparison.opening.cash.opening_traditional
                                                           - row.traditional_draw - row.modeled))

    def test_notes_name_the_medicare_surcharge_and_any_credit_cliff(self) -> None:
        """The comparison names the surcharge two years on as outside it, and every credit lost at a cliff."""
        cliffs = 0
        for name in convertible():
            comparison = compare(default_opening(name))
            self.assertIn(conversion.SURCHARGE_NOTE, comparison.notes)
            for before, row in zip(comparison.rows, comparison.rows[1:]):
                if before.premium_credit > 0 and row.premium_credit == 0:
                    cliffs += 1
                    self.assertTrue(any(f'{row.requested:,.2f}' in note for note in comparison.notes), name)
        SEEN['credit cliffs named'] = cliffs


def untaxed_income_opening() -> Opening:
    """Return x-tx-single-aca's opening with $4,000 of tax-exempt interest added, so ACA MAGI exceeds AGI (fictional)."""
    opening = default_opening('x-tx-single-aca')
    return replace(opening, income=replace(opening.income, tax_exempt_interest=4000.0))


def status_problems() -> list[str]:
    """Return every miss of the half-cent rule on a built result; empty when none.

    A conversion within $0.005 of the request meets it (v1.7 ``_status``: ``ABS(AA - A) > 0.005``).
    """
    opening = default_opening('x-tx-single-aca')
    result = solve_funding(opening.year_tax, opening.income, conversion.candidate_inputs(opening, 0.0), exact=True)
    expected = {0.0: 'Funded', 0.005: 'Funded', nextafter(0.005, inf): 'Request not fully funded',
                0.006: 'Request not fully funded', 0.49: 'Request not fully funded'}
    problems = [f'{request!r}: {conversion.status(result, request)}' for request, status in expected.items()
                if conversion.status(result, request) != status]
    for name, status in (('Unfunded', 'Cash shortfall'), ('Check funding convergence', 'Check funding calculation')):
        if conversion.status(replace(result, status=name), 0.0) != status:
            problems.append(f'{name} -> {conversion.status(replace(result, status=name), 0.0)}')
    return problems


def summaries(opening: Opening) -> list[Comparison]:
    """Return an opening's summary against three custom requests: the active plan's own, $0, and one above the balance."""
    built = []
    for request in (opening.cash.requested_conversion, 0.0, excel_round(opening.cash.opening_traditional + 1000.0)):
        custom = conversion.candidate(opening, request)
        built.append(Comparison(opening, custom, (), conversion._summary(opening, custom), (), opening.digest))
    return built


class ColumnTests(TestCase):
    """Which result feeds each Conversion Detail column, and the Income_Targeting summary rows 24 to 29."""

    def test_every_column_follows_its_formula(self) -> None:
        """Columns B, D to S and V of every priced row, in all 52 households, against a direct solve of the request."""
        seen: Counter[str] = Counter()
        for name in names():
            comparison = default_comparison(name)
            self.assertEqual(column_problems(comparison), [], name)
            seen.update(row.status for row in comparison.rows)
        for status in ('Funded', 'Request not fully funded', 'Cash shortfall'):
            self.assertGreater(seen[status], 0, status)
        SEEN['rows checked column by column'] = sum(seen.values())

    def test_aca_magi_and_poverty_ratio_count_untaxed_income(self) -> None:
        """E adds tax-exempt interest and untaxed Social Security to AGI; F divides E, not AGI, by the poverty line."""
        comparison = compare(untaxed_income_opening())
        self.assertGreater(comparison.opening.cash.aca_fpl, 0)
        self.assertEqual(column_problems(comparison), [])
        for row in comparison.rows:
            self.assertGreater(row.aca_magi, row.agi + 3999.99)

    def test_net_healthcare_is_blank_unless_funded(self) -> None:
        """L and S are blank on every row that is not Funded, in all 52 households."""
        blank = 0
        for name in names():
            for row in default_comparison(name).rows:
                if row.status != 'Funded':
                    self.assertIsNone(row.net_healthcare, (name, row.requested))
                    self.assertIsNone(row.tax_and_net_healthcare, (name, row.requested))
                    blank += 1
        self.assertGreater(blank, 0)
        SEEN['rows not Funded, L and S blank'] = blank

    def test_the_half_cent_rule(self) -> None:
        """A conversion $0.005 short meets the request; the next double above does not."""
        self.assertEqual(status_problems(), [])

    def test_summary_follows_the_active_plans_audit_row(self) -> None:
        """Rows 24 to 29: B from the active plan's audit row, C from the custom row, D only when both are Funded."""
        cases: Counter[str] = Counter()
        for name in names():
            opening = default_opening(name)
            year, audit, _ = audited_run(name)[opening.age]
            self.assertEqual(year, opening.year)
            for comparison in summaries(opening):
                self.assertEqual(summary_problems(comparison, audit), [], name)
                both = opening.active.status == 'Funded' and comparison.custom.status == 'Funded'
                cases['both Funded' if both else 'not both Funded'] += 1
        self.assertGreater(cases['both Funded'], 0)
        self.assertGreater(cases['not both Funded'], 0)
        for case, count in cases.items():
            SEEN[f'summaries checked, {case}'] = count

    def test_summary_net_healthcare_is_never_negative(self) -> None:
        """Row 27 uses Healthcare S, MAX(0, P - R): a credit above gross healthcare adds nothing (fictional opening)."""
        opening = default_opening('x-tx-single-aca')
        self.assertGreater(opening.active.premium_credit, 0)
        cheap = replace(opening, gross_healthcare=0.0)
        line = conversion._summary(cheap, conversion.candidate(cheap, 0.0))[3]
        self.assertEqual(line[1], float(opening.active.total_tax))


SUMMARY_ROWS = ('Modeled Roth conversion', 'Current-year tax', 'ACA premium credit', 'Tax and net healthcare',
                'Required cash shortfall', 'Total portfolio withdrawals')
# Custom requests (B21) that K-8 calls RequestRefused and RequestAboveCap: candidate() raises on each.
REFUSED_REQUESTS: tuple[Any, ...] = (-0.01, -1.0, float('nan'), inf, True, '100')
ABOVE_CAP_REQUESTS = (nextafter(MONEY_CAP, inf), 2e12)


def active_problems(opening: Opening, audit: Any) -> list[str]:
    """Return each of B24:B29 where ``active_summary`` differs by hex from the active plan's audit row; empty when none.

    B24 Projection AA, B25 AV, B26 Healthcare R, B27 AV + MAX(0, P - R), B28 Z, B29 V + W + Y
    (left to right).
    """
    projection, health = audit['Projection'], audit['Healthcare']
    expected = (projection['AA'], projection['AV'], health['R'], projection['AV'] + max(0.0, health['P'] - health['R']),
                projection['Z'], projection['V'] + projection['W'] + projection['Y'])
    got = conversion.active_summary(opening)
    if len(got) != len(expected):
        return [f'{len(got)} values']
    return [f'B{number} {label}: {mine!r} against {want!r}'
            for number, label, mine, want in zip(range(24, 30), SUMMARY_ROWS, got, expected)
            if float(mine).hex() != float(want).hex()]


def column_two_problems(opening: Opening) -> list[str]:
    """Return each summary built from ``opening`` whose column 2 is not ``active_summary(opening)`` by hex."""
    want = hexes(tuple(conversion.active_summary(opening)))
    return [f'custom {item.custom.requested!r}' for item in summaries(opening)
            if hexes(tuple(line[1] for line in item.summary)) != want]


def floor_problems() -> list[str]:
    """Return a problem if, with the active credit above gross healthcare (set to 0), B26 is not the credit by hex or B27 not the tax alone."""
    opening = default_opening('x-tx-single-aca')
    cheap = replace(opening, gross_healthcare=0.0)
    got = conversion.active_summary(cheap)
    problems = [] if got[2].hex() == opening.active.premium_credit.hex() else [f'B26 {got[2]!r}']
    return problems + ([] if got[3] == float(opening.active.total_tax) else [f'B27 {got[3]!r}'])


# B29 probe draws (taxable, traditional, Roth): (t + w) + r is 0x1.fffffffffffffp-1, while t + (w + r),
# (t + r) + w and (w + r) + t are all 0x1.0p+0, so every other grouping and order but (w + t) + r (equal
# to (t + w) + r: IEEE addition commutes) is red. The recorded households tell none of them apart.
ORDER_PROBE = (0.3, 0.6, 0.1)


def order_problems() -> list[str]:
    """Return a problem if B29 is not taxable + traditional + Roth added left to right, by hex (fictional draws)."""
    taxable, traditional, roth = ORDER_PROBE
    opening = default_opening('tx-single')
    probe = replace(opening, active=replace(opening.active, taxable_draw=taxable, traditional_draw=traditional,
                                            roth_draw=roth))
    got = conversion.active_summary(probe)[5]
    return [] if got.hex() == ((taxable + traditional) + roth).hex() else [f'B29 {got!r}']


# P6c-1 outside the default year (P-6c review): B28 is max(0, -margin) as the active plan's solver
# posted it, while the audit row's Projection Z is cash_sum(payable, unpaid spending) from the annual
# ledger (risk_engine/annual.py). In 3 of the 1,696 selectable household-years the two differ in the
# last bits; none moves a displayed cent or dollar. Pinned by hex: (active_summary B28, Projection Z).
B28_NOT_Z = {
    ('audit-other-oregon', 67): ('0x1.e71615cff6d80p+8', '0x1.e71615cff6e00p+8'),
    ('audit-control-smaller', 67): ('0x1.ee6afc9e4df00p+8', '0x1.ee6afc9e4e000p+8'),
    ('x-tx-single-retry', 63): ('0x1.13f0fd6a4185fp+14', '0x1.13f0fd6a41860p+14'),
}


def selectable_years() -> tuple[tuple[str, int], ...]:
    """Return every (household, age) the comparison's year selector (B5) accepts: the first retirement year to the last age."""
    years = []
    for name in names():
        model = household(name)
        years += [(name, age) for age in range(max(model.opening_age + 1, model.retirement_age), model.ages[-1] + 1)]
    return tuple(years)


def every_year_problems() -> tuple[int, dict[tuple[str, int], list[str]]]:
    """Return the selectable years checked and, by year, where ``active_summary`` differs by hex from the audit row."""
    found = {}
    checked = 0
    for name, age in selectable_years():
        problems = active_problems(opening_of(household(name), age=age), audited_run(name)[age][1])
        checked += 1
        if problems:
            found[(name, age)] = problems
    return checked, found


def float_problems() -> list[str]:
    """Return each value of ``active_summary`` that is not a float, on every default year and on a Decimal tax and margin probe.

    ``FundingResult.total_tax`` is ``exact_tax_due`` (a Decimal) when a state liability was quoted
    separately, and ``margin`` is ``Money``; the six cells are floats either way.
    """
    opening = default_opening('x-tx-single-aca')
    exact = replace(opening, active=replace(opening.active, exact_tax_due=Decimal('1234.56'), margin=Decimal('-7.89')))
    cases = [(name, default_opening(name)) for name in names()] + [('Decimal probe', exact)]
    return [f'{name} B{number}: {type(value).__name__}' for name, case in cases
            for number, value in zip(range(24, 30), conversion.active_summary(case)) if type(value) is not float]


def change_column_problems() -> list[str]:
    """Return a problem if column 4 is shown when the active plan is not Funded and the custom row is (fictional status).

    No selectable year of the 52 households has an Unfunded active plan with a Funded custom row
    at $0 or at its own request, so the active status is set to Unfunded on a Funded opening.
    """
    opening = default_opening('x-tx-single-aca')
    short = replace(opening, active=replace(opening.active, status='Unfunded'))
    custom = conversion.candidate(short, 0.0)
    if custom.status != 'Funded':
        return [f'custom row {custom.status}']
    return [f'{line[0]}: {line[3]!r}' for line in conversion._summary(short, custom) if line[3] is not None]


class ActiveSummaryTests(TestCase):
    """P-6c (K-8 design rev 5, Q15): the active plan's column B24:B29 as the public ``active_summary(opening)``.

    It is K-8's oracle for B24:B29 when the custom request is refused or above the cap, where
    ``candidate()`` raises before ``_summary`` runs; ``_summary`` takes its column 2 from it.
    """

    def test_active_summary_is_the_active_plans_audit_row(self) -> None:
        """P6c-1: on every recorded household's default year, the six values equal the audit row's formulas by hex."""
        checked = 0
        for name in names():
            opening = default_opening(name)
            year, audit, _ = audited_run(name)[opening.age]
            self.assertEqual(year, opening.year)
            self.assertEqual(active_problems(opening, audit), [], name)
            checked += 1
        SEEN['active summaries checked against the audit row'] = checked

    def test_active_summary_in_every_selectable_year(self) -> None:
        """P6c-1 in every selectable year: by hex the audit row's, but for B28 in the 3 named years (B28_NOT_Z)."""
        checked, found = every_year_problems()
        self.assertEqual(checked, len(selectable_years()))
        self.assertEqual(sorted(found), sorted(B28_NOT_Z))
        for (name, age), (mine, z) in B28_NOT_Z.items():
            got = conversion.active_summary(opening_of(household(name), age=age))[4]
            self.assertEqual((got.hex(), float(audited_run(name)[age][1]['Projection']['Z']).hex()), (mine, z))
            self.assertEqual([line.split()[0] for line in found[(name, age)]], ['B28'], (name, age))
            # No displayed cent or dollar differs.
            self.assertEqual((excel_round(got), dollars(got)), (excel_round(float.fromhex(z)), dollars(float.fromhex(z))))
        SEEN['selectable years checked against the audit row'] = checked
        SEEN['selectable years where B28 is not Projection Z (named)'] = len(found)

    def test_active_summary_values_are_floats(self) -> None:
        """The six values are floats, also when the total tax and the margin are Decimals."""
        self.assertEqual(float_problems(), [])

    def test_summary_column_two_is_active_summary(self) -> None:
        """P6c-2: column 2 of every summary (three custom requests per household) is active_summary by hex."""
        checked = 0
        for name in names():
            opening = default_opening(name)
            self.assertEqual(column_two_problems(opening), [], name)
            checked += len(summaries(opening))
        SEEN['summaries whose column 2 is active_summary'] = checked

    def test_summary_takes_column_two_from_active_summary(self) -> None:
        """P6c-2: plant a different active_summary; _summary's column 2 follows it, so the two cannot drift apart."""
        opening = default_opening('x-tx-single-aca')
        custom = conversion.candidate(opening, 0.0)
        planted = (1.0, 2.0, 3.0, 4.0, 5.0, 6.0)
        with mock.patch.object(conversion, 'active_summary', lambda opening: planted):
            column = tuple(line[1] for line in conversion._summary(opening, custom))
        self.assertEqual(column, planted)
        SEEN['planted active_summary followed by _summary'] += 1

    def test_refused_and_above_cap_requests_keep_the_active_column(self) -> None:
        """P6c-3: under RequestRefused and RequestAboveCap the six values are those of a solved request; nothing is priced."""
        cases = 0
        for name in ('texas-example', 'x-tx-single-aca', next(name for name in names()
                                                              if default_opening(name).active.status == 'Unfunded')):
            opening = default_opening(name)
            solved = hexes(tuple(line[1] for line in compare(opening, custom=0.0).summary))
            digest = opening.digest
            outcomes = [(request, ConversionRequestRefused) for request in REFUSED_REQUESTS]
            outcomes += [(request, InputAboveCap) for request in ABOVE_CAP_REQUESTS]
            for request, refusal in outcomes:
                with self.assertRaises(refusal, msg=(name, request)):
                    conversion.candidate(opening, cast(Any, request))
                with mock.patch.object(conversion, 'solve_funding_counted', side_effect=AssertionError('priced')):
                    self.assertEqual(hexes(tuple(conversion.active_summary(opening))), solved, (name, request))
                self.assertEqual(opening.digest, digest, (name, request))
                cases += 1
        SEEN['refused or above-cap requests with the active column shown'] = cases

    def test_change_needs_the_active_plan_funded(self) -> None:
        """Column 4 is blank when the active plan is not Funded, even when the custom row is."""
        self.assertEqual(change_column_problems(), [])

    def test_the_row_labels_are_unchanged(self) -> None:
        """P6c-4: rows 24 to 29 keep their labels, from one constant."""
        self.assertEqual(conversion.SUMMARY_LABELS, SUMMARY_ROWS)
        opening = default_opening('tx-single')
        labels = tuple(line[0] for line in conversion._summary(opening, conversion.candidate(opening, 0.0)))
        self.assertEqual(labels, SUMMARY_ROWS)

    def test_active_withdrawals_are_added_left_to_right(self) -> None:
        """B29 is (taxable + traditional) + Roth by hex where every other grouping differs (fictional draws)."""
        taxable, traditional, roth = ORDER_PROBE
        right = ((taxable + traditional) + roth).hex()
        for other in (taxable + (traditional + roth), (taxable + roth) + traditional, (traditional + roth) + taxable):
            self.assertNotEqual(other.hex(), right)
        self.assertEqual(order_problems(), [])

    def test_active_net_healthcare_is_never_negative(self) -> None:
        """B27 uses MAX(0, P - R): with a credit above gross healthcare, B27 is the tax alone (fictional opening)."""
        self.assertGreater(default_opening('x-tx-single-aca').active.premium_credit, 0)
        self.assertEqual(floor_problems(), [])


class PlantedDefectTests(TestCase):
    """Each planted defect is red in the check that names it."""

    def comparison(self, name: str = '') -> Comparison:
        """Run one convertible household's comparison with the current (possibly planted) code."""
        return compare(default_opening(name or convertible()[0]))

    def planted(self, target: str, replacement: Callable[..., Any]) -> Any:
        """Patch one function of the comparison module."""
        return mock.patch.object(conversion, target, replacement)

    def test_state_leaking_between_grid_points_is_caught(self) -> None:
        """Carry the previous candidate's traditional draw into the next opening: I9a and I9b go red."""
        original = conversion.candidate_inputs
        carried: list[float] = []

        def leaking(opening: Opening, request: float) -> Any:
            """Lower the opening traditional balance by every earlier request."""
            cash = original(opening, request)
            spent = sum(carried)
            carried.append(request)
            return replace(cash, opening_traditional=max(0.0, cash.opening_traditional - spent))

        with self.planted('candidate_inputs', leaking):
            problems = check(self.comparison())
        self.assertTrue(any(problem.startswith('I9a') for problem in problems))
        SEEN['planted defects red'] += 1

    def test_a_retry_is_caught(self) -> None:
        """Let the candidate retry without a conversion: I9e goes red on an unfunded opening."""
        opening = default_opening(convertible()[0])
        poor = replace(opening, cash=replace(opening.cash, required_spending=opening.cash.required_spending + 1e9))
        original = conversion.solve_funding_counted

        def retrying(year_tax: Any, income: Any, cash: Any, *, exact: bool = False) -> Any:
            """Drop exact, so the year retries without a conversion."""
            del exact
            return original(year_tax, income, cash, exact=False)

        with self.planted('solve_funding_counted', retrying):
            problems = check(compare(poor, custom=1000.0))
        self.assertTrue(any(problem.startswith('I9e') for problem in problems))
        SEEN['planted defects red'] += 1

    def test_counting_a_reduced_conversion_as_met_is_caught(self) -> None:
        """Mark every paying row Funded: I9d goes red on a request above the balance."""
        opening = default_opening(convertible()[0])
        with self.planted('status', lambda result, request: 'Funded' if result.status == 'Funded' else 'Cash shortfall'):
            problems = check(compare(opening, custom=excel_round(opening.cash.opening_traditional + 1000.0)))
        self.assertTrue(any(problem.startswith('I9d') for problem in problems))
        SEEN['planted defects red'] += 1

    def test_keeping_the_age_limit_is_caught(self) -> None:
        """Keep the active plan's allowance: a household past its age limit converts nothing."""
        past = [name for name in convertible() if not default_opening(name).cash.conversion_allowed
                and not default_opening(name).working and default_opening(name).sepp == 0]
        original = conversion.candidate_inputs

        def limited(opening: Opening, request: float) -> Any:
            """Keep the plan's own allowance."""
            return replace(original(opening, request), conversion_allowed=opening.cash.conversion_allowed)

        if not past:
            self.skipTest('No recorded household is past its conversion age limit in its first retirement year.')
        with self.planted('candidate_inputs', limited):
            row = conversion.candidate(default_opening(past[0]), 1000.0)
        self.assertEqual(row.modeled, 0)
        self.assertNotEqual(conversion.candidate(default_opening(past[0]), 1000.0).modeled, 0)
        SEEN['planted defects red'] += 1

    def test_rounding_the_seventeen_digit_form_is_caught(self) -> None:
        """Round the shortest (17-digit) decimal form, as P-6 first did: the Calc cases and the 25 pinned requests go red."""
        def shortest(value: float, *, down: bool = False) -> float:
            """Round ``Decimal(repr(value))`` to the cent."""
            return float(Decimal(repr(value)).quantize(Decimal('0.01'), rounding=ROUND_DOWN if down else ROUND_HALF_UP))

        with mock.patch.object(conversion, 'excel_round', shortest):
            requests = conversion.grid_requests(upper_bound(default_opening('x-ks-joint-survivor-health')))
            self.assertEqual(sum(requests[k] != KS_MOVED[k] for k in KS_MOVED), 25)
            self.assertEqual(sum(conversion.excel_round(value) != cents for value, cents in CALC_ROUNDS.items()), 3)
        SEEN['planted defects red'] += 1

    def test_mis_rounding_the_grid_is_caught(self) -> None:
        """Python's round in place of Excel's: 133.75 / 50 rounds to 2.67 and the grid test goes red."""
        with mock.patch.object(conversion, 'excel_round', lambda value, down=False: round(value, 2)):
            self.assertNotEqual(conversion.grid_requests(133.75)[1], 2.68)
        SEEN['planted defects red'] += 1

    def test_setup_function_faults_are_caught(self) -> None:
        """P-6b review mutants of B35, B37 and the grid, each red in the check that names it."""
        original_amount = conversion._amount

        def swapped(bound: float, display_limit: float = conversion.DISPLAY_LIMIT) -> float:
            """B35 with MIN's arguments swapped: a +0.0 bound and a -0.0 limit give -0.0."""
            return excel_round(min(original_amount(display_limit, 'display limit', 'B36'), bound), down=True)

        def wide_default(bound: float, display_limit: float = 1e12) -> float:
            """B35 with a default display limit of $1e12 in place of B36's $250,000."""
            return excel_round(min(bound, original_amount(display_limit, 'display limit', 'B36')), down=True)

        def divided_first(bound: float, *, display_limit: float = conversion.DISPLAY_LIMIT) -> tuple[float, ...]:
            """The grid with each step ROUND(k * (L / 50), 2)."""
            largest = conversion.largest_shown(bound, display_limit)
            if largest < 0.5:
                return (0,) if largest == 0 else (0, largest)
            return (0, *(excel_round(step * (largest / 50)) for step in range(1, 51)))

        def inline(bound: float, *, display_limit: float = conversion.DISPLAY_LIMIT) -> tuple[float, ...]:
            """The grid computing L itself in place of calling largest_shown."""
            largest = excel_round(min(bound, original_amount(display_limit, 'display limit', 'B36')), down=True)
            if largest < 0.5:
                return (0,) if largest == 0 else (0, largest)
            return (0, *(excel_round(step * largest / 50) for step in range(1, 51)))

        mutants: tuple[tuple[str, Callable[..., Any], Callable[[], list[str]]], ...] = (
            ('spacing', lambda largest: largest if largest < 0.5 else largest * (1 / 50), spacing_problems),
            ('largest_shown', swapped, tie_problems),
            ('largest_shown', wide_default, default_limit_problems),
            ('grid_requests', divided_first, large_grid_problems),
            ('grid_requests', inline, grid_follows_problems),
        )
        for target, replacement, problems in mutants:
            with self.planted(target, replacement):
                self.assertNotEqual(problems(), [], replacement.__doc__ or target)
            SEEN['planted defects red'] += 1

    def test_reading_the_next_years_question_is_caught(self) -> None:
        """Take the question the plan asked in the year after: the opening check against the audit row goes red."""
        original = AnnualModel.asked_in

        def next_year(model: AnnualModel, year: int, returns: Any) -> Any:
            """Ask for the year after the one selected."""
            return original(model, year + 1, returns)

        model = household('x-tx-single-aca')
        age = default_opening('x-tx-single-aca').age
        self.assertEqual(opening_problems(model, opening_of(model, age=age), age), [])
        with mock.patch.object(AnnualModel, 'asked_in', next_year):
            planted = opening_of(model, age=age)
        problems = opening_problems(model, planted, age)
        self.assertTrue(any(problem.startswith('B13') for problem in problems), problems)
        SEEN['planted defects red'] += 1

    def test_selecting_the_wrong_period_is_caught(self) -> None:
        """Select the period one year past the age asked: the opening's age and year go red against the audit row."""
        original = conversion._period

        def off_by_one(model: Any, age: int) -> Any:
            """Return the period of the age after the one asked."""
            return original(model, age + 1)

        model = household('x-tx-single-aca')
        age = default_opening('x-tx-single-aca').age
        with mock.patch.object(conversion, '_period', off_by_one):
            planted = opening_of(model, age=age)
        problems = opening_problems(model, planted, age)
        self.assertTrue(any(problem.startswith('B8 year') for problem in problems), problems)
        self.assertTrue(any(problem.startswith('B9 age') for problem in problems), problems)
        SEEN['planted defects red'] += 1

    def test_column_and_summary_faults_are_caught(self) -> None:
        """Each planted mapping fault is red in the column, summary or status check (council plants, round 7)."""
        original = conversion.candidate

        def row_plant(change: Callable[[Row], Row]) -> Any:
            """Patch ``candidate`` so every row passes through ``change``."""
            return mock.patch.object(conversion, 'candidate', lambda opening, request: change(original(opening, request)))

        def amt_niit(row: Row) -> Row:
            """Swap columns N and O."""
            return replace(row, amt=row.niit, niit=row.amt)

        def ratio_from_agi(row: Row) -> Row:
            """Compute column F from AGI."""
            fpl = untaxed_income_opening().cash.aca_fpl
            return row if row.agi is None else replace(row, poverty_ratio=row.agi / fpl)

        def gross_plus_one(row: Row) -> Row:
            """Add $1 to net healthcare and its sum."""
            if row.net_healthcare is None:
                return row
            return replace(row, net_healthcare=row.net_healthcare + 1, tax_and_net_healthcare=row.tax_and_net_healthcare + 1)

        def shown_when_short(row: Row) -> Row:
            """Show L and S on every row with values."""
            if row.status in ('Funded', 'Check funding calculation'):
                return row
            net = default_opening(name).gross_healthcare - row.premium_credit
            return replace(row, net_healthcare=net, tax_and_net_healthcare=row.current_tax + net)

        name = next(name for name in names() if any(row.amt != row.niit for row in default_comparison(name).rows)
                    and any(row.status not in ('Funded', 'Check funding calculation')
                            for row in default_comparison(name).rows))
        red = 0
        for plant, opening in ((amt_niit, default_opening(name)), (ratio_from_agi, untaxed_income_opening()),
                               (gross_plus_one, default_opening(name)), (shown_when_short, default_opening(name))):
            with row_plant(plant):
                planted = compare(opening)
            self.assertNotEqual(column_problems(planted), [], plant.__name__)
            red += 1
        summary = conversion._summary
        opening = default_opening('x-tx-single-aca')  # an active plan with a premium credit
        audit = audited_run('x-tx-single-aca')[opening.age][1]

        def no_credit(opening: Opening, custom: Row) -> Any:
            """Set the active plan's credit to 0 in the summary."""
            return summary(replace(opening, active=replace(opening.active, premium_credit=0.0)), custom)

        def change_always(opening: Opening, custom: Row) -> Any:
            """Show the change column whatever the statuses."""
            return tuple((label, now, asked, None if asked is None else asked - now)
                         for label, now, asked, _ in summary(opening, custom))

        with mock.patch.object(conversion, '_summary', no_credit):
            self.assertTrue(any(summary_problems(item, audit) for item in summaries(opening)))
        with mock.patch.object(conversion, '_summary', change_always):
            self.assertTrue(any(summary_problems(item, audit) for item in summaries(opening)))
        short = next(name for name in names() if default_opening(name).active.status == 'Unfunded')

        def no_shortfall(opening: Opening, custom: Row) -> Any:
            """Set the active plan's cash shortfall to 0 in the summary."""
            return summary(replace(opening, active=replace(opening.active, margin=0.0)), custom)

        with mock.patch.object(conversion, '_summary', no_shortfall):
            self.assertTrue(any(summary_problems(item, audited_run(short)[default_opening(short).age][1])
                                for item in summaries(default_opening(short))))
        with mock.patch.object(conversion, 'MET', 0.50):
            self.assertNotEqual(status_problems(), [])
        red += 4
        SEEN['planted defects red'] += red

    def test_active_summary_faults_are_caught(self) -> None:
        """P-6c: each planted active_summary fault is red in the audit-row check, and a _summary that composes column 2 is red."""
        original = conversion.active_summary
        aca = default_opening('x-tx-single-aca')  # an active plan with a premium credit
        short = next(name for name in names() if default_opening(name).active.status == 'Unfunded')

        def no_credit(opening: Opening) -> tuple[float, ...]:
            """Set the active plan's credit (B26) to 0."""
            return original(replace(opening, active=replace(opening.active, premium_credit=0.0)))

        def no_shortfall(opening: Opening) -> tuple[float, ...]:
            """Set the active plan's cash shortfall (B28) to 0."""
            return original(replace(opening, active=replace(opening.active, margin=0.0)))

        def net_of_credit_unfloored(opening: Opening) -> tuple[float, ...]:
            """B27 as AV + P - R, without MAX(0, ...)."""
            values = list(original(opening))
            values[3] = float(opening.active.total_tax) + opening.gross_healthcare - opening.active.premium_credit
            return tuple(values)

        red = 0
        for plant, opening, audit in ((no_credit, aca, audited_run('x-tx-single-aca')[aca.age][1]),
                                      (no_shortfall, default_opening(short),
                                       audited_run(short)[default_opening(short).age][1])):
            with mock.patch.object(conversion, 'active_summary', plant):
                self.assertNotEqual(active_problems(opening, audit), [], plant.__name__)
            red += 1
        with mock.patch.object(conversion, 'active_summary', net_of_credit_unfloored):
            self.assertNotEqual(floor_problems(), [])

        def right_to_left(opening: Opening) -> tuple[float, ...]:
            """B29 as taxable + (traditional + Roth)."""
            active = opening.active
            return (*original(opening)[:5], active.taxable_draw + (active.traditional_draw + active.roth_draw))

        def roth_before_traditional(opening: Opening) -> tuple[float, ...]:
            """B29 as (taxable + Roth) + traditional (P-6c review)."""
            active = opening.active
            return (*original(opening)[:5], (active.taxable_draw + active.roth_draw) + active.traditional_draw)

        def credit_capped(opening: Opening) -> tuple[float, ...]:
            """B26 as MIN(credit, gross healthcare) (P-6c review)."""
            values = list(original(opening))
            values[2] = min(opening.active.premium_credit, opening.gross_healthcare)
            return tuple(values)

        def tax_unconverted(opening: Opening) -> tuple[Any, ...]:
            """B25 without float(): the total tax as the result holds it (P-6c review)."""
            return (original(opening)[0], opening.active.total_tax, *original(opening)[2:])

        with mock.patch.object(conversion, 'active_summary', right_to_left):
            self.assertNotEqual(order_problems(), [])
        with mock.patch.object(conversion, 'active_summary', roth_before_traditional):
            self.assertNotEqual(order_problems(), [])
        with mock.patch.object(conversion, 'active_summary', credit_capped):
            self.assertNotEqual(floor_problems(), [])
        def withdrawals_unconverted(opening: Opening) -> tuple[Any, ...]:
            """B29 as the plain sum, an int when the solve posted whole-dollar draws as ints (P-6c review)."""
            active = opening.active
            return (*original(opening)[:5], active.taxable_draw + active.traditional_draw + active.roth_draw)

        with mock.patch.object(conversion, 'active_summary', tax_unconverted):
            self.assertNotEqual(float_problems(), [])
        with mock.patch.object(conversion, 'active_summary', withdrawals_unconverted):
            self.assertNotEqual(float_problems(), [])
        red += 6
        summary = conversion._summary

        def own_column(opening: Opening, custom: Row) -> Any:
            """Compose column 2 without active_summary: the active credit read as 0."""
            lines = summary(opening, custom)
            return (lines[0], lines[1], (lines[2][0], 0.0, *lines[2][2:]), *lines[3:])

        def custom_status_only(opening: Opening, custom: Row) -> Any:
            """Show column 4 whenever the custom row is Funded, whatever the active status (P-6c review)."""
            return tuple((label, now, mine, mine - now if custom.status == 'Funded' and mine is not None else None)
                         for label, now, mine, _ in summary(opening, custom))

        with mock.patch.object(conversion, '_summary', own_column):
            self.assertNotEqual(column_two_problems(aca), [])
        with mock.patch.object(conversion, '_summary', custom_status_only):
            self.assertNotEqual(change_column_problems(), [])
        red += 2
        SEEN['planted defects red'] += red


MOVED = {
    # Pinned: what the walk moves in the 52 default-year comparisons against the cent rule. A later unit
    # that moves one of these updates the pin and names the cause in its pull request. Council round 7:
    # rounding on 15 significant digits (as Calc does) moved the displayed cent flips from 12,500 to
    # 12,496 (the counter's own rounding; no grid value moved count) and changed 25 grid requests of
    # x-ks-joint-survivor-health (KS_MOVED); no other count moved. OR-1 (the Oregon Department of Revenue
    # basis) changed both rules' Oregon rows alike, and the walk's difference from the cent rule there: statuses
    # 34 -> 33, values shown in one rule only 134 -> 130, values moved 17,204 -> 17,178, displayed cent flips
    # 12,496 -> 12,460, dollar flips 3,216 -> 2,967, largest move 74,340 -> 73,402 cents. OR-2 (whole-dollar
    # chart bases) moved only the displayed flips: cent flips 12,460 -> 12,447, dollar flips 2,967 -> 3,151.
    'rows': 2502, 'statuses': 33, 'values': 50040, 'values shown in one rule only': 130,
    'values moved': 17178, 'displayed cent flips': 12447, 'displayed dollar flips': 3151,
    'largest move in cents': 73402,
}
SKIPPED = frozenset(('requested', 'status', 'opening_digest', 'passes', 'review'))
Pair = tuple[str, int, tuple[Row, ...], tuple[Row, ...]]


@cache
def movement_pairs() -> tuple[Pair, ...]:
    """Run each household's default-year comparison by the walk and by the cent rule, once."""
    pairs = []
    for name in names():
        opening = default_opening(name)
        walked = default_comparison(name)
        with mock.patch.object(conversion, 'solve_funding_counted', cent_rule):
            cents = compare(opening)
        pairs.append((name, opening.year, walked.rows, cents.rows))
    return tuple(pairs)


def measure(pairs: tuple[Pair, ...]) -> tuple[Counter[str], list[str]]:
    """Count every value the walk moves against the cent rule and name each status change and draw moved past $1."""
    moved: Counter[str] = Counter()
    named: list[str] = []
    for name, year, new_rows, old_rows in pairs:
        for new, old in zip(new_rows, old_rows, strict=True):
            moved['rows'] += 1
            if new.status != old.status:
                moved['statuses'] += 1
                named.append(f'{name} {year} request {new.requested:,.2f}: {old.status} -> {new.status}')
            for item in fields(Row):
                if not item.compare or item.name in SKIPPED:
                    continue
                a, b = getattr(new, item.name), getattr(old, item.name)
                moved['values'] += 1
                if (a is None) != (b is None):
                    moved['values shown in one rule only'] += 1
                elif a is not None and a != b:
                    moved['values moved'] += 1
                    moved['displayed cent flips'] += excel_round(a) != excel_round(b)
                    moved['displayed dollar flips'] += dollars(a) != dollars(b)
                    moved['largest move in cents'] = max(moved['largest move in cents'], round(abs(a - b) * 100))
                    if item.name.endswith('_draw') and abs(a - b) > 1:
                        named.append(f'{name} {year} request {new.requested:,.2f} {item.name}: {b:,.2f} -> {a:,.2f}')
    return moved, named


def dollars(value: float) -> Decimal:
    """Return a value as shown in whole dollars: its 15-digit form, half away from zero, as ``excel_round`` takes cents."""
    return Decimal(f'{value:.15g}').quantize(Decimal(1), rounding=ROUND_HALF_UP)


class MovementTests(TestCase):
    """What the walk moves in the comparison, counted and named (lead ruling for K-8)."""

    def test_walk_against_the_workbook_request_rule(self) -> None:
        """Every Conversion Detail value of the 52 default-year comparisons that differs from the cent rule.

        The cent rule is the workbook's own request rule (``funding_s3.solve_funding``), reached
        from the test side only. Each status change and each draw moved by more than $1 is
        named; the counts are pinned and printed.
        """
        moved, named = measure(movement_pairs())
        for key, value in moved.items():
            SEEN[f'movement {key}'] = value
        print(f'\nconversion comparison, walk against the cent rule, {len(named)} named: ' + ('; '.join(named) or 'none'))
        self.assertEqual(dict(moved), MOVED)

    def test_the_movement_check_fires_on_a_one_ulp_plant(self) -> None:
        """Move one value of one walked row by one unit in the last place: the pinned counts go red."""
        pairs = list(movement_pairs())
        at, k = next((at, k) for at, (_, _, rows, cents) in enumerate(pairs)
                     for k, (row, cent) in enumerate(zip(rows, cents)) if row.agi == cent.agi)
        name, year, rows, cents = pairs[at]
        planted = replace(rows[k], agi=nextafter(rows[k].agi, inf))
        pairs[at] = (name, year, (*rows[:k], planted, *rows[k + 1:]), cents)
        self.assertNotEqual(dict(measure(tuple(pairs))[0]), MOVED)
        SEEN['planted defects red'] += 1


def cent_rule(year_tax: Any, income: Any, cash: Any, *, exact: bool = False) -> Any:
    """Solve a candidate with the workbook's request rule; one pass, like the comparison."""
    result = funding_s3.solve_funding(year_tax, income, cash, exact=exact)
    return replace(result, walk=(conversion.Counters(),)), ()


class CostTests(TestCase):
    """Seconds per comparison, recorded against the 0.5 s provisional budget; never a gate."""

    def test_cost_is_recorded(self) -> None:
        """Time each household's comparison (custom + grid) and print the median and the largest."""
        times: list[tuple[float, str]] = []
        quotes = 0
        for name in names():
            opening = default_opening(name)
            start = time.perf_counter()
            comparison = compare(opening)
            times.append((time.perf_counter() - start, name))
            quotes += sum(row.local_quotes + row.plain_quotes for row in (comparison.custom, *comparison.rows))
            self.assertTrue(all(row.bisection_steps == 0 for row in comparison.rows))
        median = statistics.median(seconds for seconds, _ in times)
        worst, worst_name = max(times)
        over = sum(seconds > BUDGET for seconds, _ in times)
        print(f'\nconversion comparison cost: median {median:.3f} s, largest {worst:.3f} s ({worst_name}), '
              f'{over} of {len(times)} over the {BUDGET} s provisional budget (record only), {quotes:,} quotes')

