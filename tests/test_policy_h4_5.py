"""Task cp5-h4-5: saving to a health savings account (HSA) stops at the yearly limit of the coverage, and at Medicare age.

The rule, for a working year in which the owner of the account is alive and below Medicare age: what is saved is the least of the
pay left after 401(k) saving, the request of row 34 and the limit. The limit of 2027 is 4,500 with self-only coverage and 9,000
with family coverage, and 1,000 more in each year the owner is 55 or over. From 2028 on the two limits are estimates that follow
prices in whole steps of 50, rounded down, and never fall. The 1,000 stays as it is. Medicare age is 65 with yearly budgets and
the entry of row 104 or 105 with costs by person, where 126 means never. Nothing is saved in the whole year it is reached, nor by a
survivor to an account that came from the spouse. What was asked for and could be paid but is not saved stays in pay, is taxed
once, and then pays spending or is saved.

Row 143 holds the coverage. An entry is never changed. A blank is an estimate that the plan discloses: family while a couple is
alive, self-only for a Single plan and for a survivor.

``Rule`` holds that in the Python engine against ``reference/contributions.py`` and the hand figures of
``reference/worked_cases.json``. ``Together`` holds it beside the rules it meets, ``Table`` the figures on ``Tax_Tables`` and what
is refused, ``Notice`` the words a person sees, ``Written`` the ledger fields the unit fills, ``SavedPlan`` the reader of a saved
workbook, ``InCalc`` the VBA engine and the formulas, and ``Movement`` what moves.
"""
from __future__ import annotations

import itertools
import re
import unittest
from collections.abc import Mapping
from fractions import Fraction
from typing import Any

from openpyxl import Workbook, load_workbook

import engine_candidate_workbook
import engine_parity as parity
import input_order
import law_sources
import plan_notices
import policy_moves as chain
import python_baseline as baseline
import python_baseline_model
import reader_refusal_census_cases as reader
import reader_refusal_census_live as live
import test_policy_c1 as c1
import test_policy_h4_1 as h41
import test_policy_h4_3 as h43
import test_policy_h4_4 as h44
import test_policy_h5b as h5b
import test_written_rows as written_rows
from contribution_policy import published_limits
from policy_reference import LAW, contributions
from risk_engine import facts, ledger
from risk_engine.plan_inputs import InputAboveCap, PlanInputs, ScenarioError
from workbook_recalc import recalculate

COVERAGE, REQUEST, OPENING_HSA, OWNER, MODE = 143, 34, 31, 121, 101
MEDICARE = (104, 105)
SELF_ONLY, FAMILY = 1, 2
SAVED, EXCESS, STATUS = 'projection.hsa_contribution', 'projection.hsa_contribution_excess', 'projection.hsa_contribution_status'
LIMITS = ('year_policy.hsa_self_only_limit', 'year_policy.hsa_family_limit', 'year_policy.hsa_catch_up_limit')
FILLED = frozenset((EXCESS, STATUS, *LIMITS))
FIGURES, STEP = ('C418', 'C419', 'C420'), 'B424'
NOT_SAVING, WITHIN, ABOVE = 'Not saving', 'Within limit', 'Above the limit'
AT_MEDICARE, AFTER_DEATH, ASSUMED = 'Stopped at Medicare age', "Stopped at the owner's death", ' (coverage assumed)'
# Limits that no request reaches: with them the plan follows the rule before this unit, but for Medicare age and a survivor.
NO_LIMITS = {'C418': 1e12, 'C419': 1e12}
# Costs by person: a working year needs none of them.
BY_PERSON: Mapping[str, Any] = {'r101': 1, 'r102': 2, 'r103': 2, 'r106': 3_000, 'r107': 3_000, 'r108': 2_000, 'r109': 2_000}


def alone(age: int, request: float, coverage: int | None = SELF_ONLY, salary: float = 98_325, saving: float = 0, **changes: Any) -> PlanInputs:
    """Return a Single plan that works through 2030, whose person is ``age`` in 2027 and asks to save ``request`` to an HSA."""
    return h5b.changed(h41.earner(age, salary, saving, **{'r34': request, **changes}), {COVERAGE: coverage})


def pair(ages: tuple[int, int], request: float, coverage: int | None = FAMILY, owner: int = 1, salary: float = 200_000, saving: float = 0,
         **changes: Any) -> PlanInputs:
    """Return such a couple, with the ages of both in 2027 and the owner of the account."""
    return h5b.changed(h41.couple(*ages, salary, saving, **{'r34': request, 'r121': owner, **changes}), {COVERAGE: coverage})


def words(found: chain.Priced, year: int = 2027) -> str:
    """Write a year as the hand figures do: saved / excess."""
    return f'{round(found.ledger(SAVED, year), 6):g} / {round(found.ledger(EXCESS, year), 6):g}'


def told(held: PlanInputs, year: int = 2027) -> tuple[str, str]:
    """Return a year's saving and what the year says of it."""
    found = h41.plan(held)
    return words(found, year), found.ledger(STATUS, year)


def statuses(held: PlanInputs) -> list[str]:
    """Return what each plan year says of the saving."""
    found = h41.plan(held)
    return [found.ledger(STATUS, year) for year in c1.years(found)]


def reference(values: Mapping[int, Any], found: Any, year: int) -> dict[str, Any]:
    """Return a year's HSA saving, its status and limits by the independent reference, from the entries alone."""
    step = year - found.opening
    ages = int(values[8]) + step, int(values[9]) + step
    single = values[137] == 'Single'
    joint = not single and ages[0] <= values[54]
    works = ages[0] < values[10]
    place = 0 if values[OWNER] == 1 else 1
    inherited = place == 1 and not single and not joint
    until = 65 if values[MODE] == 0 else values[MEDICARE[place]]
    asked = Fraction(values[REQUEST]) * (1 + Fraction(values[h41.INFLATION])) ** step
    pay = Fraction(values[h41.SALARY]) * (1 + Fraction(values[h41.GROWTH])) ** step * works
    pay_left = pay - _deferred(values, found, year)
    typed = values.get(COVERAGE)
    now = h41.limits(values, found.opening, year)
    saved, excess = contributions.hsa(LAW, now, request=asked, pay_left=pay_left, owner_age=ages[place], family=None if typed is None else typed == FAMILY,
                                      joint=joint, medicare_age=until, working=works, inherited=inherited)
    if max(saved, excess) <= h41.HALF_CENT:
        says = NOT_SAVING
    elif inherited or ages[place] >= until:
        says = AFTER_DEATH if inherited else AT_MEDICARE
    else:
        says = (ABOVE if excess > h41.HALF_CENT else WITHIN) + (ASSUMED if typed is None else '')
    return {SAVED: float(saved), EXCESS: float(excess), STATUS: says,
            **dict(zip(LIMITS, (float(now.hsa_self_only), float(now.hsa_family), 1_000.0), strict=True))}


def _deferred(values: Mapping[int, Any], found: Any, year: int) -> Fraction:
    """Return the exact 401(k) saving of a year by the reference."""
    step = year - found.opening
    ages = int(values[8]) + step, int(values[9]) + step
    works = int(ages[0] < values[10])
    split = values[137] != 'Single' and ages[0] <= values[54] and values[h41.EARNERS] == 2
    pays, asks = (contributions.owner_split(Fraction(values[row]) * (1 + Fraction(values[growth])) ** step * works, Fraction(values[h41.SHARE]), split)
                  for row, growth in ((h41.SALARY, h41.GROWTH), (h41.REQUEST, h41.INFLATION)))
    now = h41.limits(values, found.opening, year)
    return sum((contributions.deferral(LAW, now, age, pay, asked, prior)[0] for age, pay, asked, (prior, _)
                in zip(ages, pays, asks, h41.prior_wages(values, found.opening, year), strict=True)), Fraction(0))


def off(held: PlanInputs, found: chain.Priced) -> dict[tuple[int, str], tuple[Any, Any]]:
    """Name each figure of a plan that is not the reference's."""
    wrong = {}
    for year in c1.years(found):
        for field, figure in reference(held.values, found, year).items():
            shown = found.ledger(field, year)
            if shown != figure if isinstance(figure, str) else shown is None or shown < 0 or abs(shown - figure) > 1e-9 * max(1, abs(figure)):
                wrong[year, field] = shown, figure
    return wrong


class Rule(unittest.TestCase):
    """How much is saved, in the Python engine."""

    def test_coverage_and_55(self) -> None:
        """Each coverage has its own limit, and an owner has 1,000 more from the year they are 55 on."""
        for age, coverage, request, label in (
                (36, SELF_ONLY, 10_250, 'single_36'), (36, FAMILY, 10_250, 'family_36'), (54, SELF_ONLY, 20_000, 'self_only_54'),
                (55, SELF_ONLY, 20_000, 'self_only_55'), (64, SELF_ONLY, 20_000, 'self_only_64'), (55, FAMILY, 20_000, 'family_55')):
            with self.subTest(case=label):
                self.assertEqual(told(alone(age, request, coverage)), (h41.HAND[f'h45.{label}'], ABOVE))
        found = h41.plan(alone(54, 20_000))
        self.assertEqual([found.ledger(SAVED, year) for year in (2027, 2028)], [4_500, 5_500])
        # The age is that of the owner, not of the other person.
        self.assertEqual([told(pair(ages, 20_000, FAMILY, owner))[0] for ages, owner in (((40, 60), 1), ((40, 60), 2), ((60, 40), 1), ((60, 40), 2))],
                         ['9000 / 11000', '10000 / 10000', '10000 / 10000', '9000 / 11000'])

    def test_at_the_limit(self) -> None:
        """A request at the limit is saved whole, and of a request above it only the part above stays in pay."""
        self.assertEqual([told(alone(36, request)) for request in (0, 4_499.5, 4_500, 4_501)],
                         [('0 / 0', NOT_SAVING), ('4499.5 / 0', WITHIN), ('4500 / 0', WITHIN), ('4500 / 1', ABOVE)])
        # Half a cent or less is no excess and no saving.
        self.assertEqual([facts.HsaSaving(*amounts).status for amounts in ((4_500, 0.005), (4_500, 0.0051), (3.6e-12, 0), (0, 3.6e-12), (0.006, 0))],
                         [WITHIN, ABOVE, NOT_SAVING, NOT_SAVING, WITHIN])

    def test_pay_that_is_left(self) -> None:
        """Pay left after 401(k) saving limits the request first. What pay cannot meet is no excess."""
        self.assertEqual(told(alone(40, 20_000, salary=23_000, saving=20_000)), (h41.HAND['h45.pay_left_3000'], WITHIN))
        self.assertEqual(told(alone(40, 20_000, salary=20_000, saving=20_000)), ('0 / 0', NOT_SAVING))
        self.assertEqual(told(alone(40, 20_000, salary=0)), ('0 / 0', NOT_SAVING))
        self.assertEqual(told(alone(40, 20_000, r10=40)), ('0 / 0', NOT_SAVING))
        # 4,600 of pay is left: the limit is 4,500.
        self.assertEqual(told(alone(40, 20_000, salary=24_600, saving=20_000)), ('4500 / 100', ABOVE))

    def test_medicare_year(self) -> None:
        """Nothing is saved from the year the owner reaches Medicare age on: 65 with yearly budgets, the entered age with costs by person."""
        self.assertEqual(told(alone(65, 20_000)), (h41.HAND['h45.self_only_65'], AT_MEDICARE))
        found = h41.plan(alone(63, 20_000))
        self.assertEqual([words(found, year) for year in (2027, 2028, 2029)], [h41.HAND['h45.self_only_64']] * 2 + [h41.HAND['h45.self_only_65']])
        self.assertEqual(told(alone(66, 20_000, r104=67, **BY_PERSON)), (h41.HAND['h45.medicare_age_entered_67'], ABOVE))
        self.assertEqual(told(alone(67, 20_000, r104=67, **BY_PERSON)), ('0 / 20000', AT_MEDICARE))
        self.assertEqual(told(alone(75, 20_000, r104=126, **BY_PERSON)), ('5500 / 14500', ABOVE))
        # With yearly budgets the entered ages decide on nothing.
        self.assertEqual(told(alone(66, 20_000, r104=126))[1], AT_MEDICARE)
        # The owner's age and entry count, whoever owns the account.
        for ages, owner, rows, expected in (
                ((40, 65), 1, {}, ABOVE), ((40, 65), 2, {}, AT_MEDICARE), ((65, 40), 1, {}, AT_MEDICARE), ((65, 40), 2, {}, ABOVE),
                ((40, 70), 2, {**BY_PERSON, 'r104': 30, 'r105': 71}, ABOVE), ((40, 70), 2, {**BY_PERSON, 'r104': 126, 'r105': 70}, AT_MEDICARE),
                ((70, 40), 1, {**BY_PERSON, 'r104': 71, 'r105': 30}, ABOVE), ((70, 40), 1, {**BY_PERSON, 'r104': 70, 'r105': 126}, AT_MEDICARE)):
            with self.subTest(ages=ages, owner=owner, rows=rows):
                self.assertEqual(told(pair(ages, 20_000, FAMILY, owner, **rows))[1], expected)

    def test_blank_coverage_disclosed(self) -> None:
        """A blank is family while both live and self-only otherwise, and each year that saves on it says so."""
        self.assertEqual(told(pair((40, 40), 20_000, None)), (h41.HAND['h45.blank_joint'], ABOVE + ASSUMED))
        self.assertEqual(told(alone(40, 20_000, None)), (h41.HAND['h45.blank_survivor'], ABOVE + ASSUMED))
        self.assertEqual(told(alone(40, 4_000, None)), ('4000 / 0', WITHIN + ASSUMED))
        found = h41.plan(pair((40, 40), 20_000, None, r54=41))
        self.assertEqual([words(found, year) for year in (2028, 2029)], [h41.HAND['h45.blank_joint'], h41.HAND['h45.blank_survivor']])
        # Without a request, in retirement and from Medicare age on no coverage decides on anything.
        self.assertEqual([statuses(plan)[0] for plan in (alone(40, 0, None), alone(40, 5_000, None, r10=40), alone(65, 5_000, None),
                                                         alone(40, 5_000, None, salary=0))], [NOT_SAVING, NOT_SAVING, AT_MEDICARE, NOT_SAVING])

    def test_typed_coverage_is_never_changed(self) -> None:
        """Typed family coverage stays family for a Single plan and in the years of a survivor, and typed self-only stays so for a couple."""
        self.assertEqual(told(alone(36, 20_000, FAMILY)), ('9000 / 11000', ABOVE))
        for coverage, limit in ((SELF_ONLY, 4_500), (FAMILY, 9_000)):
            found = h41.plan(pair((40, 40), 20_000, coverage, r54=41))
            self.assertEqual([found.ledger(SAVED, year) for year in c1.years(found)], [limit] * 4)
            self.assertEqual({found.ledger(STATUS, year) for year in c1.years(found)}, {ABOVE})

    def test_a_survivor_does_not_save_to_the_account_of_the_spouse(self) -> None:
        """A spouse who owned the account dies in 2028: from 2029 on nothing is saved, with yearly budgets and with costs by person.

        Costs by person had this right before. With yearly budgets a survivor went on saving.
        """
        for mode, rows in (('yearly', {}), ('by person', {**BY_PERSON, 'r104': 65, 'r105': 65}), ('by person, never', {**BY_PERSON, 'r104': 126, 'r105': 126})):
            for coverage, said in ((FAMILY, WITHIN), (None, WITHIN + ASSUMED)):
                with self.subTest(mode=mode, coverage=coverage):
                    found = h41.plan(pair((40, 40), 4_000, coverage, 2, r54=41, **rows))
                    self.assertEqual([found.ledger('projection.household_profile', year) for year in (2028, 2029)], ['Joint', 'Survivor'])
                    self.assertEqual([(words(found, year), found.ledger(STATUS, year)) for year in c1.years(found)],
                                     [('4000 / 0', said)] * 2 + [('0 / 4000', AFTER_DEATH)] * 2)
                    # A survivor who owns the account goes on.
                    own = h41.plan(pair((40, 40), 4_000, coverage, 1, r54=41, **rows))
                    self.assertEqual([(words(own, year), own.ledger(STATUS, year)) for year in c1.years(own)], [('4000 / 0', said)] * 4)
        self.assertEqual(told(pair((40, 40), 20_000, None, 2, r54=39)), (h41.HAND['h45.owner_died'], AFTER_DEATH))
        self.assertEqual(h41.HAND['h45.owner_died'], h41.HAND['h45.inherited'])
        # Death is named before Medicare age, whatever the ages.
        self.assertEqual(told(pair((66, 70), 20_000, None, 2, r54=65)), ('0 / 20000', AFTER_DEATH))

    def test_index(self) -> None:
        """Both limits rise with prices in whole steps of 50, rounded down, and never fall. The 1,000 from 55 on does not move."""
        held = alone(56, 20_000, FAMILY)
        # The law rounds to the nearest 50: 1.0196 would give 4,600 and 9,200.
        for growth, expected in ((1.0111, (4_500, 9_050)), (1.0112, (4_550, 9_100)), (1.0196, (4_550, 9_150)), (1.1, (4_950, 9_900))):
            with self.subTest(growth=growth):
                years = facts.plan_facts(held, (0.0, growth - 1, 0.0, 0.0)).years
                found = [year.contribution_limits for year in years]
                self.assertEqual([(now.hsa_self_only, now.hsa_family) for now in found], [(4_500, 9_000), *[expected] * 3])
                self.assertEqual({now.hsa_catch_up for now in found}, {1_000})
                self.assertEqual([year.hsa_contribution for year in years], [10_000, *[expected[1] + 1_000] * 3])
        self.assertEqual(f'{years[1].hsa_contribution:g}', h41.HAND['h45.family_55_at_1.1'])
        fallen = facts.plan_facts(held, (0.0, 0.1, 0.9 / 1.1 - 1, 0.0)).years
        self.assertEqual([year.contribution_limits.hsa_family for year in fallen], [9_000, 9_900, 9_900, 9_900])
        # Without inflation of prices the figures of 2027 stay.
        self.assertEqual({year.contribution_limits.hsa_family for year in facts.plan_facts(held).years}, {9_000})

    def test_replace_the_estimate(self) -> None:
        """The coverage that a blank stands for, typed in, gives every figure by hex and another fingerprint, so older results are stale."""
        couple = {137: 'Joint', 9: 1991, 54: 90, h41.EARNERS: 2, h41.SHARE: 0.5}
        for others, typed_as in (({}, SELF_ONLY), (couple, FAMILY)):
            entries = {8: 1991, h41.SALARY: 200_000, h41.REQUEST: 0, REQUEST: 12_000, OWNER: 1, **others}
            blank, typed = h5b.entered({**entries, COVERAGE: None}), h5b.entered({**entries, COVERAGE: typed_as})
            with self.subTest(typed=typed_as):
                self.assertNotEqual(blank.digest, typed.digest)
                self.assertEqual(h5b.entered({**entries, COVERAGE: None}).digest, blank.digest)
                assumed, exact = h41.plan(blank), h41.plan(typed)
                self.assertEqual(assumed.figures, exact.figures)
                differ = {place for place, value in assumed.view.values.items() if value != exact.view.values[place]}
                self.assertEqual({(sheet, column) for sheet, _, column in differ}, {('Projection', ledger.BY_NAME[STATUS].column)})
                working = [year for year in c1.years(exact) if exact.ledger(SAVED, year)]
                self.assertEqual(len(differ), len(working))
                self.assertEqual({(assumed.ledger(STATUS, year), exact.ledger(STATUS, year)) for year in working}, {(ABOVE + ASSUMED, ABOVE)})

    def test_excess_is_taxed_pay(self) -> None:
        """What is not saved is pay: the plan is that of a request at the limit, taxed once, spent or saved."""
        cases = {'saves': (alone(36, 10_250), 4_500), 'family': (pair((40, 40), 20_000, None), 9_000), 'at 65': (alone(65, 10_250), 0),
                 # Spending needs brokerage sales in every year: the smallest sale is that of the smaller request.
                 'sells': (alone(36, 10_250, r36=95_000, r25=800_000, r51=200_000), 4_500)}
        for name, (held, limit) in cases.items():
            with self.subTest(case=name):
                over, at = h41.plan(held), h41.plan(h5b.changed(held, {REQUEST: limit}))
                self.assertEqual({place for place, value in over.view.values.items() if value != at.view.values[place]},
                                 {('Projection', year - 2021, ledger.BY_NAME[field].column) for year in c1.years(over) for field in (EXCESS, STATUS)})
        self.assertGreater(min(h41.plan(cases['sells'][0]).ledger(h41.SALE, year) for year in range(2027, 2031)), 1_000)

    def test_a_limit_not_reached_is_bit_for_bit(self) -> None:
        """Where no limit binds every figure is the one without limits, by hex, and nothing is ever a tiny negative number."""
        for name in ('texas-example', 'mo-joint', 'x-fl-joint-sepp-spouse-owner', 'x-fl-joint-hsa-limit-aca', 'audit-edge-pay', 'audit-claim-employed62'):
            held = python_baseline_model.inputs(baseline.read(name))
            with self.subTest(plan=name):
                now, free = h41.plan(held), h41.plan(h41.with_sources(held, NO_LIMITS))
                self.assertEqual(now.figures, free.figures)
                self.assertEqual({now.ledger(EXCESS, year) for year in c1.years(now) if now.ledger(STATUS, year) != AT_MEDICARE}, {0})
        for asked, salary, saving, share in itertools.product((0, 0.1, 3_333.33, 4_400.01), (180_000, 26_000.37), (0, 25_999.99, 77_777.77), (0.3, 0.7)):
            held = pair((40, 57), asked, None, salary=salary, saving=saving, r14=0.025, r126=share)
            for period in facts.plan_facts(held).years:
                self.assertEqual(period.hsa_contribution, min(max(0, period.wages - period.deferral), asked * period.cpi))
            self.assertGreaterEqual(min(h41.plan(held).ledger(EXCESS, year) for year in range(2027, 2031)), 0)

    def test_every_kind_of_household(self) -> None:
        """Ages, coverage, owners, deaths, modes, requests and prices together: every year is the reference's."""
        seen: set[str] = set()
        for age, coverage, asked, inflation, mode in itertools.product(
                (52, 63, 66), (None, SELF_ONLY, FAMILY), (4_000, 12_000), (-0.01, 0.04), ({}, {**BY_PERSON, 'r104': 66, 'r105': 126})):
            for held in (alone(age, asked, coverage, r14=inflation, r13=0.02, **mode),
                         pair((age, 53), asked, coverage, 1, r14=inflation, r54=age + 1, **mode),
                         pair((age, 63), asked, coverage, 2, 40_000, 36_000, r14=inflation, r54=age + 1, **mode),
                         pair((age, 58), asked, coverage, 2, r14=inflation, r11=1, r10=age + 2, **mode)):
                with self.subTest(age=age, coverage=coverage, asked=asked, inflation=inflation, mode=len(mode), household=held.values[137]):
                    found = h41.plan(held)
                    self.assertEqual(off(held, found), {})
                    seen |= {found.ledger(STATUS, year) for year in c1.years(found)}
        self.assertEqual(seen, {NOT_SAVING, WITHIN, ABOVE, WITHIN + ASSUMED, ABOVE + ASSUMED, AT_MEDICARE, AFTER_DEATH})


class Together(unittest.TestCase):
    """The rule beside the ones it meets: 401(k) saving, sales, what the account pays, its transfer and a Missouri return."""

    def test_the_401k_excess_is_pay_an_hsa_can_take(self) -> None:
        """Pay of 32,000 and a 401(k) request of all of it: the 6,500 above that limit can be saved to the HSA, up to its own limit."""
        for coverage, expected in ((FAMILY, '6500 / 0'), (SELF_ONLY, '4500 / 2000')):
            found = h41.plan(alone(36, 10_000, coverage, salary=32_000, saving=32_000))
            self.assertEqual((h41.words(found), words(found)), ('25500 / 6500', expected))
            self.assertEqual(found.ledger('projection.federal_agi', 2027), {FAMILY: 0, SELF_ONLY: 2_000}[coverage])

    def test_the_capped_deposit_is_what_the_account_pays_from(self) -> None:
        """The last working year adds 4,500, not the 12,000 asked for, after the account has paid. The next year pays from that balance."""
        held = h5b.changed(alone(50, 12_000, r10=51, r31=1_000, r42=20_000, r43=20_000), {c1.BEFORE: 1})
        found, growth = h41.plan(held), facts.plan_facts(held).years[0].baseline[3]
        self.assertEqual((words(found), found.ledger(c1.PAID, 2027)), ('4500 / 7500', 0))
        balance = found.ledger(c1.BALANCE, 2027)
        self.assertAlmostEqual(balance, (1_000 + 4_500) * (1 + growth), places=6)
        self.assertEqual((found.ledger(c1.QUALIFIED, 2028), found.ledger(c1.PAID, 2028)), (20_000, balance))
        self.assertEqual((words(found, 2028), found.ledger(c1.BALANCE, 2028)), ('0 / 0', 0))

    def test_the_smallest_sale_is_found_again(self) -> None:
        """Pay above the limit is taxed and then spent before anything is sold, so the sale is smaller and still the smallest."""
        held = alone(36, 10_250, r36=95_000, r25=800_000, r51=200_000)
        limited, free = h41.plan(held), h41.plan(h41.with_sources(held, NO_LIMITS))
        for year in range(2027, 2031):
            with self.subTest(year=year):
                sales = [found.ledger(h41.SALE, year) for found in (limited, free)]
                self.assertLess(sales[0], sales[1] - 3_000)
                for found in (limited, free):
                    # Sales are in whole dollars, so less than one is left over.
                    self.assertEqual(found.ledger(c1.GAP, year), 0)
                    self.assertLess(found.ledger('projection.taxable_savings_deposited', year), 1)

    def test_an_account_of_the_spouse_after_their_death(self) -> None:
        """The survivor's account pays their care in retirement, but takes no saving in the years they still work."""
        for mode in ({'r42': 6_000, 'r43': 8_000}, {**BY_PERSON, 'r104': 65, 'r105': 65, 'r112': 6_000, 'r113': 6_000}):
            held = h5b.changed(pair((60, 60), 4_000, None, 2, r54=60, r10=61, r31=10_000, r57=0.6, **mode), {c1.BEFORE: 1, c1.WITH_MEDICARE: 1})
            found = h41.plan(held)
            with self.subTest(by_person=101 in held.values and held.values[101]):
                self.assertEqual([found.ledger('projection.household_profile', year) for year in (2027, 2028)], ['Joint', 'Survivor'])
                self.assertEqual([found.ledger(STATUS, year) for year in (2027, 2028)], [WITHIN + ASSUMED, NOT_SAVING])
                self.assertGreater(found.ledger(c1.PAID, 2028), 0)
            held = h5b.changed(held, {10: 62})
            found = h41.plan(held)
            self.assertEqual([(words(found, year), found.ledger(STATUS, year)) for year in (2028, 2029)], [('0 / 4000', AFTER_DEATH), ('0 / 0', NOT_SAVING)])
            self.assertGreater(found.ledger(c1.PAID, 2029), found.ledger(c1.PAID, 2028))

    def test_missouri_takes_the_capped_amount_from_its_owner(self) -> None:
        """Of 12,000 asked for, 9,000 comes off the pay of the owner, who earns 20,000 of 200,000 and saves 2,000 to a 401(k).

        The return takes each income as a whole percent, so the owner's is small enough for the low brackets to show the split.
        """
        for share, owner, own in ((0.9, 2, (162_000, 9_000)), (0.1, 1, (9_000, 162_000))):
            held = h43.missouri(share, 20_000, 12_000, owner)
            with self.subTest(owner=owner):
                self.assertEqual(tuple(round(amount, 6) for amount in h43.own_amounts(held)), own)
                found = h41.plan(held)
                self.assertEqual(found.ledger(h43.STATE_AGI, 2027), sum(own))
                tax = found.ledger(h43.STATE_TAX, 2027)
                self.assertAlmostEqual(tax, h43.missouri_tax_of(found, own), places=6)
                # Split by the share of pay, or taken from the other person, it is another tax.
                for other in ((171_000 * share, 171_000 * (1 - share)), (180_000 * share - 9_000 * (owner == 2), 180_000 * (1 - share) - 9_000 * (owner == 1))):
                    self.assertGreater(abs(tax - h43.missouri_tax_of(found, other)), 10)

    def test_the_other_limits_keep_their_answers(self) -> None:
        """The HSA takes nothing from the 401(k) saving, the employer's money or their limits."""
        for request in (0, 20_000):
            held = pair((55, 61), request, None, salary=300_000, saving=90_000, r33=130_000, r14=0.03)
            found = h41.plan(held)
            self.assertEqual((h41.off(held, found), h43.off(held, found)), ({}, {}))


# The reader's words for a figure that cannot be used, by cell. The last step belongs to both limits; the catch-up has none.
UNUSABLE: tuple[tuple[str, Any, str], ...] = tuple(
    (cell, value, said) for cell in (*FIGURES, STEP)
    for value, said in ((None, h41.MISSING), ('4500', h41.MISSING), (0, h41.NOT_POSITIVE), (-500, h41.NOT_POSITIVE)))
# Several such figures at once, and the one that is named: every amount comes before the first step.
FIRST_OF: tuple[tuple[Mapping[str, Any], str], ...] = (
    ({'C420': 0, 'B421': None}, f'Tax_Tables!C420 {h41.NOT_POSITIVE}'), ({'C417': None, 'C418': 0}, f'Tax_Tables!C417 {h41.MISSING}'),
    ({'C419': 0, 'C418': None}, f'Tax_Tables!C418 {h41.MISSING}'), ({'B423': 0, STEP: None}, f'Tax_Tables!B423 {h41.NOT_POSITIVE}'),
    ({STEP: 0, 'C420': None}, f'Tax_Tables!C420 {h41.MISSING}'))
ASKED = 'Enter 1 or 2 on Plan Inputs row 37, or leave it blank'
WRONG_COVERAGE: tuple[Any, ...] = ('two', '2', '#N/A', True, 0, 3, 1.5, -1)
# A working person and a working couple of 40 in 2027 that save to an HSA, by Inputs row. Rows 8 and 9 hold birth years.
PERSON: Mapping[int, Any] = {8: 1987, 10: 60, 53: 90, 137: 'Single', h41.EARNERS: 1, h41.SALARY: 98_325, h41.REQUEST: 0, REQUEST: 10_000,
                             OPENING_HSA: 0, OWNER: 1, MODE: 0}
COUPLE: Mapping[int, Any] = {**PERSON, 9: 1987, 54: 90, 137: 'Joint'}


class Table(unittest.TestCase):
    """The figures on ``Tax_Tables``, the row of the coverage, and what is said of an entry that cannot be used."""

    def test_the_figures_are_the_published_ones(self) -> None:
        """The block holds the figures that the contribution policy keeps in cents, and its notes say how they are used."""
        block, published = law_sources.BLOCKS['contribution_limits'], published_limits(2027)
        self.assertEqual([block.figures[cell] for cell in (*FIGURES, STEP)],
                         [published.hsa_self_only_cents / 100, published.hsa_family_cents / 100, 1_000, 50])
        notes = ' '.join(block.notes)
        self.assertNotIn('No rule uses the HSA limits', notes)
        for said in ('the HSA limits', 'nearest', 'The HSA catch-up is not indexed.'):
            self.assertIn(said, notes)

    def test_a_figure_that_cannot_be_used_is_refused(self) -> None:
        """A blank, a text and a figure that is not above 0 stop every plan and name the cell, with a saver or without one."""
        for held in (alone(36, 10_250), h41.earner(36, 98_325, 0), c1.household(1960)):
            for cell, figure, said in UNUSABLE:
                with self.subTest(cell=cell, figure=figure), self.assertRaisesRegex(ValueError, f'^{re.escape(f"Tax_Tables!{cell} {said}")}$'):
                    c1.model(h41.with_sources(held, {cell: figure}))
            for figures, said in FIRST_OF:
                with self.subTest(figures=figures), self.assertRaisesRegex(ValueError, f'^{re.escape(said)}$'):
                    c1.model(h41.with_sources(held, figures))

    def test_the_reference_figures_change_nothing(self) -> None:
        """No year reads the 2026 column, and it may be blank."""
        held = alone(56, 12_000, FAMILY, r14=0.025)
        for figure in (None, 1.0):
            self.assertEqual(h41.plan(h41.with_sources(held, {'B418': figure, 'B419': figure, 'B420': figure})).view.values, h41.plan(held).view.values)

    def test_the_coverage_is_checked(self) -> None:
        """The row takes a blank, 1 and 2, and refuses anything else by its cell, for a person and for a couple, in both healthcare modes."""
        for entries in (PERSON, COUPLE, {**COUPLE, MODE: 1, 102: 3, 103: 3, 104: 65, 105: 65}):
            for value in (None, '', 1, 2):
                self.assertEqual(h5b.said({**entries, COVERAGE: value}), '')
            for value in WRONG_COVERAGE:
                with self.subTest(household=entries[137], mode=entries[MODE], value=value):
                    self.assertEqual(h5b.said({**entries, COVERAGE: value}), f'{h5b.place(COVERAGE)}: {ASKED}.')

    def test_the_other_entries_are_checked(self) -> None:
        """The request, the balance and the owner of the account refuse a blank, a text, TRUE, an error and an entry out of range by their cell."""
        self.assertEqual([h5b.said(entries) for entries in (PERSON, COUPLE, {**COUPLE, OWNER: 2})], [''] * 3)
        amounts, owners = (None, 'much', True, '#N/A', -1, 1e13), (None, 'two', True, '#N/A', 0, 3, 1.5)
        for entries, (row, wrong) in itertools.product((PERSON, COUPLE), ((REQUEST, amounts), (OPENING_HSA, amounts), (OWNER, owners))):
            for value in wrong:
                with self.subTest(household=entries[137], row=row, value=value):
                    with self.assertRaises((ScenarioError, InputAboveCap)) as refused:
                        h5b.entered({**entries, row: value})
                    self.assertRegex(str(refused.exception), rf'{re.escape(h5b.place(row))}\b|Inputs![BD]{row}\b')

    def test_the_row_says_what_a_blank_does(self) -> None:
        """The row is in use, and its note says what is entered and what a blank stands for."""
        self.assertEqual([entry.used for entry in input_order.STAGED if entry.row == COVERAGE], [True])
        literals, line = chain.now('literals')[input_order.SHEET], input_order.ROWS[COVERAGE]
        for said in ('1 = self-only', '2 = family', 'Blank'):
            self.assertIn(said, literals[f'G{line}'][''])
        self.assertNotIn(f'H{line}', literals)


# The entries the notice reads, by row of Inputs, where rows 8 and 9 hold ages in the opening year. The last working year is 2038.
SAVES: Mapping[int, Any] = {8: 40, 9: 42, 10: 53, 12: 200_000, 13: 0.03, REQUEST: 9_000, 53: 90, 54: 90, MODE: 0, 104: 65, 105: 65, OWNER: 1,
                            130: 2026, 137: 'Joint', COVERAGE: None}
FOR_A_COUPLE = ('HSA coverage type is not entered. This plan assumes family coverage while you are both living and self-only after a death, '
                'for {} HSA, {}.')
# Saving to an account of the spouse ends with their death, so no year of it has self-only coverage.
FOR_THE_SPOUSE = 'HSA coverage type is not entered. This plan assumes family coverage while you are both living, for {} HSA, {}.'
FOR_ONE = 'HSA coverage type is not entered. This plan assumes self-only coverage for {} HSA, {}.'
# What differs from SAVES, and whose account and which years a person is told of. Nothing where no estimate decides on anything.
TOLD: tuple[tuple[Mapping[int, Any], str, str], ...] = (
    ({}, 'your', '2027-2038'), ({OWNER: 2}, "your spouse's", '2027-2038'), ({137: 'Single'}, 'your', '2027-2038'),
    ({137: 'Single', 9: '', 54: ''}, 'your', '2027-2038'), ({COVERAGE: 1}, '', ''), ({COVERAGE: 2}, '', ''),
    ({REQUEST: 0}, '', ''), ({REQUEST: 0.01}, 'your', '2027-2038'), ({12: 0}, '', ''), ({13: -1}, '', ''),
    # One year alone, and none: the first plan year is that of 41.
    ({10: 42}, 'your', '2027'), ({10: 41}, '', ''), ({53: 41}, 'your', '2027'), ({53: 40}, '', ''), ({53: 45}, 'your', '2027-2031'),
    # A spouse who owns the account lives through row 54 of the primary's ages. Their death changes nothing for an account of the primary.
    ({54: 43, OWNER: 2}, "your spouse's", '2027-2029'), ({54: 41, OWNER: 2}, "your spouse's", '2027'), ({54: 40, OWNER: 2}, '', ''),
    ({54: 43}, 'your', '2027-2038'),
    # Yearly budgets stop at 65: the primary at 65 in 2027, 2028 and 2030, and a spouse who is older.
    ({8: 64, 10: 70}, '', ''), ({8: 63, 10: 70}, 'your', '2027'), ({8: 61, 10: 70}, 'your', '2027-2029'),
    ({8: 61, 9: 63, 10: 70, OWNER: 2}, "your spouse's", '2027'), ({8: 61, 9: 64, 10: 70, OWNER: 2}, '', ''), ({8: 61, 10: 70, 104: 126}, 'your', '2027-2029'),
    # Costs by person stop at the entered age, and 126 is never.
    ({8: 61, 10: 70, MODE: 1, 104: 67}, 'your', '2027-2031'), ({8: 61, 10: 70, MODE: 1, 104: 126, 105: 30}, 'your', '2027-2034'),
    ({8: 61, 9: 60, 10: 70, MODE: 1, 104: 30, 105: 66, OWNER: 2}, "your spouse's", '2027-2031'), ({8: 61, 10: 70, MODE: 1, 104: 62}, '', ''),
    ({8: 61, 9: 60, 10: 70, MODE: 1, 104: 30, 105: 126, OWNER: 2}, "your spouse's", '2027-2034'),
    ({130: 2030}, 'your', '2031-2042'),
    # Whatever stands in a cell the plan does not use changes nothing: a spouse's in a Single plan, a Medicare age with yearly budgets.
    *(({137: 'Single', 9: junk, 54: junk, 104: junk, 105: junk}, 'your', '2027-2038') for junk in ('x', '=1/0', '')),
    *(({137: 'Single', 9: junk, 54: junk, 105: junk, MODE: 1, 104: 44}, 'your', '2027-2029') for junk in ('x', '=1/0', '')),
    *(({104: junk, 105: junk}, 'your', '2027-2038') for junk in ('x', '=1/0', '')),
    # Costs by person ask for the entry of both people, but only the owner's decides.
    ({MODE: 1, 104: 44, 105: '=1/0'}, 'your', '2027-2029'), ({MODE: 1, 104: '=1/0', 105: 46, OWNER: 2}, "your spouse's", '2027-2029'),
    # No other entry of the plan is read.
    ({row: '=1/0' for row in (11, 31, 32, 33, 36, 37, 102, 106, 126, 144, 145, 152, 153)}, 'your', '2027-2038'),
)
# Entries that are not valid, with which the notice waits.
BROKEN: tuple[Mapping[int, Any], ...] = (
    {12: 'x'}, {12: '=1/0'}, {8: 'x'}, {9: ''}, {54: ''}, {137: '=1/0'}, {REQUEST: '=1/0'}, {REQUEST: ''}, {53: ''}, {OWNER: ''}, {OWNER: '=1/0'},
    {MODE: '=1/0'}, {MODE: 1, 104: ''}, {MODE: 1, 104: '=1/0'}, {MODE: 1, OWNER: 2, 105: 'x'}, {COVERAGE: '=1/0'}, {COVERAGE: 'x'})


def said_of(changes: Mapping[int, Any], whose: str, when: str) -> str:
    """Return the notice typed above for such a plan."""
    if not when:
        return ''
    single, spouse_owns = changes.get(137) == 'Single', changes.get(OWNER) == 2
    return (FOR_ONE if single else FOR_THE_SPOUSE if spouse_owns else FOR_A_COUPLE).format(whose, when)


def coverage_of(values: Mapping[int, Any]) -> plan_notices.Coverage:
    """Return the facts of the notice from the rows of Inputs."""
    joint = values[137] == 'Joint'
    place = int(joint and values[OWNER] == 2)
    return plan_notices.Coverage(
        opening=values[130], age=values[8], owner_age=values[8 + place], retires=values[10], last_age=values[53],
        survives=values[54] if joint else 0, joint=joint, spouse_owns=bool(place), medicare_age=values[MEDICARE[place]] if values[MODE] else 65,
        salary=values[12], growth=values[13], request=values[REQUEST], entered=values[COVERAGE])


class Notice(unittest.TestCase):
    """What a person is told of the estimate, and where."""

    def test_the_words(self) -> None:
        """Each plan whose estimate counts has the sentence typed here, with whose account and which years. No other plan has one."""
        for changes, whose, when in TOLD:
            with self.subTest(changes=changes):
                facts_, expected = coverage_of({**SAVES, **changes}), said_of(changes, whose, when)
                self.assertEqual((plan_notices.coverage_text(facts_), plan_notices.coverage_estimates(facts_)), (expected, int(bool(expected))))

    def test_the_notice_and_the_status_agree(self) -> None:
        """The years of the notice are those whose status says that the coverage is assumed, in plans whose pay leaves some to save.

        The notice shows when the person may save. It does not look at pay that 401(k) saving uses up, so there the last plan has it alone.
        """
        seen = 0
        for ages, owner, alive, retires, request, coverage, mode in itertools.product(
                ((40, 64), (63, 40), (64, 66), (62, 63)), (1, 2), (0, 1, 5), (1, 2, 4), (0, 6_000), (None, FAMILY), ({}, {**BY_PERSON, 'r104': 64, 'r105': 126})):
            held = pair(ages, request, coverage, owner, r54=ages[0] - 1 + alive, r10=ages[0] + retires, **mode)
            found = h41.plan(held)
            assumed = [year for year in c1.years(found) if found.ledger(STATUS, year).endswith(ASSUMED)]
            years = coverage_of(held.values).span
            with self.subTest(ages=ages, owner=owner, alive=alive, retires=retires, request=request, coverage=coverage, mode=len(mode)):
                self.assertEqual(list(range(years[0], years[1] + 1)) if years else [], assumed)
            seen += bool(assumed)
        self.assertGreater(seen, 40)
        for held in (alone(40, 6_000, None), alone(40, 6_000), alone(64, 6_000, None), alone(66, 6_000, None)):
            self.assertEqual(plan_notices.coverage_estimates(coverage_of(held.values)), int(statuses(held)[0].endswith(ASSUMED)))
        used_up = alone(40, 6_000, None, salary=20_000, saving=20_000)
        self.assertEqual((plan_notices.coverage_estimates(coverage_of(used_up.values)), statuses(used_up)[0]), (1, NOT_SAVING))

    def test_where_it_is_shown(self) -> None:
        """The sentence stands beside its row before any calculation, and on the three report pages and in the count."""
        build = chain.now('formulas')
        beside = build[input_order.SHEET]
        self.assertEqual(beside[f'H{input_order.ROWS[COVERAGE]}'][''], 'Inputs!B156')
        for sheet, cell in (('Summary', 'B14'), ('Annual Detail', 'B4'), ('Risk Results', 'B5')):
            self.assertIn('Inputs!$B$160', build[sheet][cell][''])
        self.assertEqual(build['Inputs']['F160'][''], 'TRIM(B155&" "&B156&" "&B157&" "&B158&" "&B159)')
        self.assertIn('Inputs!C160', beside['A3'][''])
        self.assertIn(',C156', build['Inputs']['C160'][''])
        for place, text in plan_notices.cells().items():
            if text.startswith('='):
                self.assertEqual(build['Inputs'][place][''], text[1:])
                self.assertLessEqual(max(map(len, re.findall(r'"([^"]*)"', text)), default=0), 255)


class Written(unittest.TestCase):
    """The five ledger fields the unit fills, in the Python view."""

    def test_the_fields_are_written(self) -> None:
        """Each year has the excess, the status and the limits. The opening row and a retired year save nothing."""
        self.assertFalse(FILLED & set(ledger.STAGED))
        found = h41.plan(alone(40, 6_000, None, r10=42, r14=0.04))
        self.assertEqual([(found.ledger(EXCESS, year), found.ledger(STATUS, year)) for year in (2026, 2027, 2029, 2030)],
                         [(0, NOT_SAVING), (1_740, ABOVE + ASSUMED), (0, NOT_SAVING), (0, NOT_SAVING)])
        # 1.04, 1.0816 and 1.124864 times 4,500 and 9,000, in steps of 50 rounded down.
        self.assertEqual([tuple(found.ledger(field, year) for field in LIMITS) for year in range(2026, 2031)],
                         [(None,) * 3, (4_500, 9_000, 1_000), (4_650, 9_350, 1_000), (4_850, 9_700, 1_000), (5_050, 10_100, 1_000)])


def cases() -> dict[str, PlanInputs]:
    """Return the plans both engines price: each worked case, blanks, ages, owners, both modes, survivors, prices, sales and recorded plans."""
    by_person = {**BY_PERSON, 'r104': 67, 'r105': 126}
    return {
        'h45-single': alone(36, 10_250), 'h45-blank': alone(54, 10_250.37, None, r14=0.0196), 'h45-family': alone(55, 20_000, FAMILY, r14=0.1),
        'h45-at': alone(36, 4_500), 'h45-one-over': alone(36, 4_501), 'h45-idle': alone(36, 0, None), 'h45-to-65': alone(63, 20_000, None, r14=0.03),
        'h45-little-pay': alone(40, 20_000, None, salary=23_000, saving=20_000), 'h45-401k-excess': alone(36, 10_000, FAMILY, salary=32_000, saving=32_000),
        'h45-by-person': alone(66, 20_000, None, r14=0.025, **by_person), 'h45-joint': pair((40, 55), 20_000, None, 2, r14=0.025),
        'h45-survivor': pair((40, 40), 20_000, None, r54=41, r14=0.04), 'h45-owner-dies': pair((40, 60), 4_000, None, 2, r54=41, r14=0.04),
        'h45-owner-dies-by-person': pair((63, 60), 14_000, FAMILY, 2, r54=64, **by_person), 'h45-prices-fall': pair((58, 58), 20_000, SELF_ONLY, r14=-0.1),
        'h45-never': pair((66, 70), 12_000, None, 2, **by_person), 'h45-dust': pair((36, 40), 12_000.01, None, salary=51_000.37, saving=77_777.77, r126=0.35),
        'h45-retires': h5b.changed(alone(50, 12_000, r10=51, r31=1_000, r42=20_000, r43=20_000, r14=0.025), {c1.BEFORE: 1}),
        'h45-missouri': h5b.changed(h43.missouri(0.1, 20_000, 12_000, 1), {COVERAGE: None}),
        'h45-sells': alone(36, 10_250, r36=95_000, r25=800_000, r51=200_000, r14=0.025),
        **{name: python_baseline_model.inputs(baseline.read(name))
           for name in ('audit-other-health', 'audit-age-excess', 'x-fl-joint-hsa-limit-aca', 'texas-example')},
    }


class SavedPlan(unittest.TestCase):
    """The Python reader of a saved workbook."""

    def test_a_year_with_a_limited_hsa_is_read(self) -> None:
        """A saved engine run is read with its limit and with the year of Medicare age. A saved request, or a dollar off, is refused."""
        column = ledger.BY_NAME[SAVED].column
        working = {8: 1990, 10: 65, REQUEST: 6_000}
        for entries, saved in ((working, [4_500, 4_600, 4_700]), ({**working, COVERAGE: FAMILY, REQUEST: 12_000}, [9_000, 9_200, 9_450]),
                               ({**working, 8: 1963, 10: 70}, [5_500, 0, 0])):
            with self.subTest(entries=entries):
                found, read = h41.read_back(entries)
                self.assertEqual([year.projection[column] for year in read.years], [found.ledger(SAVED, year) for year in c1.years(found)])
                self.assertEqual([year.projection[column] for year in read.years[:3]], saved)
        for row, figure in ((6, 6_150), (6, 4_501)):
            with self.subTest(figure=figure), self.assertRaisesRegex(ScenarioError, f'^Projection!{column}{row}: saved calculation differs'):
                h41.read_back(working, {'Projection': {f'{column}{row}': figure}})


class InCalc(written_rows.LedgerInCalc):
    """The rule in the VBA engine, the check of its sheet reader and the formulas of the notice, in LibreOffice."""

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every ledger value of each case is Python's by hex, with the unused rows filled in and the five new fields written."""
        numbers = {written_rows.NAMES.index(field) + 1: field for field in FILLED}
        for name, held in cases().items():
            joint = c1.JOINT_ENTRIES if held.values[137] == 'Joint' else {}
            entries = {row: value for row, value in {**c1.STAGED_ENTRIES, **joint}.items() if row not in (COVERAGE, *h41.PRIOR_WAGES)}
            with self.subTest(name=name):
                found = self.compare(name, h5b.changed(held, entries), (None,))
                self.assertEqual({field for number, field in numbers.items() if number not in {key[3] for key in found}}, set())

    def test_the_sheet_reader_names_the_cell(self) -> None:
        """The workbook's reader stops on a figure or a coverage that cannot be used, in Python's words."""
        probes = [reader.Probe(f'{cell}-{figure}', 'Tax_Tables', {cell: figure}, f'Tax_Tables!{cell} {said}', f'Tax_Tables!{cell} {said}')
                  for cell, figure, said in UNUSABLE if not isinstance(figure, str)]
        probes += [reader.Probe(f'text-{cell}', 'Tax_Tables', {cell: '4500'}, '', f'Expected a number at Tax_Tables!{cell}') for cell in (*FIGURES, STEP)]
        probes += [reader.Probe(f'first-of-{number}', 'Tax_Tables', dict(figures), said, said) for number, (figures, said) in enumerate(FIRST_OF)]
        probes += [reader.plan(f'coverage-{value}', {f'D{COVERAGE}': value}, '', ASKED) for value in ('two', 0, 3, 1.5)]
        live.exercise(engine_candidate_workbook.candidate(), self.folder.parent / 'refused', cases=probes)

    def test_the_formulas_agree_with_python(self) -> None:
        """The cells of the build give the notice, its count and the check of the row as Python does, and no notice for a wrong entry."""
        assert parity.SOFFICE is not None
        build, book = chain.now('formulas')['Inputs'], Workbook()
        plans = [*((changes, said_of(changes, whose, when)) for changes, whose, when in TOLD), *((changes, '') for changes in BROKEN)]
        for number, (changes, _) in enumerate(plans):
            sheet = book.create_sheet(f'Told {number}')
            for row, value in {**SAVES, **changes}.items():
                sheet[f'B{row}'] = '=""' if value in (None, '') else value
            for cell in ('D156', 'E156', 'B156', 'C156'):
                sheet[cell] = f'={build[cell][""]}'
        # Not TRUE: ISNUMBER takes it for the number 1 here, and refuses it in Excel. Table holds the reader's refusal of it.
        checks = [(who, value) for who in ('Single', 'Joint') for value in (None, 1, 2, 'two', '2', 0, 3, 1.5, -1, '=1/0')]
        # Each combination of the longest notes, laid out as Inputs has them: a page shows them in full or counts them.
        combined = list(h44.combinations())
        for number, (notes, used, _) in enumerate(combined):
            sheet = book.create_sheet(f'Page {number}')
            for entry, column, row in plan_notices.NOTES:
                sheet[f'{column}{row}'] = notes[entry] or '=""'
            sheet['B157'], sheet['C155'] = '=TRIM(F157&" "&G157)', used
            for cell in ('B160', 'C160', 'D160', 'E160', 'F160'):
                sheet[cell] = f'={build[cell][""]}'
        for number, (who, value) in enumerate(checks):
            sheet = book.create_sheet(f'Check {number}')
            sheet['B137'], sheet['B4'] = who, 1
            sheet[f'D{COVERAGE}'] = '=""' if value is None else value
            sheet[f'B{COVERAGE}'] = f'=INDEX($D{COVERAGE}:$F{COVERAGE},1,$B$4)'
            sheet[f'I{COVERAGE}'] = f'={build[f"I{COVERAGE}"][""]}'
        source, target = self.folder.parent / 'notices.xlsx', self.folder.parent / 'calculated-notices'
        book.save(source)
        target.mkdir()
        found = load_workbook(recalculate(source, target, self.folder.parent / 'notice-profile', parity.SOFFICE, 120), data_only=True)
        for number, (changes, expected) in enumerate(plans):
            with self.subTest(changes=changes):
                sheet = found[f'Told {number}']
                self.assertEqual((sheet['B156'].value or '', sheet['C156'].value), (expected, int(bool(expected))))
        for number, (_, _, expected) in enumerate(combined):
            with self.subTest(expected=expected):
                self.assertEqual(found[f'Page {number}']['B160'].value or '', expected)
        for number, (who, value) in enumerate(checks):
            with self.subTest(who=who, value=value):
                self.assertEqual(found[f'Check {number}'][f'I{COVERAGE}'].value, 'OK' if value in (None, 1, 2) else ASKED)


MOVED_PLANS = ('audit-other-health', 'audit-age-excess')


class Movement(chain.ChainTests):
    """What the unit moves: the two recorded plans that ask for more than the limit, in each of their 24 working years."""

    TASK = 'cp5-h4-5'
    MOVED = {
        'households': dict.fromkeys(MOVED_PLANS, 2027),
        'price_paths': dict.fromkeys(MOVED_PLANS),
        'checks': dict.fromkeys(('other/health', 'age/excess')),
    }
    # Both people are 36 in 2027, have self-only coverage by estimate and ask for 10,000 and 15,000 in prices of 2026, with inflation
    # of 2.5%. The first pays 22% of the 5,750 it no longer saves and keeps the rest. The second sold 14,170 before.
    CAUSES = (
        chain.Cause('households', 'audit-other-health', 'The limit of 2027', 2027, {EXCESS: 5_750, LIMITS[0]: 4_500, h41.SALE: 0}),
        chain.Cause('households', 'audit-age-excess', 'The limit of 2027', 2027, {EXCESS: 10_875, LIMITS[0]: 4_500, h41.SALE: 4_632}),
        # 1.025 ** 19 is 1.59865: 4,500 rises by 53 steps of 50, and 1,000 more is allowed from 55 on. The request is 10,000 x 1.025 ** 20.
        chain.Cause('households', 'audit-other-health', 'The first year of 55', 2046, {EXCESS: 8_236.16, LIMITS[0]: 7_150, LIMITS[2]: 1_000}))
    FACTS = frozenset(('hsa_contribution', 'primary_hsa_contribution', 'cash_income', 'contribution_limits'))
    # More pay is taxed, so the incomes that later surcharges test move too in both plans.
    FILLED = FILLED | {h5b.TESTED, h5b.TIERS[0]}
    EDITS = {
        'formulas': {
            'Annual Detail': ('B4',), 'Risk Results': ('B5',), 'Summary': ('B14',), 'Plan Inputs': ('A3', 'H37'),
            'Inputs': ('B156', 'C156', 'D156', 'E156', 'B160', 'C160', 'D160', 'E160', 'F160')},
        'literals': {
            'Inputs': ('A156', 'A160', 'G143'), 'Plan Inputs': ('G37', 'H37'), 'Projection': ('CK3', 'CK4', 'CP3'), 'Tax_Tables': ('A426', 'A427'),
            'Year_Policy': ('EU3', 'EV3', 'EW3')},
        'looks': dict.fromkeys(('Annual Detail', 'Projection', 'Risk Results', 'Summary', 'Tax_Tables', 'Year_Policy'), ('sheetData',)),
        'modules': {
            'EngineFactFields': ('(end)',),
            'EngineFacts': ('(declarations)', '(order)', 'ContributionLimits', 'HsaSaving', 'HsaStatus', 'YearCells'),
            'EngineKernel': ('EngineKernel_Policy',),
            'EngineLedger': ('DecisionRows', 'EngineLedger_PathInputs', 'EngineLedger_PolicyRow', 'OpeningRow', 'PostedAmounts', 'RowKinds'),
            'EngineLedgerFields': ('EngineLedgerFields_BlankStaged',),
            'EngineSheetRead': ('ReadBaseArea',),
            'EngineWriter': ('ReportText',)},
    }
    UNUSED = tuple(name for name in h41.Movement.UNUSED if name not in ('primary_prior_sponsor_wages', 'spouse_prior_sponsor_wages', 'hsa_coverage'))
    # The recorded plans that save to an HSA on a coverage nobody typed.
    ESTIMATES = frozenset((*MOVED_PLANS, 'x-fl-joint-sepp-spouse-owner', 'x-fl-joint-hsa-limit-aca'))

    def reference(self, plan: chain.Recorded, year: int) -> Mapping[str, float]:
        """The excess and the limits of a year by the reference. The record holds no saving."""
        found = reference(plan.inputs.values, plan, year)
        return {field: found[field] for field in (EXCESS, *LIMITS)}

    def test_chain_is_the_engine_now(self) -> None:
        """(a, b) The base and every unit's moves are, by hex, what this tree gives in every population."""
        self.hold_the_engine()

    def test_only_the_named_plans_move(self) -> None:
        """(c) Exactly these plans, facts and new fields move."""
        self.hold_the_named_plans()

    def test_the_first_moved_year(self) -> None:
        """(d) Each plan moves in the year typed here, to the figures typed here."""
        self.hold_each_cause()

    def test_every_moved_year_is_the_reference(self) -> None:
        """(e) In every year of both plans the excess and the limits are the reference's, and the year's cash adds up."""
        self.hold_the_reference()

    def test_unused_inputs_change_no_figure(self) -> None:
        """(f) An input or law block no rule uses yet gives the same figures blank and with a value."""
        self.hold_the_unused_inputs()

    def test_only_the_named_edits(self) -> None:
        """(g) The cells and VBA procedures that change are those typed here."""
        self.hold_the_named_edits()

    def test_only_these_plans_use_an_estimate(self) -> None:
        """Of the recorded plans exactly these assume a coverage, in their working years alone, and only two are above a limit."""
        assumed, above = set(), {}
        for population in ('households', 'added'):
            for name in chain.names(population):
                found = chain.priced(population, name)
                said = {year: found.ledger(STATUS, year) for year in c1.years(found)}
                assumed |= {name for text in said.values() if text.endswith(ASSUMED)}
                # One person works on to 65 with costs by person. Nothing was saved in that year before, either.
                self.assertEqual([year for year, text in said.items() if text in (AT_MEDICARE, AFTER_DEATH)],
                                 [2029] if name == 'x-fl-joint-hsa-limit-aca' else [], name)
                if over := sum(text == ABOVE + ASSUMED for text in said.values()):
                    above[name] = over
        self.assertEqual((assumed, above), (self.ESTIMATES, dict.fromkeys(MOVED_PLANS, 24)))

    def test_every_recorded_plan_is_the_reference(self) -> None:
        """In every year of every recorded plan the saving, its status and the limits are the reference's."""
        compared = 0
        for population in ('households', 'added'):
            for name in chain.names(population):
                found = chain.priced(population, name)
                held = found.model.plan_inputs
                if not held.conventions.real_wage_growth and name != 'texas-example':
                    self.assertEqual(off(held, found), {}, name)
                    compared += len(c1.years(found))
        self.assertGreater(compared, 1_500)

    def test_the_example_keeps_every_result(self) -> None:
        """No scenario of the example moves, in its base plan or in its market trials: only the new fields are filled."""
        for name in h41.READINGS:
            with self.subTest(reading=name):
                entry = self._moved()['readings'][name]
                self.assertEqual(entry['status'], 'words')
                self.assertEqual({field.removeprefix('view.') for field in entry['fields']} - FILLED, set())


if __name__ == '__main__':
    unittest.main()
