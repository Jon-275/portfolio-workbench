"""Task cp5-h1-4: wages withhold part of a Social Security benefit claimed before full retirement age. The plan uses what is received.

The rule (42 USC 403(b) and (f), 20 CFR 404.415 and .430): a person's own wages, before any 401(k) or HSA saving, are tested against
their own benefit from the claim year to the year they reach 67. One dollar is withheld for each two above the exempt amount, and in the
year of 67 one for each three, on the months before the birth month alone. Nothing is withheld on a claim at 67 or later. A survivor's
benefit is tested on the primary's wages. The birth month is asked for only where it decides something, and nothing is assumed for a
blank. What is received is the cash and the income of every other rule. What is withheld is not credited back later.

``Rule`` holds that in the Python engine against ``reference/social_security.py`` and the hand figures ``h14.*`` of
``reference/worked_cases.json``. ``Entries`` holds what is asked for and by which cell. ``Written`` holds the ledger fields and the reader
of a saved workbook, ``Notice`` what a person is told, ``InCalc`` the VBA engine and the workbook's checks, ``Movement`` what moves and
``Reversal`` that each registered mistake is seen.
"""
from __future__ import annotations

import itertools
import json
import re
import sys
import unittest
from collections.abc import Iterator, Mapping, Sequence
from dataclasses import replace
from fractions import Fraction
from pathlib import Path
from types import MappingProxyType, ModuleType, SimpleNamespace
from typing import Any, NamedTuple
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

import engine_candidate_workbook
import engine_fixture as fixture
import engine_parity as parity
import engine_year_opening as opening
import input_order
import input_validation
import law_sources
import mutation_cp5
import plan_notices
import policy_moves as chain
import python_baseline as baseline
import python_baseline_model
import reader_refusal_census_cases as reader
import reader_refusal_census_live as live
import saved_ledger
import test_policy_c1 as c1
import test_policy_h1_2 as h12
import test_policy_h1_3 as h13
import test_policy_h4_1 as h41
import test_policy_h5b as h5b
import test_written_rows as written_rows
from parity_fields import LEDGER_FIELDS, fields_digest
from policy_reference import LAW, social_security
from risk_engine import facts, ledger, plan_inputs, scenario
from risk_engine.market import FIXED_STRESSES, PathSpec, path_model, plan_ages
from risk_engine.plan_inputs import PlanInputs, ScenarioError
from workbook_recalc import recalculate

HAND = h13.HAND
AMOUNT, CLAIM, SHARE, THEIRS, THEIR_CLAIM = h12.AMOUNT, h12.CLAIM, h12.SHARE, h12.THEIRS, h12.THEIR_CLAIM
BASIS, THEIR_BASIS = h13.BASIS, h13.THEIR_BASIS
MONTH, THEIR_MONTH = 150, 151
WITHHELD = 'projection.benefit_withheld_primary', 'projection.benefit_withheld_spouse'
RECEIVED = 'projection.benefit_received_primary', 'projection.benefit_received_spouse'
TOTAL = 'projection.benefit_withheld_total'
TIMING = 'projection.benefit_timing_status_primary', 'projection.benefit_timing_status_spouse'
EXEMPT = 'year_policy.earnings_test_exempt_below_fra', 'year_policy.earnings_test_exempt_fra_year'
BASE_YEAR = 'year_policy.earnings_test_base_year'
FILLED = frozenset((*WITHHELD, *RECEIVED, TOTAL, *TIMING, *EXEMPT, BASE_YEAR))
# What each entry is refused with, typed by hand: rows 13 and 15 of Plan Inputs are the ones a person sees.
STATUS = {MONTH: 'Enter a whole month from 1 to 12 on Plan Inputs row 13, or leave it blank unless you claim Social Security before 67 and have '
                 'wages in the year you reach 67.',
          THEIR_MONTH: 'Enter a whole month from 1 to 12 on Plan Inputs row 15, or leave it blank unless your spouse claims Social Security '
                       'before 67 and has wages in the year they reach 67.'}
CELL = {MONTH: 'Plan Inputs!D13', THEIR_MONTH: 'Plan Inputs!D15'}
ENGINE_SAYS = {
    MONTH: 'Enter a birth month from 1 to 12 on Plan Inputs row 13. This run has wages in the year this person reaches 67, and they claim '
           'Social Security before it.',
    THEIR_MONTH: 'Enter a birth month from 1 to 12 on Plan Inputs row 15. This run has wages in the year this person reaches 67, and they '
                 'claim Social Security before it.'}
TOLD = ('Wages can reduce Social Security claimed before 67. Benefits withheld are not credited back at full retirement age in this model.')
EXEMPT_REFUSAL = 'An exempt amount of the earnings test on Tax_Tables must be a number above 0.'
WRONG: tuple[Any, ...] = (0, 13, 6.5, -1, '7', 'July', True)
ERROR = '#N/A'
MONTHS = range(1, 13)


def worker(age: int = 61, claim: int = 62, gross: float = 40_000, wages: float = 95_000, month: Any = None, **changes: Any) -> PlanInputs:
    """Return a Single of this age in 2026 who works to 67, with a benefit. Prices and pay stand still unless ``r14`` and ``r13`` say more."""
    return h5b.changed(h12.single(age, claim, gross, **{'r10': 67, 'r12': wages, 'r13': 0, 'r32': 0, **changes}), {BASIS: 1, MONTH: month})


def workers(ages: tuple[int, int] = (61, 61), claims: tuple[int, int] = (62, 62), amounts: tuple[Any, Any] = (40_000, 10_000),
            wages: float = 95_000, share: float = 1, months: tuple[Any, Any] = (None, None), **changes: Any) -> PlanInputs:
    """Return a couple of these ages in 2026 who work to the primary's 67. The primary earns ``share`` of the pay."""
    held = h12.couple(ages, claims, amounts, **{'r10': 67, 'r11': 2, 'r12': wages, 'r13': 0, 'r32': 0, 'r126': share, **changes})
    return h5b.changed(held, {BASIS: 1, THEIR_BASIS: 1, MONTH: months[0], THEIR_MONTH: months[1]})


def with_law(held: PlanInputs, figures: Mapping[str, Any]) -> PlanInputs:
    """Return a plan with other figures in its law blocks."""
    return replace(held, sources=MappingProxyType({**held.sources, **figures}))


class Tested(NamedTuple):
    """The reference's figures of one year: the exempt amounts, and each person's benefit, what is withheld and what is received."""

    exempt: tuple[float, float]
    gross: tuple[float, float]
    withheld: tuple[float, float]
    received: tuple[float, float]


def reference(held: PlanInputs, path: Sequence[float] | None = None) -> list[Tested]:
    """Return each plan year by the reference, on the prices and wages of that year."""
    values, found = held.values, h12.years(held, path)
    result, before = [], None
    for year, gross in zip(found, h13.reference(values, found), strict=True):
        before = social_security.exempt(LAW, Fraction(year.tax_index) / (1 + Fraction(year.dating_rate)), before)
        people = ((year.age, values[8], values[CLAIM], values[MONTH], year.primary_wages),
                  (year.spouse_age, values[9], values[THEIR_CLAIM], values[THEIR_MONTH], year.spouse_wages))
        taken = [float(social_security.withheld(
            LAW, before, gross=Fraction(own), wages=Fraction(wages), birth_year=int(values[130] - opening_age), age=age, claimed=int(claim),
            birth_month=month)) for own, (age, opening_age, claim, month, wages) in zip(gross, people, strict=True)]
        result.append(Tested((float(before[0]), float(before[1])), gross, (taken[0], taken[1]), (gross[0] - taken[0], gross[1] - taken[1])))
    return result


def off(held: PlanInputs, path: Sequence[float] | None = None) -> list[str]:
    """List each year in which the engine is not the reference, or in which the household's cash is not what its people receive."""
    wrong = []
    for year, wanted in zip(h12.years(held, path), reference(held, path), strict=True):
        pairs = zip((*year.benefit_by_owner, *year.earnings_test_exempt), (*wanted.received, *wanted.exempt), strict=True)
        if any(abs(one - other) > 1e-11 * max(1.0, other) for one, other in pairs) or year.social_security != sum(year.benefit_by_owner):
            wrong.append(f'{year.year}: {year.benefit_by_owner} {tuple(year.earnings_test_exempt)} for {wanted}')
    return wrong


def received(held: PlanInputs, person: int = 0, step: int = 1) -> float:
    """Return what a person receives in a plan year, the first unless another is asked for."""
    return h12.years(held)[step - 1].benefit_by_owner[person]


def refusal(held: PlanInputs) -> str:
    """Return what the engine says of a plan when it works out its years, or nothing."""
    try:
        facts.plan_facts(held)
    except ValueError as refused:
        return str(refused)
    return ''


def view(held: PlanInputs) -> chain.Priced:
    """Price a plan through the annual engine and its written view."""
    return chain.price(c1.model(held))


class Rule(unittest.TestCase):
    """The rule in the Python engine."""

    def test_employed_62(self) -> None:
        """40,000 claimed at 62 with wages of 95,000: 34,720 is withheld in each year to 66, and tax and cash follow the 5,280 received."""
        for gross, wages, name in ((40_000, 95_000, 'employed62'), (40_000, 95_001, 'odd_wages'), (28_000, 95_000, 'all'),
                                   (28_000, 25_560, 'at_the_exempt_amount'), (40_000, 105_560, 'wages_105560'), (40_000, 0, 'no_wages')):
            with self.subTest(case=name):
                found = h12.years(worker(gross=gross, wages=wages))
                self.assertEqual([year.benefit_by_owner[0] for year in found[:5]], [gross - float(HAND[f'h14.{name}'])] * 5)
                self.assertEqual([year.benefit_by_owner[0] for year in found[5:]], [gross] * (len(found) - 5))
        self.assertEqual(received(worker(claim=63)), float(HAND['h14.before_the_claim']))
        for held in (worker(66, 67, r10=70), worker(67, 62, r10=70)):  # a claim at 67, and a year after 67
            self.assertEqual(received(held), 40_000)
        self.assertEqual((HAND['h14.claimed_at_67'], HAND['h14.after_67']), ('0', '0'))
        found = chain.priced('households', 'audit-claim-employed62')
        for field, name in ((h12.BENEFIT, 'received'), ('projection.federal_agi', 'agi'), ('projection.current_year_tax', 'total')):
            self.assertAlmostEqual(found.ledger(field, 2027), float(HAND[f'h14.employed62.{name}']), delta=1e-9, msg=field)

    def test_year_of_67(self) -> None:
        """In the year of 67 the months before the birth month count, for either person, on each of the twelve months and with its cap."""
        for wages in (141_840, 95_000):
            for month, expected in zip(MONTHS, HAND[f'h14.year_of_67_by_month.{wages}'].split(), strict=True):
                with self.subTest(wages=wages, month=month):
                    self.assertEqual(30_000 - received(worker(66, 62, 30_000, wages, month, r10=70)), float(expected))
                    theirs = workers((66, 66), (67, 62), (0, 30_000), wages, 0, (None, month), r10=70)
                    self.assertEqual(30_000 - received(theirs, 1), float(expected))
        self.assertEqual(3_000 - received(worker(66, 62, 3_000, 300_000, 12, r10=70)), float(HAND['h14.december_capped']))
        self.assertEqual(30_000 - received(worker(66, 62, 30_000, 141_840, 7, r10=70)), float(HAND['h14.year_of_67_born_in_july']))
        # The next year has no test.
        self.assertEqual(received(worker(66, 62, 30_000, 141_840, 12, r10=70), step=2), 30_000)

    def test_a_blank_month_is_refused_only_where_it_decides(self) -> None:
        """A missing or impossible month stops a plan with wages and an early claim in the year of 67. Elsewhere it is not looked at."""
        self.assertEqual((HAND['h14.blank_month'], HAND['h14.month_13']), ('refused', 'refused'))
        for month in (None, 0, 13, 6.5, float('nan')):
            with self.subTest(month=month):
                self.assertEqual(refusal(worker(66, r10=68, month=month)), ENGINE_SAYS[MONTH])
                self.assertEqual(refusal(workers((66, 66), (67, 62), months=(month, month), share=0.5, r10=68)), ENGINE_SAYS[THEIR_MONTH])
                self.assertEqual(refusal(workers((66, 66), months=(month, month), r10=68)), ENGINE_SAYS[MONTH])
        for month in ('7', '', True):
            with self.subTest(month=month):
                self.assertEqual(refusal(worker(66, r10=68, month=month)), 'Inputs row 150 needs a number.')
        for month in (None, 0, 13, 'x'):
            plans = {'no wages': worker(66, wages=0, r10=70, month=month), 'no benefit': worker(66, gross=0, r10=70, month=month),
                     'a claim at 67': worker(66, 67, r10=70, month=month), 'retired by 67': worker(month=month),
                     'an end before 67': worker(r10=70, r53=66, month=month), 'over 67': worker(67, r10=70, month=month)}
            for name, held in plans.items():
                with self.subTest(month=month, plan=name):
                    self.assertEqual(refusal(held), '')
        for name in ('no_wages', 'no_benefit', 'claim_at_67'):
            self.assertEqual(HAND[f'h14.blank_month_{name}'], '0')

    def test_exempt_rounding(self) -> None:
        """The exempt amounts follow prices from 2027 on, are rounded to the nearest 10 dollars a month, a tie up, and never fall."""
        def exempt(held: PlanInputs, path: Sequence[float] | None = None) -> list[str]:
            """Write the two yearly amounts of the first two plan years as the hand figures do."""
            return [' '.join(f'{figure:g}' for figure in year.earnings_test_exempt) for year in h12.years(held, path)[:2]]

        self.assertEqual(exempt(worker(r14=0.025)), [HAND['h14.exempt_2027'], HAND['h14.exempt_2028']])
        self.assertEqual(exempt(worker(r14=-0.1)), [HAND['h14.exempt_2027'], HAND['h14.exempt_does_not_fall']])
        # A tie goes up: 2,145 a month is 2,150. The next year keeps it.
        self.assertEqual(h12.years(with_law(worker(), {'B498': 2_145}))[1].earnings_test_exempt[0], float(HAND['h14.exempt_tie_goes_up']))
        steps = 0.025, 0.025, -0.05, *(0.0,) * 16
        self.assertEqual(h12.years(worker(), steps)[2].earnings_test_exempt, tuple(map(float, HAND['h14.exempt_keeps_the_year_before'].split())))
        later = h5b.changed(worker(r14=0.025), {130: 2030})  # a plan that opens in 2030 has the amounts of 2031 in its first year
        self.assertEqual(h12.years(later)[0].earnings_test_exempt, h12.years(worker(r14=0.025))[4].earnings_test_exempt)

    def test_the_constants_are_the_law(self) -> None:
        """The age, the rates and the step typed in the engine are the reference's, and the age is the last one of the law block."""
        self.assertEqual((facts.DOLLARS_BEFORE, facts.DOLLARS_DURING), LAW.values('ss.earnings_test.dollars_per_dollar'))
        self.assertEqual(facts.EXEMPT_STEP, LAW.value('ss.earnings_test.exempt_rounding'))
        months = law_sources.BLOCKS['social_security_claim_factors'].figures['B488']
        self.assertEqual((months, LAW.values('ss.full_retirement_months')[-1]), (12 * input_order.FULL_RETIREMENT_AGE,) * 2)
        figures = law_sources.BLOCKS['earnings_test_exempt'].figures
        self.assertEqual([figures[cell] for cell in facts.EXEMPT_CELLS], list(LAW.values('ss.earnings_test.monthly_exempt')))

    def test_born_before_1960_never_reached(self) -> None:
        """No plan year tests a person born before 1960, for whom 67 is not full retirement age: each has passed it by 2027."""
        earliest = []
        for opening_year in (2026, 2027, 2031):
            for age in range(55, 80):
                held = h5b.changed(worker(age, 62, wages=90_000, month=12, r10=90, r53=85), {130: opening_year})
                if any(year.benefit_by_owner[0] < 40_000 for year in h12.years(held) if year.age >= 62):
                    earliest.append(opening_year - age)
        self.assertEqual(min(earliest), 1960)

    def test_every_claim_and_age_is_the_reference(self) -> None:
        """On rising, falling and changing prices each age, claim, month and level of pay is the reference's in every year."""
        paths = None, tuple(0.03 * (-1) ** step for step in range(12)), (-0.02,) * 12
        for age, claim, month, wages in itertools.product((60, 63, 66), (62, 65, 66, 67), (1, 7, 12), (24_000, 71_234.56, 180_000)):
            held = worker(age, claim, 24_000.37, wages, month, r10=70, r13=0.01, r14=0.0251, r53=age + 12)
            for number, path in enumerate(paths):
                with self.subTest(age=age, claim=claim, month=month, wages=wages, path=number):
                    self.assertEqual(off(held, path), [])

    def test_each_person_on_their_own_wages(self) -> None:
        """A couple's two tests are apart: own wages, own benefit, own claim, own month. A spouse with no wages is paid in full."""
        self.assertEqual(h12.years(workers())[0].benefit_by_owner, (5_280, 10_000))
        # 60% of 95,000 is 57,000: 15,720 is withheld from the primary, and 6,220 from the spouse on 38,000.
        self.assertEqual(h12.years(workers(share=0.6))[0].benefit_by_owner, (24_280, 3_780))
        self.assertEqual(h12.years(workers(share=0))[0].benefit_by_owner, (40_000, 0))
        for ages, claims, share, alive in itertools.product(((61, 63), (65, 61)), ((62, 62), (62, 67), (67, 63)), (0, 0.4, 1), (h12.NEVER, 64, 68)):
            held = workers(ages, claims, (24_000.37, 9_999.99), 150_000, share, (5, 11), alive=alive, r10=72, r14=0.02, r53=75)
            with self.subTest(ages=ages, claims=claims, share=share, alive=alive):
                self.assertEqual(off(held), [])

    def test_a_survivor_on_the_wages_of_the_primary(self) -> None:
        """A survivor's share of both benefits is tested on all the wages, which are the primary's own, from the primary's claim on."""
        held = workers(share=0.5, alive=63)
        found = {year.age: year for year in h12.years(held)}
        # 0.6 x 50,000 is 30,000, and wages of 95,000 withhold it all.
        self.assertEqual((found[63].benefit_by_owner, found[64].benefit_by_owner), ((40_000 - 10_970, 0), (0, 0)))
        self.assertEqual(found[67].benefit_by_owner, (30_000, 0))
        self.assertEqual(off(held), [])
        blank = workers((66, 66), (62, 62), (0, 10_000), share=0, alive=66, r10=68)
        self.assertEqual(refusal(blank), ENGINE_SAYS[MONTH])  # only the survivor's own benefit is left at 67
        self.assertEqual(refusal(h5b.changed(blank, {MONTH: 3, THEIR_MONTH: 14})), '')

    def test_wages_before_saving(self) -> None:
        """The test uses the wages before 401(k) and HSA saving, so what is saved gives nothing back of the benefit."""
        for saved in ({'r32': 25_000}, {'r34': 4_000}, {'r32': 25_000, 'r33': 5_000, 'r34': 4_000}):
            with self.subTest(saved=saved):
                year = h12.years(worker(**saved))[0]
                self.assertEqual(year.social_security, 40_000 - float(HAND['h14.employed62']))
                self.assertLess(year.cash_income, 95_000 - 1_000 + 5_280)

    def test_untested_benefits_keep_their_bits(self) -> None:
        """Where the test takes nothing, what is withheld is the integer 0 and the benefit is the gross amount by hex."""
        found = view(h5b.changed(h12.couple((68, 60), (62, 66), (24_000.37, 9_999.99), r14=0.0251), {BASIS: 1, THEIR_BASIS: 1}))
        for year in c1.years(found):
            for paid, gross in zip((*RECEIVED, h12.BENEFIT), (*h12.GROSS, h12.TOTAL), strict=True):
                self.assertEqual(float(found.ledger(paid, year)).hex(), float(found.ledger(gross, year)).hex())
        held = h12.years(worker(67, r14=0.02))
        self.assertEqual([type(year.benefit_by_owner[1]) for year in held], [int] * len(held))

    def test_received_everywhere(self) -> None:
        """With 34,720 of 40,000 withheld every result is, by hex, that of a benefit of 5,280 no wages touch: the base plan and each stress.

        So cash, taxable benefits, the room below a bracket, Marketplace and surcharge income, state returns, a conversion, the
        medical reserve and every market path take what is received.
        """
        places = {(field.sheet, field.column): field.name for field in written_rows.FIELDS}
        compared, own = 0, {*WITHHELD, TOTAL, *TIMING, *EXEMPT, *h12.GROSS, h12.TOTAL}
        for name in ('x-or-joint-o2-conv', 'x-ks-joint-survivor-health', 'x-mo-joint-survivor-sales', 'ca-joint', 'ca-single', 'audit-claim-employed62'):
            base = python_baseline_model.inputs(baseline.read(name))
            base = h5b.changed(base, {8: 61, 9: 0 if base.values[137] == 'Single' else 61, 10: 67, 11: 1, 12: 95_000, 13: 0, 14: 0, 53: 66, 54: 999,
                                      CLAIM: 62, AMOUNT: 40_000, BASIS: 1, THEIRS: 0, 132: 0.02})
            tested, plain = base, saved_ledger.without_earnings_test(h5b.changed(base, {AMOUNT: 5_280}))
            with self.subTest(plan=name):
                results = [{key: value for key, value in view(held).view.values.items()
                            if places[key[0], key[2]] not in own} for held in (tested, plain)]
                self.assertEqual(*results)
                for stress in FIXED_STRESSES:
                    ages = plan_ages(base, base.values[53])
                    tapes = tuple((0.01, 0.02, 0.03, 0.02) for _ in ages), (0.0,) * len(ages)
                    spec = PathSpec(stress.code, *tapes, base.values[53], stress.medical_floor, False)
                    self.assertEqual(*(repr(path_model(held, spec).run(tapes[0], audit=False)) for held in (tested, plain)))
                    compared += 1
        self.assertEqual(compared, 6 * len(FIXED_STRESSES))

    def test_a_market_path_tests_the_wages_again(self) -> None:
        """On a path of prices the benefit, the wages and the exempt amounts are those of the path, year by year."""
        held = worker(r12=60_000, r13=0.01, r14=0.02, r53=70)
        path = 0.01, 0.06, -0.02, 0.04, 0.0, 0.02, 0.03, 0.01, 0.02
        self.assertEqual(off(held, path), [])
        self.assertNotEqual([year.social_security for year in h12.years(held, path)], [year.social_security for year in h12.years(held)])

    def test_a_stress_alone_reaches_the_year_of_67(self) -> None:
        """A plan that ends at 66 has its result without a month. A stress to a later age asks for it by the visible row, and runs with one."""
        for asked, held in ((MONTH, worker(60, r10=70, r53=66)), (THEIR_MONTH, workers((60, 60), (70, 62), share=0.5, r10=70, r53=66))):
            with self.subTest(row=asked):
                self.assertEqual(refusal(held), '')
                count = len(plan_ages(held, 100))
                spec = PathSpec(5, ((0.01, 0.02, 0.03, 0.02),) * count, (0.0,) * count, 100, 0, False)
                with self.assertRaisesRegex(ValueError, re.escape(ENGINE_SAYS[asked])):
                    path_model(held, spec).run(spec.returns, audit=False)
                path_model(h5b.changed(held, {asked: 7}), spec).run(spec.returns, audit=False)

    def test_a_replay_of_v170_has_no_earnings_test(self) -> None:
        """The inputs that replay a v1.7.0 workbook or its records receive the whole benefit, as that release paid it."""
        record = baseline.read('audit-claim-employed62')
        for held in (python_baseline_model.inputs(record, as_recorded=True), saved_ledger.no_limits(python_baseline_model.inputs(record))):
            self.assertEqual({year.social_security for year in h12.years(held)}, {40_000})

    def test_single_ignores_the_spouse_row(self) -> None:
        """What row 151 holds changes nothing in a Single plan, with a benefit and a claim in the spouse's rows too."""
        plain = facts.plan_facts(worker(66, r10=70, month=7))
        for value in (None, 1, 12, 0, 13, 'x', True):
            held = h5b.changed(worker(66, r10=70, month=7), {THEIR_MONTH: value, THEIRS: 9_000, THEIR_CLAIM: 62, THEIR_BASIS: 1})
            with self.subTest(value=value):
                self.assertEqual(facts.plan_facts(held), plain)

    def test_a_figure_that_cannot_be_used_is_refused(self) -> None:
        """A blank, a 0 or an amount below 0 in the law block stops every plan by its cell, and prices no year can hold are named."""
        for cell, value, said in (('B498', None, 'Tax_Tables!B498 needs a number.'), ('B499', None, 'Tax_Tables!B499 needs a number.'),
                                  ('B498', 0, 'Tax_Tables!B498 needs a number above 0.'), ('B499', -1, 'Tax_Tables!B499 needs a number above 0.')):
            with self.subTest(cell=cell, value=value):
                self.assertEqual(refusal(with_law(worker(), {cell: value})), said)
                self.assertEqual(refusal(with_law(h13.single(), {cell: value})), said)
        self.assertEqual(refusal(with_law(worker(r14=0.02), {'B499': 1.7e308})),
                         'The exempt amounts of the earnings test cannot be represented in 2027.')


# Rows with which the earnings test needs the birth month: an early claim and wages in 2027, when both people are 67.
WORKS: Mapping[int, Any] = {10: 70, 12: 100_000, 13: 0, AMOUNT: 30_000, CLAIM: 62, BASIS: 1}
PERSON: Mapping[int, Any] = {**h5b.PERSON, **WORKS}
PAIR: Mapping[int, Any] = {**h5b.PAIR, **WORKS}
SPOUSE: Mapping[int, Any] = {**PAIR, 11: 2, 126: 0.4, CLAIM: 67, THEIRS: 9_000, THEIR_CLAIM: 62, THEIR_BASIS: 1}
BY_PERSON: Mapping[int, Any] = {101: 1, 102: 3, 104: 65, 106: 0, 108: 0}
# States in which each row moves money, for the person whose row it is.
STATES: Mapping[str, tuple[int, Mapping[int, Any]]] = {
    'single': (MONTH, PERSON), 'single, by person': (MONTH, {**PERSON, **BY_PERSON}), 'joint, one earner': (MONTH, PAIR),
    'joint, two earners': (MONTH, {**PAIR, 11: 2, 126: 0.4}), 'survivor': (MONTH, {**PAIR, 54: 66, 11: 2, 126: 0}),
    'survivor of the spouse': (MONTH, {**PAIR, AMOUNT: 0, BASIS: None, THEIRS: 9_000, THEIR_BASIS: 1, 54: 66}),
    'the spouse': (THEIR_MONTH, SPOUSE), 'the spouse earns it all': (THEIR_MONTH, {**SPOUSE, 126: 0}),
    'the spouse is younger': (THEIR_MONTH, {**SPOUSE, 9: 1963, 10: 71}), 'the spouse alone has a benefit': (THEIR_MONTH, {**SPOUSE, AMOUNT: 0, BASIS: None})}
# Rows that take the need away, for the state named.
SPARED: tuple[tuple[str, Mapping[int, Any]], ...] = (
    ('single', {10: 67}), ('single', {CLAIM: 67}), ('single', {12: 0}), ('single', {13: -1}), ('single', {AMOUNT: 0, BASIS: None}),
    ('single', {8: 1959}), ('single', {8: 1965, 53: 66}), ('joint, two earners', {126: 0}), ('joint, one earner', {AMOUNT: 0, BASIS: None, THEIRS: 9_000}),
    ('survivor', {55: 0}), ('the spouse', {11: 1}), ('the spouse', {126: 1}), ('the spouse', {THEIR_CLAIM: 67}), ('the spouse', {THEIRS: 0, THEIR_BASIS: None}),
    ('the spouse', {54: 66}), ('the spouse', {10: 67}), ('the spouse is younger', {10: 70}), ('the spouse is younger', {54: 69}), ('the spouse is younger', {53: 69}))


def entry_cases() -> list[tuple[dict[int, Any], str]]:
    """Return entries of the two rows and what is said of each: nothing for one that is accepted."""
    found: list[tuple[dict[int, Any], str]] = []
    for row, state in STATES.values():
        found += [({**state, row: value}, f'{CELL[row]}: {STATUS[row]}') for value in (None, '', *WRONG)]
        found += [({**state, row: value}, '') for value in (1, 7, 12)]
    for name, changes in SPARED:
        row, state = STATES[name]
        found += [({**state, **changes, row: value}, '') for value in (None, '', 7)]
        found += [({**state, **changes, row: value}, f'{CELL[row]}: {STATUS[row]}') for value in WRONG]
    # A Single plan looks at no spouse row, whatever it holds.
    found += [({**PERSON, MONTH: 7, THEIRS: 9_000, THEIR_CLAIM: 62, THEIR_BASIS: 1, THEIR_MONTH: value}, '') for value in (None, *WRONG, 7)]
    # The primary's row is looked at first.
    found.append(({**SPOUSE, CLAIM: 62, MONTH: None, THEIR_MONTH: None}, f'{CELL[MONTH]}: {STATUS[MONTH]}'))
    return found


def grid() -> Iterator[PlanInputs]:
    """Return plans around each condition of the need for a month: ages, claims, ends, deaths, pay and benefits, with no month."""
    for age, claim, amount, retires, last, wages in itertools.product((60, 66, 67), (62, 66, 67), (0, 9_000), (67, 68), (66, 67, 80), (0, 60_000)):
        if last > age:
            yield worker(age, claim, amount, wages, r10=retires, r53=last)
    joint = itertools.product(((65, 66), (66, 66), (66, 63)), ((62, 67), (67, 62)), ((9_000, 0), (0, 9_000)), (67, 68, 71), (66, 67, 69, h12.NEVER),
                              ((1, 0.5), (2, 0), (2, 0.5), (2, 1)), (0, 0.6))
    for ages, claims, amounts, retires, alive, (earners, share), kept in joint:
        yield h5b.changed(workers(ages, claims, amounts, 60_000, share, r10=retires, r53=75, alive=alive), {11: earners, SHARE: kept})


def asked(held: PlanInputs) -> int | None:
    """Return the row whose month the Python reader asks for in a plan with neither, or nothing."""
    class Sheet:
        """The entries of one scenario by address, as the reader holds them."""

        def __getitem__(self, address: str) -> SimpleNamespace:
            """Return the cell of a row."""
            return SimpleNamespace(value=held.values[int(address[1:])])

    joint = held.values[137] == 'Joint'
    return next((row for row in (MONTH, *((THEIR_MONTH,) if joint else ())) if scenario._month_needed(Sheet(), 'D', joint, row)), None)


class Entries(unittest.TestCase):
    """What is said of the two rows on Plan Inputs."""

    def test_each_entry_is_refused_by_its_cell(self) -> None:
        """In every state in which a month moves money a blank is refused by the cell a person sees, and a wrong one always is."""
        self.assertEqual([input_order.ROWS[row] for row in (MONTH, THEIR_MONTH)], [13, 15])
        for number, (case, reason) in enumerate(entry_cases()):
            with self.subTest(case=number, entries=case):
                self.assertEqual(h5b.said(case), reason)

    def test_the_reader_asks_where_the_engine_does(self) -> None:
        """Over ages, claims, deaths, pay and benefits, the reader asks for exactly the month the engine would refuse to be without."""
        counts: dict[int | None, int] = {}
        for number, held in enumerate(grid()):
            said, row = refusal(held), asked(held)
            with self.subTest(number=number):
                # The engine stops in the first year that needs one, so with two needed it may name the other person first.
                self.assertEqual(said != '', row is not None, said)
                if said:
                    self.assertIn(said, ENGINE_SAYS.values())
            counts[row] = counts.get(row, 0) + 1
        self.assertGreater(min(counts[row] for row in (None, MONTH, THEIR_MONTH)), 20)

    def test_an_error_is_refused_by_its_cell(self) -> None:
        """An error in either cell stops the plan by that cell, and in a Single plan the spouse's cell is not looked at."""
        class ErrorEntry(plan_inputs._Entry):
            """An entered cell whose text #N/A is the error Excel holds, not the word."""

            def __init__(self, value: Any) -> None:
                """Give an error its own type, as the file of a workbook does."""
                super().__init__(value)
                if value == ERROR:
                    self.data_type = 'e'

        with patch.object(plan_inputs, '_Entry', ErrorEntry):
            for row, state in STATES.values():
                self.assertEqual(h5b.said({**state, row: ERROR}), f'{CELL[row]}: formula error or expected a literal value.')
            self.assertEqual(h5b.said({**PERSON, MONTH: 7, THEIR_MONTH: ERROR}), '')

    def test_the_month_is_kept(self) -> None:
        """Each month is read as entered and a blank stays a blank, and two months have two digests."""
        found = {month: h5b.entered({**PERSON, MONTH: month}) for month in (6, 12)}
        self.assertEqual([held.values[MONTH] for held in found.values()], [6, 12])
        self.assertNotEqual(found[6].digest, found[12].digest)
        self.assertIsNone(h5b.entered({**PERSON, 10: 60, MONTH: None}).values[MONTH])

    def test_the_status_of_the_workbook_has_the_words(self) -> None:
        """The checks of Inputs hold the message of each row, short enough for Excel, and the entry rule asks the same."""
        build = chain.now('formulas')['Inputs']
        for row, text in STATUS.items():
            with self.subTest(row=row):
                self.assertIn(f'"{text}"', build[f'I{row}'][''])
                self.assertLessEqual(len(text), 255)
                staged = next(item for item in input_order.STAGED if item.row == row)
                self.assertEqual(input_validation.staged_rule(staged, 'D13')[5], text.replace(f' on Plan Inputs row {input_order.ROWS[row]}', ''))

    def test_the_rows_say_when_they_are_needed(self) -> None:
        """The note of each row says what the month is for, no row says that it is not used, and the example enters none."""
        literals = chain.now('literals')[input_order.SHEET]
        for row in (13, 15):
            for text in ('claim before 67', 'wages in the year of age 67', 'Blank = not needed'):
                self.assertIn(text, literals[f'G{row}'][''])
            self.assertNotIn(f'H{row}', literals)
            self.assertEqual({literals.get(f'{column}{row}', {}).get('', '') for column in 'DEF'} - {'', '""'}, set())
        self.assertEqual([entry.row for entry in input_order.STAGED if not entry.used], [])


class Written(unittest.TestCase):
    """The ledger fields the unit fills, in the Python view, and the reader of a saved workbook."""

    def test_every_new_field_is_written(self) -> None:
        """No year leaves one of the ten fields blank, for one person or two, alive or not."""
        self.assertFalse(FILLED & set(ledger.STAGED))
        for held in (worker(), worker(66, r10=70, month=12), workers(alive=63), h13.couple()):
            found = view(held)
            for year in c1.years(found):
                self.assertEqual({field for field in FILLED if found.ledger(field, year) is None}, set(), year)

    def test_the_fields_are_the_reference(self) -> None:
        """Gross stays the benefit before the test, and withheld, received, their totals and the exempt amounts are the reference's."""
        for held in (worker(r14=0.025), worker(65, r10=70, month=9, r14=0.0251), workers((65, 61), share=0.4, months=(4, 9), alive=70, r10=72, r14=0.02)):
            found = view(held)
            for year, wanted in zip(c1.years(found), reference(held), strict=True):
                pairs = [*zip(EXEMPT, wanted.exempt, strict=True), *zip(h12.GROSS, wanted.gross, strict=True), (h12.TOTAL, sum(wanted.gross)),
                         *zip(WITHHELD, wanted.withheld, strict=True), (TOTAL, sum(wanted.withheld)),
                         *zip(RECEIVED, wanted.received, strict=True), (h12.BENEFIT, sum(wanted.received)), (BASE_YEAR, 2027)]
                for field, figure in pairs:
                    self.assertAlmostEqual(found.ledger(field, year), figure, delta=1e-10 * max(1, figure), msg=f'{field} {year}')

    def test_how_each_benefit_stands(self) -> None:
        """Each year says of each person whether the benefit is claimed, paid, reduced, withheld in full or ended, or that there is none."""
        cases_: tuple[tuple[PlanInputs, int, Mapping[int, tuple[str, str]]], ...] = (
            (worker(claim=63), 2026, {2026: ('Opening balances',) * 2, 2027: ('Not claimed', 'No benefit'), 2028: ('Reduced by earnings', 'No benefit'),
                                      2032: ('Paid', 'No benefit')}),
            (worker(gross=28_000), 2026, {2027: ('Withheld in full', 'No benefit'), 2032: ('Paid', 'No benefit')}),
            (worker(gross=0), 2026, {2027: ('No benefit',) * 2}), (worker(wages=25_560), 2026, {2027: ('Paid', 'No benefit')}),
            (workers(claims=(62, 64), alive=65, share=0.5), 2026, {
                2027: ('Reduced by earnings', 'Not claimed'), 2029: ('Reduced by earnings', 'Withheld in full'), 2031: ('Withheld in full', 'Ended'),
                2032: ('Paid', 'Ended')}),
            (workers(claims=(70, 62), amounts=(0, 10_000), alive=63), 2026, {2027: ('No benefit', 'Paid'), 2029: ('Not claimed', 'Ended'), 2035: ('Paid', 'Ended')}),
            (h5b.changed(workers(amounts=(40_000, 0), alive=63), {SHARE: 0}), 2026, {2028: ('Reduced by earnings', 'No benefit'), 2029: ('No benefit',) * 2}))
        for number, (held, _, wanted) in enumerate(cases_):
            found = view(held)
            for year, words in wanted.items():
                with self.subTest(case=number, year=year):
                    self.assertEqual(tuple(found.ledger(field, year) for field in TIMING), words)

    def test_a_saved_plan_with_a_withheld_benefit_is_read(self) -> None:
        """The reader accepts each year of a couple with two tests and refuses the gross benefit in the place of the one received."""
        held = workers((63, 65), share=0.5, months=(9, 11), wages=140_000, r10=69, r14=0.02, alive=70)
        found, rows = view(held), facts.entry_rows(held)
        sheets = {sheet: {column for name, _, column in found.view.values if name == sheet}
                  for sheet in ('Projection', 'Cash_Flow', 'Healthcare', 'Roth_Access', 'Checks')}
        refused = 0
        for year in c1.years(found):
            row = ledger.FIRST_ROW + year - found.opening
            cells = [{column: found.view.values[sheet, row, column] for column in columns} for sheet, columns in sheets.items()]
            lookback = {column: found.view.values['Projection', row - 2, column] for column in ('AK', 'AG')} if year > found.opening + 2 else None

            def check(own: list[dict[str, Any]], row: int = row, year: int = year, lookback: Any = lookback) -> None:
                """Work the first cells of the saved year out again."""
                scenario._validate_year(row, *own, held.values, held.one_offs, held.conventions.real_wage_growth, lookback_projection=lookback,
                                        computed=rows[year - found.opening - 1])

            with self.subTest(year=year):
                check(cells)
                if found.ledger(TOTAL, year):
                    refused += 1
                    with self.assertRaisesRegex(ScenarioError, r'saved calculation differs'):
                        check([{**cells[0], 'N': found.ledger(h12.TOTAL, year)}, *cells[1:]])
        self.assertEqual(refused, 3)  # 2027 to 2029: in 2030 the wages before the birth month are below the exempt amount

    def test_a_saved_workbook_with_a_withheld_benefit_is_read(self) -> None:
        """A saved engine run is read whole with what was received, and the benefit before the test is refused in its place."""
        entries = {8: 1965, 10: 67, 12: 95_000, 13: 0, 14: 0, 32: 0, AMOUNT: 40_000, CLAIM: 62, BASIS: 1}
        column = ledger.BY_NAME[h12.BENEFIT].column
        found, read = h41.read_back(entries)
        self.assertEqual([year.projection[column] for year in read.years], [found.ledger(h12.BENEFIT, year) for year in c1.years(found)])
        self.assertEqual([year.projection[column] for year in read.years[:6]], [5_280] * 5 + [40_000])
        with self.assertRaisesRegex(ScenarioError, f'^Projection!{column}6: saved calculation differs'):
            h41.read_back(entries, {'Projection': {f'{column}6': 40_000}})

    def test_a_missing_month_is_an_error_of_the_workbook(self) -> None:
        """The reader of a saved workbook says that a month is missing, and names a figure of the law block that cannot be used."""
        with self.assertRaisesRegex(ScenarioError, re.escape(ENGINE_SAYS[MONTH])):
            facts.entry_rows(worker(66, r10=70))
        with self.assertRaisesRegex(ScenarioError, r'^Tax_Tables!B498 needs a number above 0'):
            facts.entry_rows(with_law(worker(), {'B498': 0}))


def work_of(values: Mapping[int, Any]) -> plan_notices.Work:
    """Return the facts of the notice from the rows of Inputs."""
    joint = values[137] == 'Joint'
    return plan_notices.Work(
        ages=(values[8], values[9]), claims=(values[CLAIM], values[THEIR_CLAIM]), amounts=(values[AMOUNT], values[THEIRS]), retires=values[10],
        last_age=values[53], survives=values[54], joint=joint, earners=values[11], share=values[126], survivor=values[SHARE], salary=values[12],
        growth=values[13])


class Notice(unittest.TestCase):
    """What a person is told of benefits that are not credited back, and where."""

    def test_the_words(self) -> None:
        """The notice says what the plan leaves out, whenever wages meet an early claim, and nothing otherwise."""
        self.assertEqual(plan_notices.withheld_text(work_of(worker().values)), TOLD)
        for held in (worker(claim=67), worker(wages=0), worker(gross=0), worker(67, r10=70), h13.single()):
            self.assertEqual(plan_notices.withheld_text(work_of(held.values)), '')

    def test_it_is_shown_whenever_a_benefit_is_withheld(self) -> None:
        """Over ages, claims, deaths, pay and benefits it is shown in exactly the plans with a tested year, so in all that withhold."""
        seen = {True: 0, False: 0}
        for number, held in enumerate(grid()):
            own = h5b.changed(held, {MONTH: 12, THEIR_MONTH: 12})
            untouched = h12.years(saved_ledger.without_earnings_test(own))
            # With an exempt amount of next to nothing every tested benefit loses something.
            tested = [year.benefit_by_owner for year in h12.years(with_law(own, {'B498': 1e-3, 'B499': 1e-3}))]
            applies = tuple(any(one[person] < year.benefit_by_owner[person] for one, year in zip(tested, untouched, strict=True)) for person in (0, 1))
            with self.subTest(number=number):
                self.assertEqual(work_of(own.values).tested, applies)
                self.assertEqual(plan_notices.withheld_text(work_of(own.values)), TOLD if any(applies) else '')
            seen[any(applies)] += 1
        self.assertGreater(min(seen.values()), 100)

    def test_where_it_is_shown(self) -> None:
        """It stands beside the claim age before any calculation, and has a row of its own for the report pages. It counts as no estimate."""
        build = chain.now('formulas')
        self.assertIn(plan_notices.WITHHELD_NOTICE, plan_notices.ROWS)
        self.assertEqual((plan_notices.WITHHELD_NOTICE, build[input_order.SHEET][f'H{input_order.ROWS[CLAIM]}']['']), (159, 'Inputs!B159'))
        self.assertIn(f'"{TOLD}"', build['Inputs']['B159'][''])
        self.assertNotIn('C159', build['Inputs'])


class InCalc(written_rows.LedgerInCalc):
    """The rule in the VBA engine, and the checks and the notice of the workbook, in LibreOffice."""

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every ledger value of each case is Python's by hex, no new field is blank, and the rows no rule uses are filled in."""
        for name, held in cases().items():
            with self.subTest(name=name):
                found = self.compare(name, h5b.changed(held, {143: 2, 152: 91_000, 153: 47_000 if held.values[137] == 'Joint' else None}), (None,))
                places = {written_rows.FIELDS[key[3] - 1].name for key in found}
                self.assertLessEqual(FILLED, places)

    def test_the_first_moved_year_is_the_same(self) -> None:
        """In the first year each recorded plan moves, every field the rule sets is Python's by hex."""
        for name, year in Movement.MOVED['households'].items():
            held = python_baseline_model.inputs(baseline.read(name))
            found, wanted = self.compare(name, held, (None,)), view(held)
            assert year is not None
            own = {written_rows.FIELDS[key[3] - 1].name: value for key, value in found.items() if key[2] == ledger.FIRST_ROW + year - wanted.opening}
            for field in (*WITHHELD, *RECEIVED, TOTAL, h12.BENEFIT, h12.TOTAL):
                self.assertEqual(own[field].hex(), float(wanted.ledger(field, year)).hex(), field)

    def test_the_engine_refuses_what_python_refuses(self) -> None:
        """VBA stops on a missing or wrong month and on a figure it cannot use, in Python's words, and writes no ledger."""
        right, theirs = worker(66, r10=70, month=7), workers((66, 66), (67, 62), months=(None, 7), share=0.5, r10=70)
        told = [(h5b.changed(right, {MONTH: value}), ENGINE_SAYS[MONTH]) for value in (None, 0.0, 13.0, 6.5)]
        told += [(h5b.changed(theirs, {THEIR_MONTH: value}), ENGINE_SAYS[THEIR_MONTH]) for value in (None, 0.0, 13.0, 6.5)]
        told += [(with_law(right, {cell: 0.0}), EXEMPT_REFUSAL) for cell in ('B498', 'B499')]
        for number, (held, reason) in enumerate(told):
            with self.subTest(number=number, reason=reason):
                self.assertTrue(refusal(held))
                base = opening.run_household('h14-refused', theirs if held.values[137] == 'Joint' else right)
                opening.write_supplied(self.folder, replace(base, inputs=held), (None,))
                fixture.write_manifest(self.folder, fixture.Manifest(
                    'ledger', fields_digest(LEDGER_FIELDS), {'households': 1, 'years': len(base.opened)}))
                for answer in ('actual_ledger.txt', 'answered.txt'):
                    (self.folder / answer).unlink(missing_ok=True)
                result = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run', {parity.FOLDER_VARIABLE: str(self.folder)},
                                          done=self.folder / 'done.txt', started=self.folder / 'started.txt', limit=600)
                self.assertEqual(result.status, 'failed', result)
                self.assertIn(reason, result.detail)
                self.assertFalse((self.folder / 'actual_ledger.txt').exists())

    def test_the_sheet_reader_refuses_what_is_no_number(self) -> None:
        """The VBA reader names an error, a text or TRUE by its row in every state, keeps a blank, and passes over a spouse's row in a Single plan."""
        told = [({**state, row: value}, said.format(row)) for row, state in STATES.values() for value, said in (
            ('July', 'Expected a number at Inputs!B{}'), ('7', 'Expected a number at Inputs!B{}'), (True, 'Expected a number at Inputs!B{}'),
            (ERROR, 'Calculation error at Inputs!B{}'), (None, ''), (7, ''))]
        told += [({**PERSON, MONTH: 7, THEIR_MONTH: value}, '') for value in ('July', True, ERROR, None, 13)]
        plain = h5b.literal
        for scenario_number in (1, 3):
            with (self.subTest(scenario=scenario_number),
                  patch.object(h5b, 'literal', lambda value: 'CVErr(2042)' if value == ERROR else plain(value))):
                self.exercise_reader('ExerciseReturns', h5b.reader_source(), h5b.reader_probe(told, scenario_number))

    def test_the_workbook_refuses_and_keeps_the_last_result(self) -> None:
        """The checks of the workbook refuse each entry by its row, and nothing is written over the last result."""
        live.exercise(engine_candidate_workbook.candidate(), self.folder.parent / 'refused', cases=probes())

    def test_the_checks_and_the_notice_agree_with_python(self) -> None:
        """The two checks and the notice of Inputs say of every plan what Python says of it, and an error in any cell gives them no error."""
        assert parity.SOFFICE is not None
        rows = (8, 9, 10, 11, 12, 13, AMOUNT, CLAIM, 53, 54, SHARE, 126, 137, THEIRS, THEIR_CLAIM, MONTH, THEIR_MONTH)
        # LibreOffice counts a logical value as a number and Excel does not, so TRUE says nothing here. Both readers refuse it.
        told: list[tuple[dict[int, Any], str, str]] = []
        for case, said in entry_cases():
            if not any(isinstance(value, bool) for value in case.values()):
                state = PAIR if case[137] == 'Joint' else PERSON
                values = {**dict(h5b.entered({**state, MONTH: 7, THEIR_MONTH: 7} if case[137] == 'Joint' else {**state, MONTH: 7}).values),
                          **{key: 2026 - value if key in (8, 9) else value for key, value in case.items()}}
                told.append((values, said.split(': ', 1)[-1], plan_notices.withheld_text(work_of(values))))
        for held in grid():
            row = asked(held)
            told.append((dict(held.values), STATUS[row] if row else '', plan_notices.withheld_text(work_of(held.values))))
        couple = {**dict(h5b.entered({**SPOUSE, THEIR_MONTH: 7}).values)}
        told += [({**couple, broken: '=NA()'}, '', '') for broken in rows if broken not in (MONTH, THEIR_MONTH)]
        build, book = chain.now('formulas')['Inputs'], Workbook()
        sheet = book.create_sheet('Checks')
        names = {f'I{MONTH}': 1, f'I{THEIR_MONTH}': 2, 'D159': 3, 'E159': 4, 'B159': 5}
        for number, (values, _, _) in enumerate(told, 1):
            places = {}
            for place, source in enumerate(rows, 1):
                cell = sheet.cell(number, place, '=""' if values[source] in (None, '') else values[source])
                places[f'B{source}'] = cell.coordinate
            places |= {name: sheet.cell(number, len(rows) + offset).coordinate for name, offset in names.items()}
            for name, offset in names.items():
                formula = re.sub(r'\b[BDE]\d+\b(?=(?:[^"]*"[^"]*")*[^"]*$)', lambda found, own=places: own[found[0]], build[name][''])
                sheet.cell(number, len(rows) + offset, f'={formula}')
        source_file, target = self.folder.parent / 'months.xlsx', self.folder.parent / 'calculated-months'
        book.save(source_file)
        target.mkdir()
        found = load_workbook(recalculate(source_file, target, self.folder.parent / 'months-profile', parity.SOFFICE, 120), data_only=True)['Checks']
        for number, (values, said, notice) in enumerate(told, 1):
            with self.subTest(entries={key: values[key] for key in rows}):
                first, second, _, _, text = (found.cell(number, len(rows) + offset).value for offset in names.values())
                if '=NA()' in values.values():
                    self.assertTrue(all(value is None or not str(value).startswith('#') for value in (first, second, text)))
                    continue
                self.assertEqual(next((value for value in (first, second) if value != 'OK'), ''), said)
                self.assertEqual(text or '', notice)


def cases() -> dict[str, PlanInputs]:
    """Return the plans both engines price: each month, each level of pay, claims and ages, couples, survivors, prices and recorded plans."""
    recorded = {name: python_baseline_model.inputs(baseline.read(name)) for name in ('ca-joint', 'x-or-joint-o2-conv', 'texas-example')}
    return {
        **{f'h14-month-{month}': worker(65, 62, 24_000.37, 141_840, month, r10=70, r14=0.0251) for month in MONTHS},
        **{f'h14-pay-{pay:g}': worker(gross=40_000, wages=pay, r14=0.02) for pay in (0, 25_560, 25_561, 95_001, 105_560, 300_000)},
        **{f'h14-claim-{claim}': worker(60, claim, 24_000.37, 71_234.56, 9, r10=70, r13=0.01, r14=0.0251) for claim in (62, 64, 66, 67, 70)},
        'h14-saving': worker(r32=25_000, r33=5_000, r34=4_000, r14=0.02), 'h14-full-retirement-amount': h5b.changed(worker(r14=0.02), {BASIS: 2}),
        'h14-pair': workers(share=0.6, r14=0.0196), 'h14-pair-months': workers((63, 65), share=0.5, months=(9, 11), wages=140_000, r10=70, r14=0.02),
        'h14-survivor': workers((63, 65), (62, 64), share=0.4, alive=65, months=(12, 5), r10=70, r14=0.03),
        'h14-survivor-of-the-spouse': workers((63, 63), (62, 62), (0, 30_000), share=0, alive=65, months=(12, None), r10=70),
        'h14-survivor-without-a-share': h5b.changed(workers(alive=64), {SHARE: 0}),
        'h14-prices-fall': worker(r14=-0.03, wages=60_000), 'h14-single': h5b.changed(worker(), {THEIRS: 50_000, THEIR_BASIS: 1, THEIR_MONTH: 14}),
        **{f'h14-{name}': h5b.changed(held, {8: 61, 9: 60 if held.values[137] == 'Joint' else 0, 10: 68, 12: 90_000, CLAIM: 62, AMOUNT: 36_000, BASIS: 1,
                                             MONTH: 10}) for name, held in recorded.items()},
    }


def probes() -> list[reader.Probe]:
    """Return the entries the workbook itself must refuse on the example, and those it must take."""
    # The example's own ages, so the plan keeps its 61 rows.
    works = {'D10': 70, f'D{CLAIM}': 62, 'D137': 'Single', 'D11': 1}
    joint = {**works, 'D137': 'Joint', 'D11': 2, 'D126': 0.5, 'D54': 90, f'D{CLAIM}': 67, f'D{THEIRS}': 9_000, f'D{THEIR_CLAIM}': 62, f'D{THEIR_BASIS}': 1}
    found = [reader.plan(f'month-{value}', {**works, f'D{MONTH}': value}, f'{CELL[MONTH]}: {STATUS[MONTH]}', STATUS[MONTH]) for value in (None, 0, 13, 6.5, 'x', '7')]
    found += [reader.plan(f'spouse-month-{value}', {**joint, f'D{THEIR_MONTH}': value}, f'{CELL[THEIR_MONTH]}: {STATUS[THEIR_MONTH]}', STATUS[THEIR_MONTH])
              for value in (None, 0, 13, 6.5, 'x', '7')]
    found += [reader.plan('month', {**works, f'D{MONTH}': 7}, reader.VALID, reader.VALID),
              reader.plan('spouse-month', {**joint, f'D{THEIR_MONTH}': 7}, reader.VALID, reader.VALID),
              reader.plan('month-not-needed', {**works, 'D10': 67, f'D{MONTH}': None}, reader.VALID, reader.VALID),
              reader.plan('single', {**works, f'D{MONTH}': 7, f'D{THEIR_MONTH}': 'x'}, reader.VALID, reader.VALID)]
    return found


class Movement(chain.ChainTests):
    """What the unit moves: the one recorded plan that works while it is paid, and no other. It fills ten fields."""

    TASK = 'cp5-h1-4'
    MOVED = {'households': {'audit-claim-employed62': 2027}, 'price_paths': {'audit-claim-employed62': None}, 'checks': {'claim/employed62': None}}
    CAUSES = (
        chain.Cause('households', 'audit-claim-employed62', 'The first year is tested', 2027,
                    {WITHHELD[0]: 34_720, RECEIVED[0]: 5_280, h12.TOTAL: 40_000, 'projection.current_year_tax': 19_018.1975}),
        chain.Cause('households', 'audit-claim-employed62', 'The last year of wages', 2031, {WITHHELD[0]: 34_720, RECEIVED[0]: 5_280}),
        chain.Cause('households', 'audit-claim-employed62', 'No wages, so nothing is withheld', 2032, {WITHHELD[0]: 0, RECEIVED[0]: 40_000}))
    FACTS = frozenset(('social_security', 'cash_income', 'benefit_by_owner', 'earnings_test_exempt'))
    # Less of the benefit is income, so the incomes that later surcharges test move in that plan.
    FILLED = FILLED | {h5b.TESTED, h5b.TIERS[0]}
    EDITS: Mapping[str, Mapping[str, tuple[str, ...]]] = {
        'formulas': {
            'Inputs': ('B159', 'C160', 'D159', 'D160', 'E159', 'E160', 'F160', 'I148', 'I149', 'I150', 'I151'), 'Plan Inputs': ('H22',),
            'Report_Data': ('Q10', 'Q9'), 'Summary': ('B36',)},
        'literals': {
            'Inputs': ('A159', 'G146', 'G150', 'G151'), 'Plan Inputs': ('G13', 'G15', 'G21', 'G23', 'H13', 'H15'),
            'Projection': ('CU3', 'CV3', 'CW3', 'CX3', 'CZ3', 'DA3', 'DB3'), 'Report_Data': ('P10', 'P9'), 'Tax_Tables': ('A501', 'B496'),
            'Year_Policy': ('FO3', 'FP3', 'FQ3')},
        'looks': {'Projection': ('sheetData',), 'Report_Data': ('conditionalFormatting', 'sheetData'), 'Tax_Tables': ('sheetData',),
                  'Year_Policy': ('sheetData',)},
        'modules': {
            'EngineFactFields': ('(end)',),
            'EngineFacts': ('(declarations)', '(order)', 'BenefitCells', 'BenefitTiming', 'Calendar', 'EarningsExempt', 'MonthOfBirth', 'OwnerWithheld',
                            'PrepareFacts', 'QuoteBenefit', 'ReceivedCells', 'YearCells', 'YearFacts'),
            'EngineKernel': ('EngineKernel_Policy',),
            'EngineLedger': ('DecisionRows', 'EngineLedger_PathInputs', 'EngineLedger_PolicyRow', 'OpeningRow', 'PostedAmounts', 'RowKinds'),
            'EngineLedgerFields': ('EngineLedgerFields_BlankStaged',), 'EngineSheetRead': ('ReadBaseArea',),
            'EngineSocialSecurity': ('(declarations)', 'EngineSocialSecurity_Tested'), 'EngineWriter': ('ReportText',)}}
    UNUSED = tuple(name for name in h13.Movement.UNUSED if name not in ('primary_birth_month', 'spouse_birth_month', 'earnings_test_exempt'))

    def reference(self, plan: chain.Recorded, year: int) -> Mapping[str, float]:
        """Return the benefits and exempt amounts of a year by the reference, on that plan's own prices and wages.

        The chain does not record the cash the household receives. ``Rule`` holds the household's cash to what its people receive.
        """
        wanted = reference(plan.inputs)[year - plan.opening - 1]
        return {**dict(zip(h12.GROSS, wanted.gross, strict=True)), **dict(zip(WITHHELD, wanted.withheld, strict=True)),
                **dict(zip(RECEIVED, wanted.received, strict=True)), **dict(zip(EXEMPT, wanted.exempt, strict=True)), TOTAL: sum(wanted.withheld),
                h12.TOTAL: sum(wanted.gross), BASE_YEAR: 2027}

    def test_chain_is_the_engine_now(self) -> None:
        """(a, b) The base and every unit's moves are, by hex, what this tree gives in every population."""
        self.hold_the_engine()

    def test_only_the_named_plans_move(self) -> None:
        """(c) One plan moves, from its first year on. Exactly these facts and fields do."""
        self.hold_the_named_plans()

    def test_each_cause(self) -> None:
        """(d) The withheld part starts in the first year and ends with the wages, at the figures typed here."""
        self.hold_each_cause()

    def test_moved_plans_are_the_reference(self) -> None:
        """(e) In every year of the moved plan the benefits and exempt amounts are the reference's, and its cash adds up."""
        self.hold_the_reference()

    def test_unused_inputs_change_no_figure(self) -> None:
        """(f) An input or law block no rule uses yet gives the same figures blank and with a value."""
        self.hold_the_unused_inputs()

    def test_only_the_named_edits(self) -> None:
        """(g) The cells and VBA procedures that change are those typed here."""
        self.hold_the_named_edits()

    def test_the_example_keeps_every_result(self) -> None:
        """No scenario of the example moves, in its base plan or in its market trials: only the new fields are filled."""
        for name, entry in self._moved()['readings'].items():
            with self.subTest(reading=name):
                self.assertEqual(entry['status'], 'words')
                self.assertEqual({field.removeprefix('view.') for field in entry['fields']} - FILLED, set())
        self.assertEqual(list(self._moved().get('tapes', {})), [])


def mutated(file: str, old: str, new: str) -> ModuleType:
    """Return a module of the Python engine with one text of its source replaced, beside the real one."""
    path = Path(__file__).resolve().parents[1] / file
    text = path.read_text(encoding='utf-8')
    if text.count(old) != 1:
        raise ValueError(f'{file} has the old text {text.count(old)} times.')
    module = ModuleType(f'risk_engine.mutant_{path.stem}')
    module.__package__, module.__file__ = 'risk_engine', str(path)
    with patch.dict(sys.modules, {module.__name__: module}):
        exec(compile(text.replace(old, new), file, 'exec'), module.__dict__)  # noqa: S102
    return module


def hand_problems(plan_facts: Any) -> list[str]:
    """List each hand figure of the rule that a way to compute the facts does not give, and each month it asks for or takes wrongly."""
    def first(held: PlanInputs) -> Any:
        """Return the first plan year, or the refusal."""
        try:
            return plan_facts(held).years[0]
        except ValueError as error:
            return str(error)

    found = []
    kept = {name: float(HAND[f'h14.{name}']) for name in ('employed62', 'odd_wages', 'year_of_67_born_in_july', 'december_capped')}
    wanted = {
        'employed62': (worker(), 40_000 - kept['employed62']), 'saver': (worker(r32=25_000), 40_000 - kept['employed62']),
        'odd_wages': (worker(wages=95_001), 40_000 - kept['odd_wages']),
        'july': (worker(66, 62, 30_000, 141_840, 7, r10=70), 30_000 - kept['year_of_67_born_in_july']),
        'december': (worker(66, 62, 3_000, 300_000, 12, r10=70), 3_000 - kept['december_capped']),
        'claim at 67': (worker(66, 67, 30_000, 300_000, 12, r10=70), 30_000.0),
        'no wages, no month': (worker(66, 62, 30_000, 0, r10=70), 30_000.0)}
    for name, (held, figure) in wanted.items():
        year = first(held)
        if isinstance(year, str) or year.social_security != figure or year.benefit_by_owner[0] != figure:
            found.append(name)
    if first(worker(66, 62, 30_000, 141_840, r10=70)) != ENGINE_SAYS[MONTH]:
        found.append('blank month')
    for name, held, step in (('tie', with_law(worker(), {'B498': 2_145}), 0), ('fall', worker(r14=-0.1), 1)):
        try:
            lower = plan_facts(held).years[step].earnings_test_exempt[0]
        except ValueError:
            lower = None
        if lower != float(HAND[{'tie': 'h14.exempt_tie_goes_up', 'fall': 'h14.exempt_does_not_fall'}[name]].split()[0]):
            found.append(name)
    return found


class Reversal(unittest.TestCase):
    """Each registered mistake of the unit changes a hand figure."""

    def test_each_mutant_is_seen(self) -> None:
        """The engine gives every hand figure, and no longer does with any one of the unit's ten mistakes in its source."""
        self.assertEqual(hand_problems(facts.plan_facts), [])
        mutants = [item for item in mutation_cp5.load() if item['task'] == 'cp5-h1-4']
        self.assertEqual((len(mutants), {item['status'] for item in mutants}), (10, {'ready'}))
        for item in mutants:
            with self.subTest(mutant=item['id']):
                module = mutated(item['file'], item['old'], item['new'])
                if item['file'].endswith('social_security.py'):
                    names = [name for name in ('monthly_exempt', 'received', 'tested', 'withheld')]
                    with patch.multiple(facts, **{name: getattr(module, name) for name in names}):
                        self.assertNotEqual(hand_problems(facts.plan_facts), [])
                else:
                    self.assertNotEqual(hand_problems(module.plan_facts), [])


if __name__ == '__main__':
    unittest.main()
