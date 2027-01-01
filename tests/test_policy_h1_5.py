"""Task cp5-h1-5: Missouri splits a couple's taxable Social Security by what each spouse receives.

A joint Missouri return works out the tax of each spouse on their own income, and a benefit is the income of the person it is paid to.
The primary's part of the taxable benefits is the taxable amount x what the primary receives / what both receive, and the spouse has the
rest. With nothing received both parts are 0. A survivor has it all. Each part is then exempt from Missouri tax when its own person is 62
or older. "Received" is after the earnings test, never the gross benefit. Before, each spouse had half, whoever was paid.

``Rule`` holds that in the Python engine against ``reference/social_security.py`` and the hand figures ``h15.*`` and ``cx6.*`` of
``reference/worked_cases.json``. ``EveryPlace`` holds that each quote of a run has the split of its own year. ``InCalc`` holds the VBA
engine, ``Movement`` what moves and ``Reversal`` that each registered mistake is seen. ``NoIncome`` holds that a search
may pass a draw that leaves a couple no income to share: before, a rounding below zero there stopped the run.
"""
from __future__ import annotations

import itertools
import random
import unittest
from collections.abc import Iterator, Mapping, Sequence
from dataclasses import replace
from fractions import Fraction
from types import SimpleNamespace
from typing import Any
from unittest.mock import patch

import mutation_cp5
import policy_moves as chain
import python_baseline as baseline
import python_baseline_model
import saved_ledger
import test_policy_c1 as c1
import test_policy_h1_2 as h12
import test_policy_h1_3 as h13
import test_policy_h1_4 as h14
import test_policy_h5b as h5b
import test_written_rows as written_rows
from policy_reference import social_security
from risk_engine import annual, conversion, facts, ledger, ledger_view, missouri_shared_quote, missouri_tax, state_schedules
from risk_engine.market import FIXED_STRESSES, PathSpec, path_model, plan_ages
from risk_engine.plan_inputs import PlanInputs

HAND = h13.HAND
TAXABLE_BENEFIT, AGI = 'projection.taxable_social_security', 'projection.federal_agi'
STATE_AGI, STATE_TAXABLE, STATE_TAX = (f'projection.{name}' for name in
                                       ('state_adjusted_gross_income', 'state_taxable_income', 'state_income_tax'))
CONVERT, ORDER, OWNER = 47, 48, 97
NEVER = h12.NEVER
# A figure of the reference and of the engine come from different orders of the same sums: they agree to a ten-thousandth of a cent.
CLOSE = 1e-6


def couple(ages: tuple[int, int] = (61, 65), amounts: tuple[Any, Any] = (40_000, 20_000), wages: float = 90_000, saved: float = 30_000,
           share: float = 1, claims: tuple[int, int] = (62, 62), months: tuple[Any, Any] = (7, 7), **changes: Any) -> PlanInputs:
    """Return a Missouri couple of these ages in 2026, with wages to the primary's 67. As it stands it is the household CX6 of the plan."""
    return h14.workers(ages, claims, amounts, wages, share, months, **{'r136': 'MO', 'r32': saved, **changes})


def priced(held: PlanInputs) -> chain.Priced:
    """Price a plan through the annual engine and its written view."""
    return chain.price(c1.model(held))


def parts(year: Any, taxable: float) -> tuple[Fraction, Fraction]:
    """Split a year's taxable benefits by the reference, on what each person receives that year."""
    first, second = year.benefit_by_owner
    return social_security.split_taxable(Fraction(taxable), Fraction(first), Fraction(second))


def reference(model: Any, year: Any, shown: Mapping[str, float]) -> Any:
    """Return the Missouri return of a year from the figures the ledger shows, with each person's own income and benefits."""
    taxable, capital = shown[TAXABLE_BENEFIT], shown['projection.federal_capital_income_in_agi']
    draw, primary_owns = shown['projection.traditional_withdrawal'], model.owner == 0
    eligible = max(0.0, sum(shown[f'projection.{name}'] for name in ('federal_ordinary_tax', 'federal_ltcg_tax', 'additional_federal_amt'))
                   - shown['healthcare.marketplace_tax_credit'])
    if year.filing_status == 'Single':
        people = (missouri_tax.MissouriOwner(year.age, shown[AGI], capital, taxable, qualified_private_pension=draw),)
    else:
        own, theirs = map(float, parts(year, taxable))
        common = sum(shown[f'projection.{name}'] for name in ('other_taxable_income', 'taxable_account_interest', 'qualified_dividends')) + capital
        first = (year.primary_wages - year.deferral_by_owner[0] - year.primary_hsa_contribution + common / 2 + own
                 + (draw + shown['projection.roth_conversion']) * primary_owns)
        people = tuple(missouri_tax.MissouriOwner(age, income, capital / 2, benefits, qualified_private_pension=pension)
                       for age, income, benefits, pension in ((year.age, first, own, draw * primary_owns),
                                                              (year.spouse_age, shown[AGI] - first, theirs, draw * (not primary_owns))))
    scale = year.tax_index / (1 + year.dating_rate)
    return missouri_tax._estimate_owner_tax(people, eligible, (shown['year_policy.state_federal_deduction'], 0.0),
                                            lambda amount: missouri_shared_quote.chart_tax(amount, scale))


SHOWN = (AGI, TAXABLE_BENEFIT, STATE_AGI, STATE_TAXABLE, STATE_TAX, 'healthcare.marketplace_tax_credit', 'year_policy.state_federal_deduction',
         *(f'projection.{name}' for name in ('federal_capital_income_in_agi', 'traditional_withdrawal', 'federal_ordinary_tax', 'federal_ltcg_tax',
                                             'additional_federal_amt', 'other_taxable_income', 'taxable_account_interest', 'qualified_dividends',
                                             'roth_conversion')))


def shown_in(view: ledger_view.View, step: int) -> dict[str, float]:
    """Return the figures of a plan year that the state return starts from and ends in, as the ledger shows them."""
    places = {name: ledger.BY_NAME[name] for name in SHOWN}
    return {name: view.values[field.sheet, ledger.FIRST_ROW + step - (field.sheet == 'Year_Policy'), field.column] or 0.0
            for name, field in places.items()}


def off(model: Any, years: Sequence[Any], view: ledger_view.View) -> list[str]:
    """List each year in which the state return the ledger shows is not the reference's."""
    wrong = []
    for step, year in enumerate(years, 1):
        shown = shown_in(view, step)
        wanted = reference(model, year, shown)
        for name, figure in ((STATE_AGI, sum(wanted.owner_adjusted_gross_income)), (STATE_TAXABLE, sum(wanted.owner_taxable_income)),
                             (STATE_TAX, wanted.total_tax)):
            if abs(shown[name] - figure) > CLOSE:
                wrong.append(f'{year.year} {name}: {shown[name]!r}, not {figure!r}')
    return wrong


def base_off(held: PlanInputs) -> list[str]:
    """List the years of a plan's base plan that are not the reference."""
    found = priced(held)
    return off(found.model, h12.years(held), found.view)


def saver(order: int = 1, convert: float = 0, owner: int = 1, **changes: Any) -> PlanInputs:
    """Return a Missouri couple of 63 and 61 with all three accounts and Marketplace cover, who are paid 9,000 and 27,000 a year."""
    held = python_baseline_model.inputs(baseline.read('x-mo-joint-o2-conv-aca'))
    entries = {8: 62, 9: 60, 10: 62, 53: 84, 54: NEVER, h12.AMOUNT: 9_000, h12.CLAIM: 62, h12.THEIRS: 27_000, h12.THEIR_CLAIM: 62, h13.BASIS: 1,
               h13.THEIR_BASIS: 1, CONVERT: convert, ORDER: order, OWNER: owner}
    return h5b.changed(held, {**entries, **{int(row[1:]): value for row, value in changes.items()}})


def grid() -> Iterator[tuple[str, PlanInputs]]:
    """Yield couples by age, benefit, wages and life of the spouse, then by order of withdrawal, conversion and owner of the account."""
    for ages, amounts, alive in itertools.product(((61, 65), (65, 57), (57, 65), (69, 71)), ((30_000, 12_000), (0, 30_000), (30_000, 0)),
                                                  (NEVER, 66)):
        yield (f'{ages} {amounts} alive {alive}',
               couple(ages, amounts, 70_000, 5_000, 0.6, alive=alive, r14=0.02, r52=30_000, r87=0, r88=125, r53=ages[0] + 12))
    for order, convert, owner in itertools.product((1, 2), (0, 30_000), (1, 2)):
        yield f'order {order}, conversion {convert}, owner {owner}', saver(order, convert, owner)


def stressed(held: PlanInputs, stress: Any) -> tuple[Any, Any, tuple[float, ...]]:
    """Return the model of a fixed stress of the market trials, the facts of its years and its prices."""
    ages = plan_ages(held, held.values[53])
    returns, prices = tuple((0.01, 0.02, 0.03, 0.02) for _ in ages), tuple(0.03 * (-1) ** step for step in range(len(ages)))
    spec = PathSpec(stress.code, returns, prices, held.values[53], stress.medical_floor, False)
    return path_model(held, spec), h12.years(held, prices), returns


def household_of(share: float) -> annual.SharedHousehold:
    """Return a household with nothing but a share of the benefits."""
    return annual.SharedHousehold(primary_benefit_share=share, primary_wages=0.0, primary_deferral=0.0, primary_hsa=0.0, other_income=0.0,
                                  account_owner=1, marketplace=(0.0, 0.0, 0.0))


class Rule(unittest.TestCase):
    """The split in the Python engine."""

    def hold(self, name: str, held: PlanInputs, year: int = 2027) -> chain.Priced:
        """Require that the engine splits a year's taxable benefits as the hand figure does, and that every year is the reference's."""
        found = priced(held)
        share = found.model.periods[year - found.opening - 1].primary_benefit_share
        taxable = found.ledger(TAXABLE_BENEFIT, year)
        own = share * taxable
        for figure, wanted in zip((own, taxable - own), HAND[name].split(), strict=True):
            self.assertAlmostEqual(figure, float(wanted), delta=CLOSE, msg=name)
        self.assertEqual(base_off(held), [])
        return found

    def test_split_by_received(self) -> None:
        """Paid 5,000 and 15,000, 11,100 is 2,775 and 8,325. In CX6 the earnings test leaves 7,780 of 40,000: 6,613 and 17,000."""
        found = self.hold('cx6.taxable_split', couple())
        self.assertEqual([found.ledger(field, 2027) for field in h14.RECEIVED], list(map(float, HAND['cx6.received'].split())))
        self.assertEqual(found.ledger(AGI, 2027), float(HAND['cx6.agi']))
        share = annual.primary_share(5_000, 15_000)
        self.assertEqual((share * 11_100, 11_100 - share * 11_100), tuple(map(float, HAND['h15.both'].split())))

    def test_the_tax_of_the_worked_household(self) -> None:
        """CX6 by hand: 25,100 less 15% of the federal tax, in shares of 80% and 20%. Halves gave 86% and 14%."""
        found = priced(couple())
        # Income of 60,000 + 6,613 = 66,613 of 83,613 is 80%. Both are over 62, so all of the benefits are exempt.
        deduction = 0.15 * found.ledger('projection.federal_ordinary_tax', 2027)
        taxable = 83_613 - 34_900 - 23_613 - deduction
        self.assertAlmostEqual(found.ledger(STATE_TAXABLE, 2027), taxable, delta=CLOSE)
        tax = sum(missouri_shared_quote.chart_tax(taxable * percent / 100, 1.0) for percent in (80, 20))
        self.assertAlmostEqual(found.ledger(STATE_TAX, 2027), tax, delta=CLOSE)
        self.assertNotAlmostEqual(tax, sum(missouri_shared_quote.chart_tax(taxable * percent / 100, 1.0) for percent in (86, 14)), places=1)

    def test_spouse_under_62(self) -> None:
        """A spouse of 60 is paid nothing: all is the primary's and exempt. Only the part of a person of 62 or more is ever exempt."""
        self.assertEqual((annual.primary_share(5_000, 0), HAND['h15.spouse_none']), (1.0, '11100 0'))
        for ages, claims in (((66, 59), (62, 62)), ((59, 66), (62, 62)), ((66, 59), (62, 67))):
            held = couple(ages, (24_000, 24_000), 0, 0, claims=claims, r52=60_000, r87=0, r88=125)
            found, year = priced(held), h12.years(held)[0]
            taxable = found.ledger(TAXABLE_BENEFIT, 2027)
            exempt = found.ledger(STATE_AGI, 2027) - found.ledger(STATE_TAXABLE, 2027) - found.ledger('year_policy.state_federal_deduction', 2027)
            exempt -= 0.15 * found.ledger('projection.federal_ordinary_tax', 2027)
            with self.subTest(ages=ages, claims=claims):
                self.assertGreater(taxable, 0)
                self.assertAlmostEqual(exempt, float(sum(part for part, age in zip(parts(year, taxable), ages, strict=True) if age + 1 >= 62)),
                                       delta=CLOSE)
                self.assertEqual(base_off(held), [])

    def test_nothing_received(self) -> None:
        """Before a claim, and with all of it withheld, both parts are 0 and nothing is divided. One benefit is wholly its owner's."""
        self.assertEqual((annual.primary_share(0, 0), HAND['h15.none']), (0.0, '0 0'))
        for held in (couple(amounts=(0, 0)), couple((55, 55), claims=(67, 70)), couple(amounts=(28_000, 0), wages=95_000)):
            self.assertEqual(priced(held).model.periods[0].primary_benefit_share, 0.0)
            self.assertEqual(base_off(held), [])
        self.assertEqual({period.primary_benefit_share for period in priced(couple(amounts=(0, 20_000))).model.periods}, {0.0})
        self.assertEqual({period.primary_benefit_share for period in priced(couple(amounts=(40_000, 0))).model.periods}, {1.0})

    def test_a_survivor_has_all_of_it(self) -> None:
        """From the first year alone all of the benefit is the primary's, who files alone."""
        held = couple((63, 65), alive=65, r53=80)
        found = priced(held)
        for period, year in zip(found.model.periods, h12.years(held), strict=True):
            self.assertEqual(period.primary_benefit_share == 1.0, year.survivor)
            self.assertEqual(period.filing_status == 'Single', year.survivor)
        self.assertEqual(base_off(held), [])

    def test_every_year_is_the_reference(self) -> None:
        """In each year of each couple the state income, taxable income and tax are those of the reference on the year's own amounts."""
        shares = set()
        for name, held in grid():
            with self.subTest(plan=name):
                self.assertEqual(base_off(held), [])
            shares |= {period.primary_benefit_share for period in priced(held).model.periods}
        self.assertGreater(len(shares - {0.0, 0.5, 1.0}), 10)

    def test_a_share_outside_its_range_is_refused(self) -> None:
        """The quote takes a share from 0 to 1 and nothing else."""
        household = household_of(0.5)
        for share in (-0.01, 1.01, float('nan')):
            with self.subTest(share=share), self.assertRaisesRegex(ValueError, "The primary's share of Social Security is from 0 to 1."):
                replace(household, primary_benefit_share=share)

    def test_a_replay_of_v170_has_equal_halves(self) -> None:
        """A model that replays a v1.7.0 record splits in halves, as that release did. A plan of this release does not."""
        record = baseline.read('mo-joint')
        for as_recorded, wanted in ((True, {0.5}), (False, {0.0, 1.0})):
            model = python_baseline_model.model(record, as_recorded=as_recorded)
            self.assertEqual({period.primary_benefit_share for period in model.periods}, wanted)


class EveryPlace(unittest.TestCase):
    """Each quote of a run splits by the year it prices: the base plan, its searches and comparison, the market trials and the stresses."""

    def seen(self, held: PlanInputs, run: Any, years: Sequence[Any]) -> int:
        """Run something and require that each household it quotes has the share of one of these years, beside that year's own amounts."""
        own, built = annual.SharedHousehold, []

        def kept(*arguments: Any, **named: Any) -> Any:
            """Build the household as the engine does, and keep it."""
            built.append(own(*arguments, **named))
            return built[-1]

        with patch.object(annual, 'SharedHousehold', kept):
            run()
        wanted = {(annual.primary_share(*year.benefit_by_owner), year.primary_wages, year.aca) for year in years}
        self.assertEqual({(one.primary_benefit_share, one.primary_wages, one.marketplace) for one in built} - wanted, set())
        self.assertGreaterEqual(len(built), len(years))
        return len(built)

    def test_the_base_plan_and_its_comparison(self) -> None:
        """Both orders of withdrawal, with a conversion: the plan, and the conversion amounts it is compared with."""
        for order in (1, 2):
            held = saver(order, 20_000, r8=60, r10=66, r12=80_000, r11=1)
            model = c1.model(held)
            with self.subTest(order=order):
                self.seen(held, lambda: model.run(model.baseline_returns, audit=True), h12.years(held))
                self.seen(held, lambda: conversion.compare(conversion.opening_of(model)), h12.years(held))

    def test_the_market_trials_and_the_stresses(self) -> None:
        """On a path of prices each year has the split of that path, and the return it shows is the reference's."""
        for order in (1, 2):
            held = saver(order, 20_000, r8=60, r10=66, r12=80_000, r11=1)
            for stress in FIXED_STRESSES:
                with self.subTest(order=order, stress=stress.code):
                    model, years, returns = stressed(held, stress)
                    self.seen(held, lambda: model.run(returns, audit=False), years)
                    self.assertEqual(off(model, years, ledger_view.written_view(model, model.run(returns, audit=True).years)), [])


# Seven couples whose run stopped at the year in front, on the prices and returns that the seed at the end draws. The search for that year's
# draw passes an amount at which the loss of a sale is as large as the couple's other income, and the sum of the two is a rounding below
# zero. The draw it settles on is larger. Each is (year, ages, benefits, claims, wages, the primary's share of them, entries, seed).
STOPPED: tuple[tuple[int, tuple[int, int], tuple[int, int], tuple[int, int], float, float, dict[str, Any], float], ...] = (
    (2040, (58, 58), (0, 0), (65, 63), 150_000, 0, {'r14': 0.031, 'r48': 1, 'r97': 1, 'r53': 75, 'r26': 1_405_625, 'r25': 82_229,
                                                   'r27': 2_106, 'r37': 43_920, 'r10': 63, 'r32': 8_000}, 0.5597869634325655),
    (2033, (62, 65), (0, 0), (63, 64), 40_000, 0, {'r14': 0.06, 'r48': 1, 'r97': 2, 'r53': 90, 'r26': 618_864, 'r25': 325_913,
                                                  'r27': 192_867, 'r37': 70_307, 'r10': 62}, 0.8904004460355311),
    (2034, (69, 59), (0, 0), (66, 68), 90_000, 0.3, {'alive': 79, 'r14': 0.031, 'r48': 1, 'r97': 2, 'r53': 95, 'r26': 444_436, 'r25': 492_127,
                                                    'r27': 185_156, 'r37': 78_616, 'r10': 69, 'r32': 8_000}, 0.15108519841367052),
    (2028, (71, 73), (3_768, 49_616), (65, 68), 150_000, 1, {'alive': 74, 'r14': 0.06, 'r48': 2, 'r97': 1, 'r53': 82, 'r26': 430_716,
                                                            'r25': 5_701, 'r27': 280_072, 'r37': 98_728, 'r10': 71, 'r32': 8_000},
     0.8146614995113722),
    (2035, (55, 69), (53_312, 3_427), (69, 64), 0, 1, {'alive': 66, 'r14': 0.06, 'r48': 2, 'r97': 1, 'r53': 65, 'r26': 1_036_389,
                                                      'r25': 402_878, 'r27': 109_874, 'r37': 88_333, 'r10': 68}, 0.8536179478317771),
    (2030, (56, 66), (24_354, 51_909), (65, 69), 0, 0.3, {'r48': 2, 'r47': 60_000, 'r97': 1, 'r53': 67, 'r26': 528_434, 'r25': 20_025,
                                                         'r27': 258_112, 'r37': 34_230, 'r10': 66}, 0.8239449500899282),
    (2034, (68, 58), (25_433, 16_541), (68, 64), 0, 1, {'r48': 1, 'r97': 2, 'r53': 85, 'r26': 993_499, 'r25': 401_394, 'r27': 182_048,
                                                       'r37': 85_870, 'r10': 68, 'r32': 8_000}, 0.2492338612139856))


class NoIncome(unittest.TestCase):
    """A joint Missouri return with no income above zero has no taxable income to share, and owes nothing."""

    def test_the_couples_that_stopped_are_priced(self) -> None:
        """Each run asks for a draw with a rounding below zero of income, in the year that stopped, and every year's return is the reference's."""
        own, asked = state_schedules._Ops.share_lookup, set()

        def kept(ops: Any, sch: Any, first: Any, other: Any, income: Any) -> Any:
            """Keep whether the income to share is a rounding below zero, and split it as the engine does."""
            asked.add(-1e-9 < income[0] < 0)
            return own(ops, sch, first, other, income)

        self.enterContext(patch.object(state_schedules._Ops, 'share_lookup', kept))
        for stopped, ages, amounts, claims, wages, share, entries, seed in STOPPED:
            held = couple(ages, amounts, wages, 0, share, claims, **{'alive': NEVER, 'r14': 0, 'r52': 0, 'r47': 0, 'r87': 0, **entries})
            draws, count = random.Random(seed), len(h12.years(held))
            path = tuple(draws.choice((-0.01, 0, 0.02, 0.05, 0.09)) for _ in range(count))
            returns = tuple((draws.uniform(-0.2, 0.25), draws.uniform(-0.1, 0.1), 0.03, 0.02) for _ in range(count))
            model = path_model(held, PathSpec('x', returns, path, held.values[53], 0, False))
            with self.subTest(ages=ages, year=stopped):
                asked.clear()
                found = model.run(returns, audit=True).years
                self.assertIn(True, asked)
                self.assertIn(stopped, [year.year for year in found])
                self.assertEqual(off(model, h12.years(held, path), ledger_view.written_view(model, found)), [])


def cases() -> dict[str, PlanInputs]:
    """Return the plans both engines price: each owner, age, claim, year of withholding and survivor, and the recorded Missouri plans."""
    return {
        'h15-cx6': couple(r14=0.02), 'h15-halves': couple((66, 66), (15_000, 15_000), 0, 0, r52=50_000, r87=0, r88=125),
        'h15-spouse-only': couple(amounts=(0, 20_000), r14=0.02), 'h15-primary-only': couple(amounts=(40_000, 0), r14=0.02),
        'h15-spouse-under-62': couple((66, 57), (24_000.37, 9_999.99), 0, 0, r52=60_000, r87=0, r88=125, r14=0.0251),
        'h15-primary-under-62': couple((57, 66), (24_000.37, 9_999.99), 90_000, 5_000, 0.3, r14=0.0251),
        'h15-all-withheld': couple(amounts=(28_000, 0), wages=95_000), 'h15-survivor': couple((63, 65), alive=66, r14=0.03),
        'h15-single': h5b.changed(couple(r14=0.02), {137: 'Single', 9: 0, 11: 1}),
        **{f'h15-order-{order}-owner-{owner}': saver(order, 20_000, owner) for order in (1, 2) for owner in (1, 2)},
        **{f'h15-{name}': python_baseline_model.inputs(baseline.read(name))
           for name in ('mo-joint', 'mo-single', 'x-mo-joint-o2-conv-aca', 'x-mo-joint-survivor-sales')},
        'h15-kansas': couple(r136='KS', r14=0.02), 'h15-oregon': couple(r136='OR', r14=0.02), 'h15-texas': couple(r136='TX', r14=0.02),
    }


class InCalc(written_rows.LedgerInCalc):
    """The split in the VBA engine, in LibreOffice."""

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every ledger value of each case is Python's by hex, on the plan's prices and on a path of returns and prices."""
        for name, held in cases().items():
            with self.subTest(name=name):
                self.compare(name, held, (None,))


class Movement(chain.ChainTests):
    """What the unit moves: the three recorded Missouri couples whose whole benefit is one person's, and no other. It fills no field."""

    TASK = 'cp5-h1-5'
    MOVED = {'households': {'mo-joint': 2066, 'x-mo-joint-o2-conv-aca': 2035, 'x-mo-joint-survivor-sales': 2029},
             'price_paths': {'mo-joint': None, 'x-mo-joint-o2-conv-aca': None, 'x-mo-joint-survivor-sales': None}}
    # In 2071 the primary has 219,654 of 262,043, or 84%, where halves of the benefits gave 64%. So less of the taxable income is in the
    # spouse's low brackets: 1,510.27 for 1,324.72. The split moves in the other two plans as well, from 50 to 70% in 2029 and from 77 to
    # 96% in 2035, but the tax does not: in the first both spouses stay in the top bracket, and in the second nothing is taxable. Only the
    # last bits of the sums differ. The counters of Funding_Detail (pieces walked, and jumps with and without a step) move too, on 64 cells
    # of mo-joint, 144 of x-mo-joint-o2-conv-aca and 38 of x-mo-joint-survivor-sales. The record of the plans does not hold that sheet.
    CAUSES = (
        chain.Cause('households', 'mo-joint', 'The first year with a taxed benefit', 2066, {STATE_TAX: 372.16}),
        chain.Cause('households', 'mo-joint', 'The largest move, 185.56 more', 2071, {STATE_TAX: 1_510.27}),
        chain.Cause('households', 'mo-joint', 'The last year, 5.70 less', 2086, {STATE_TAX: 8_121.56}),
        chain.Cause('households', 'x-mo-joint-o2-conv-aca', 'The split moves, but nothing is taxable: only the last bits', 2035, {STATE_TAX: 0}),
        chain.Cause('households', 'x-mo-joint-survivor-sales', 'The split moves, but both stay in the top bracket: only the last bits', 2029, {STATE_TAX: 1_463.44}))
    # A lower balance earns less, so the incomes that later surcharges test move in mo-joint.
    FILLED = frozenset((h5b.TESTED,))
    EDITS: Mapping[str, Mapping[str, tuple[str, ...]]] = {'modules': {
        'EngineQuote': ('(declarations)',), 'EngineSocialSecurity': ('(declarations)', '(order)', 'EngineSocialSecurity_PrimaryShare'),
        'EngineSchedule': ('(order)', 'AboveZero', 'RatioLookup'), 'EngineState': ('PriceMissouri',), 'EngineYear': ('EngineYear_PolicyPlaces',)}}
    UNUSED = h14.Movement.UNUSED
    ROUNDING = 1e-9

    def reference(self, plan: chain.Recorded, year: int) -> Mapping[str, float]:
        """Return the state return of a year by the reference, on that plan's own incomes, draws and benefits."""
        name = next(name for name in self.MOVED['households'] if chain.household_inputs(name) == plan.inputs)
        # As this unit left it: the senior deduction of cp5-m1 moves the income and the draws of one of the three.
        found = priced(saved_ledger.without_senior_deduction(chain.household_inputs(name)))
        step = year - found.opening
        wanted = reference(found.model, h12.years(plan.inputs)[step - 1], shown_in(found.view, step))
        return {STATE_AGI: sum(wanted.owner_adjusted_gross_income), STATE_TAXABLE: sum(wanted.owner_taxable_income), STATE_TAX: wanted.total_tax}

    def test_chain_is_the_engine_now(self) -> None:
        """(a, b) The base and every unit's moves are, by hex, what this tree gives in every population."""
        self.hold_the_engine()

    def test_only_the_named_plans_move(self) -> None:
        """(c) Three plans move, from the years typed here on. No fact moves."""
        self.hold_the_named_plans()

    def test_each_cause(self) -> None:
        """(d) The state tax of the first, the largest and the last move is the figure typed here."""
        self.hold_each_cause()

    def test_moved_plans_are_the_reference(self) -> None:
        """(e) In every year of the moved plans the state return is the reference's, and the year's cash adds up."""
        self.hold_the_reference()

    def test_unused_inputs_change_no_figure(self) -> None:
        """(f) An input or law block no rule uses yet gives the same figures blank and with a value."""
        self.hold_the_unused_inputs()

    def test_only_the_named_edits(self) -> None:
        """(g) No cell of the workbook changes. The VBA procedures that do are those typed here."""
        self.hold_the_named_edits()

    def test_the_example_keeps_every_result(self) -> None:
        """No scenario of the example moves, in its base plan or in its market trials, and no audit check does."""
        self.assertEqual([population for population in ('readings', 'tapes', 'checks') if self._moved().get(population)], [])


def exempt_of_the_spouse(missouri: Any, benefits: float, share: float) -> float:
    """Return what stays taxable of an income of benefits alone when only the spouse is 62 or older, to the last bit."""
    model = c1.model(couple())
    state = replace(model.periods[0].year_tax.state, primary_age=60, spouse_age=66, federal_deduction=0.0)
    income = SimpleNamespace(household=household_of(share), investment_interest=0.0, qualified_dividends=0.0, state_exempt_interest=0.0)
    notes: dict[str, float] = {}
    amounts = {'federal_agi': benefits, 'taxable_ss': benefits, 'federal_capital': 0.0, 'traditional_draw': 0.0, 'conversion': 0.0,
               'eligible_federal_tax': 0.0, 'retained_share': 1.0}
    missouri(state_schedules._Ops(None, notes), state, income, {name: (value, 0.0, 0.0) for name, value in amounts.items()})
    return notes['taxable']


def hand_problems(plan_facts: Any = facts.plan_facts, share: Any = annual.primary_share, missouri: Any = state_schedules._missouri) -> list[str]:
    """List what these ways to compute the split do not give: the hand figures, and a spouse's part that is the rest of the primary's."""
    found = []
    for name, taxable, received in (('h15.both', 11_100, (5_000, 15_000)), ('h15.spouse_none', 11_100, (5_000, 0)), ('h15.none', 0, (0, 0)),
                                    ('cx6.taxable_split', 23_613, plan_facts(couple()).years[0].benefit_by_owner)):
        own = share(*received) * taxable
        if any(abs(figure - float(wanted)) > CLOSE for figure, wanted in zip((own, taxable - own), HAND[name].split(), strict=True)):
            found.append(name)
    for benefits in (20_000.37 + 1_237.11 * step for step in range(20)):
        own = 0.3 * benefits
        if exempt_of_the_spouse(missouri, benefits, 0.3) != benefits - (benefits - own):
            found.append(f'the rest of {benefits}')
    return found


class Reversal(unittest.TestCase):
    """Each registered mistake of the unit changes a hand figure."""

    def test_each_mutant_is_seen(self) -> None:
        """The engine gives every hand figure, and no longer does with any one of the unit's three mistakes in its source."""
        self.assertEqual(hand_problems(), [])
        mutants = {item['id']: item for item in mutation_cp5.load() if item['task'] == 'cp5-h1-5'}
        self.assertEqual({name: item['status'] for name, item in mutants.items()},
                         dict.fromkeys(('h15.half_each', 'h15.by_gross', 'h15.own_rounding'), 'ready'))
        for name, item in mutants.items():
            with self.subTest(mutant=name):
                module = h14.mutated(item['file'], item['old'], item['new'])
                planted = {'social_security': ('share', 'primary_share'), 'facts': ('plan_facts', 'plan_facts'),
                           'state_schedules': ('missouri', '_missouri')}[item['file'].rsplit('/', 1)[1].removesuffix('.py')]
                self.assertNotEqual(hand_problems(**{planted[0]: getattr(module, planted[1])}), [])


if __name__ == '__main__':
    unittest.main()
