"""The deduction for people aged 65 or over, inside the tax quote of both engines (task cp5-m1, the quote part).

The law figures arrive as arguments, from the ``senior_deduction`` block of ``Tax_Tables``. ``test_policy_m1`` holds what the
plans give the quote and what moves. Here:

- ``Rule`` prices the worked cases of cp5-m1 that one quote can hold, against ``tests/reference``.
- ``Knots`` walks the draw through the two points where the deduction starts to fall and is gone.
- ``NothingMoves`` shows that without the deduction, as v1.7.0 is replayed, the recorded populations' answers are the same bits.
- ``Reversal`` runs the registered mistakes.
- ``Offline`` runs the VBA quote in an interpreter on a part of the grid, and ``InCalc`` in LibreOffice on all of it.

The reference prices in fractions and the engine in doubles, so an amount is held to a millionth of a dollar.
"""
from __future__ import annotations

import unittest
from collections import Counter
from collections.abc import Iterator
from dataclasses import fields, replace
from decimal import Decimal
from fractions import Fraction
from functools import cache
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any
from unittest import mock

import engine_parity as parity
import engine_quote_fixture as fixture
import law_sources
import mutation_cp5
import python_baseline as baseline
from policy_reference import LAW, MODULES, worked_cases
from pyopenvba.interpreter import Interpreter
from risk_engine.facts import law_cells
from risk_engine.funding import FundingInputs, solve_funding
from risk_engine.owned_brokerage import BrokerageAmounts, BrokerageOwnership
from risk_engine.plan_inputs import load_plan_inputs
from risk_engine.quote import QuoteFacts, quote, quote_cash, quote_facts
from risk_engine.quote_local import local_quote
from risk_engine.state_quote import SharedHousehold
from risk_engine.tax import NO_SENIOR_DEDUCTION, SeniorDeductionLaw, TaxInputs, TaxResult, TaxTables, YearTax
from state_policy import (
    CALIFORNIA_POLICY, FLORIDA_POLICY, KANSAS_SHARED_POLICY, MISSOURI_POLICY, OREGON_SHARED_POLICY, StatePolicy,
)

ROOT = Path(__file__).resolve().parents[1]
VBA = ROOT / 'tools' / 'vba' / 'engine' / 'EngineQuote.bas'
CASH = MODULES['cash']
F = Fraction
HAND = worked_cases.hand_figures()
EXACT = 1e-6
STATUS = {'Single': 'single', 'MFJ': 'mfj'}
RULES = ('SeniorPhaseOut', 'SeniorDeductionGone')
# The four places the deduction adds to the facts vector, after every place that was there.
PLACES = ('SENIOR_PEOPLE', 'SENIOR_AMOUNT', 'SENIOR_PHASEOUT_RATE', 'SENIOR_PHASEOUT_START')
# The digest of the recorded populations' facts, requests and answers before the quote knew the deduction
# (test_engine_quote_parity.POPULATION_DIGEST at 3661490e).
BEFORE = '1faddd0426b6225e9834e0bc4d2a1a9e0540902eddbcdf95a556381a1dbcf30b'
# The grid of the comparison with VBA: years, requests and values.
GRID = {'cases': 25, 'requests': 8278, 'values': 147298, 'refused': 106, 'percents': 0, 'digits': 0}


def block_law() -> SeniorDeductionLaw:
    """Return the figures of the source block of Tax_Tables, in its order."""
    amount, rate, single, joint, first, last = (float(row.figures[0]) for row in law_sources.BLOCKS['senior_deduction'].table)
    return SeniorDeductionLaw(amount, rate, single, joint, int(first), int(last))


BLOCK = block_law()


@cache
def tables(policy: StatePolicy = FLORIDA_POLICY) -> TaxTables:
    """Return the tax tables of the tracked workbook, with one state's policy."""
    return TaxTables.from_cells(law_cells(load_plan_inputs(baseline.WORKBOOK)), state_policy=policy)


def year_tax(filing: str, ages: tuple[int, int], year: int = 2027, *, policy: StatePolicy = FLORIDA_POLICY,
             law: SeniorDeductionLaw | None = BLOCK, index: float = 1.) -> YearTax:
    """Return a year's tax at the 2027 amounts, with the deduction of ``year``."""
    priced = tables(policy).for_year(2027, 0., 1., filing, *ages)
    return replace(priced, senior=tables(policy).for_year(year, 0., index, filing, *ages, senior_law=law).senior)


def household(**given: Any) -> SharedHousehold:
    """Return the amounts a state asks about a household: equal benefits, and nothing else but what is given."""
    held = {'primary_benefit_share': .5, 'primary_wages': 0., 'primary_deferral': 0., 'primary_hsa': 0., 'other_income': 0.,
            'account_owner': 1, 'marketplace': (0., 0., 0.)}
    return SharedHousehold(**{**held, **given})


def facts(tax: YearTax, income: TaxInputs, *, spending: float = 0., cash: float | None = None, **given: Any) -> QuoteFacts:
    """Return a year's quote facts: the income as cash, and one traditional account unless others are given."""
    held = {'taxable_available': 0., 'traditional_available': 400_000., 'roth_available': 0., 'mandatory': 0., 'headroom': 0.,
            'opening_traditional': 400_000., 'basis_ratio': 0., 'requested_conversion': 0., 'order': 1,
            'conversion_allowed': False, **given}
    return quote_facts(tax, income, FundingInputs(income.ordinary_income if cash is None else cash, spending, 0., 0., **held))


def priced(filing: str, ages: tuple[int, int], income: float, year: int = 2027) -> TaxResult:
    """Price ordinary income alone."""
    return year_tax(filing, ages, year).evaluate(TaxInputs(float(income)), 0., 0., 0.)


def allowed(filing: str, ages: tuple[int, int], agi: float, year: int = 2027) -> float:
    """Return the deduction at one income."""
    return year_tax(filing, ages, year).senior.at(float(agi))


class Rule(unittest.TestCase):
    """The worked cases of the plan, against the independent reference."""

    def near(self, got: float, expected: Fraction | Decimal | str | int) -> None:
        """Hold an amount to a millionth of a dollar."""
        self.assertAlmostEqual(got, float(F(expected)), delta=EXACT)

    def both(self, name: str, filing: str, ages: tuple[int, int], income: float, year: int = 2027) -> None:
        """Hold a deduction and the tax to a hand figure written 'deduction / tax'."""
        deduction, tax = HAND[name].split(' / ')
        found = priced(filing, ages, income, year)
        self.near(allowed(filing, ages, income, year), deduction)
        self.near(found.total_tax, tax)

    def test_the_block_holds_the_law(self) -> None:
        """The figures the quote is given are those of the reference."""
        self.assertEqual([F(str(getattr(BLOCK, item.name))) for item in fields(BLOCK)],
                         [F(LAW.value(f'fed.senior_deduction.{name}')) for name in
                          ('amount', 'phaseout_rate', 'phaseout_start.single', 'phaseout_start.mfj')]
                         + [F(year) for year in LAW.values('fed.senior_deduction.years')])

    def test_first_and_last_year(self) -> None:
        """2025 to 2028 only: a year before and a year after give nothing."""
        for year in (2024, 2025, 2027, 2028, 2029):
            with self.subTest(year=year):
                self.both(f'm1.single_60000.{year}', 'Single', (66, 0), 60_000, year)
                self.assertEqual(year_tax('Single', (66, 0), year).senior is NO_SENIOR_DEDUCTION, year in (2024, 2029))

    def test_the_start_and_the_end(self) -> None:
        """The deduction and the tax just below, at and just above each end of the reduction."""
        for income in (75_000, 75_001):
            self.near(priced('Single', (66, 0), income).total_tax, HAND[f'm1.single.{income}'])
        for income in (75_000, 75_001, 174_999, 175_000, 200_000):
            self.near(allowed('Single', (66, 0), income), HAND[f'm1.deduction_single.{income}'])
        for income in (150_000, 249_999, 250_000):
            self.near(allowed('MFJ', (66, 65), income), HAND[f'm1.deduction_mfj.{income}'])

    def test_a_couple(self) -> None:
        """Each person of 65 or over has the whole deduction and the whole reduction."""
        for ages, income in (((66, 64), 160_000), ((66, 65), 160_000), ((66, 65), 200_000), ((66, 64), 200_000)):
            with self.subTest(ages=ages, income=income):
                self.both(f'm1.joint_{ages[0]}_{ages[1]}.{income}', 'MFJ', ages, income)
        before = year_tax('MFJ', (66, 64), law=None).evaluate(TaxInputs(160_000.), 0., 0., 0.)
        self.near(before.total_tax, HAND['m1.joint_66_64.before'])

    def test_a_spouse_counts_only_on_a_joint_return(self) -> None:
        """A survivor files Single: one person and the Single start, whatever age is left in the spouse's place."""
        self.both('m1.survivor_2028', 'Single', (74, 0), 85_000, 2028)
        self.assertEqual(year_tax('Single', (74, 72), 2028).senior, year_tax('Single', (74, 0), 2028).senior)
        for ages, people in (((64, 0), 0), ((65, 0), 1)):
            self.assertEqual(year_tax('Single', ages).senior.people, people)
        for couple, people in (((64, 64), 0), ((64, 65), 1), ((65, 64), 1), ((65, 65), 2)):
            self.assertEqual(year_tax('MFJ', couple).senior.people, people)

    def test_nothing_is_indexed(self) -> None:
        """Prices move the brackets and not the amount, the rate or the start."""
        for filing, ages in (('Single', (66, 0)), ('MFJ', (66, 65))):
            self.assertEqual(year_tax(filing, ages, 2028, index=1.3).senior, year_tax(filing, ages, 2028).senior)

    def test_a_grid_against_the_reference(self) -> None:
        """Every thousand dollars of income, each filing and count, with and without a gain."""
        count = 0
        for filing, ages in (('Single', (64, 0)), ('Single', (65, 0)), ('MFJ', (66, 64)), ('MFJ', (65, 65))):
            tax, aged = year_tax(filing, ages), CASH.aged_people(LAW, ages[:1] if filing == 'Single' else ages)
            for income in range(0, 261_000, 1_000):
                for gain in (0, 40_000):
                    found = tax.evaluate(TaxInputs(float(income)), 0., 0., float(gain))
                    regular = found.federal_ordinary + found.federal_gains
                    self.near(regular, CASH.federal_tax(LAW, STATUS[filing], F(income), aged, 2027, F(gain)))
                    count += 1
        print(f'\nsenior deduction: {count:,} incomes against the reference')

    def test_a_required_withdrawal_and_a_conversion(self) -> None:
        """More income lowers the deduction in the same quote."""
        tax = year_tax('Single', (73, 0))
        due = float(MODULES['rmd'].required(LAW, 73, 73, F(1_000_000)))
        found = tax.evaluate(TaxInputs(60_000.), due, 0., 0.)
        # The two hand figures are written to the cent.
        self.assertAlmostEqual(tax.senior.at(found.agi), float(HAND['m1.with_required_withdrawal.deduction']), places=2)
        self.assertAlmostEqual(found.total_tax, float(HAND['m1.with_required_withdrawal.tax']), places=2)
        low, high = (tax.evaluate(TaxInputs(70_000.), 0., amount, 0.) for amount in (0., 20_000.))
        self.near(high.total_tax, HAND['m1.conversion_20000'].split(' / ')[1])
        self.near(high.total_tax - low.total_tax, HAND['m1.conversion_20000.cost'])

    def test_a_gain_takes_what_ordinary_income_leaves(self) -> None:
        """The gain counts in the income that reduces the deduction."""
        self.near(year_tax('Single', (66, 0)).evaluate(TaxInputs(10_000.), 0., 0., 80_000.).total_tax, HAND['m1.gain_80000'])

    def test_income_measures_do_not_change(self) -> None:
        """AGI, both income measures, the minimum tax's income, the surtax and state income stay; only taxable income falls."""
        household_income = TaxInputs(90_000., qualified_dividends=8_000., investment_interest=4_000., tax_exempt_interest=2_000.,
                                     social_security=30_000., household=household(marketplace=(9_000., 12_000., 40_000.)))
        for policy in (FLORIDA_POLICY, CALIFORNIA_POLICY, KANSAS_SHARED_POLICY, OREGON_SHARED_POLICY, MISSOURI_POLICY):
            income = household_income if policy in (KANSAS_SHARED_POLICY, OREGON_SHARED_POLICY, MISSOURI_POLICY) else (
                replace(household_income, household=None))
            with self.subTest(state=policy.jurisdiction):
                tax = year_tax('MFJ', (66, 65), policy=policy)
                after, before = (year.evaluate(income, 10_000., 5_000., 30_000.) for year in
                                 (tax, replace(tax, senior=NO_SENIOR_DEDUCTION)))
                changed = {item.name for item in fields(TaxResult) if getattr(after, item.name) != getattr(before, item.name)}
                due = {'total_tax', 'ordinary_taxable', 'federal_ordinary', 'federal_gains', 'amt_tentative'}
                if policy in (OREGON_SHARED_POLICY, MISSOURI_POLICY):  # Each deducts part of the federal tax.
                    due |= {'state_income_tax', 'california_taxable'}
                self.assertLessEqual(changed, due)
                self.assertLess(after.ordinary_taxable, before.ordinary_taxable)
                self.assertLess(after.total_tax, before.total_tax)

    def test_the_loss_carried_forward(self) -> None:
        """The deduction is added back when the loss used is found, 26 U.S.C. 1212(b)(2)(B)(ii)."""
        found = year_tax('Single', (66, 0)).evaluate(TaxInputs(20_000., opening_federal_loss=5_000.), 0., 0., 0.)
        self.near(found.federal_loss, HAND['m1.loss_carry'])

    def test_oregon_pays_from_income(self) -> None:
        """The Oregon audit cases: cash left at no draw, and the twin where 732 pays and 731 does not."""
        tax = year_tax('MFJ', (66, 65), policy=OREGON_SHARED_POLICY)
        income = TaxInputs(199_250., household=household())
        self.near(tax.evaluate(income, 0., 0., 0.).federal_ordinary, HAND['m1.oregon.federal'])
        for name, spending, draw in (('margin_160063', 160_063, 0), ('margin_159600', 159_600, 0),
                                     ('twin_732', 161_383, 732), ('twin_731', 161_383, 731)):
            with self.subTest(case=name):
                year = facts(tax, income, spending=float(spending))
                self.near(quote_cash(year, float(draw), False).margin, HAND[f'm1.oregon.{name}'])
        for spending, draw in ((160_063, 0), (161_383, 732)):
            with self.subTest(spending=spending):
                chosen = solve_funding(tax, income, facts(tax, income, spending=float(spending)).cash)
                self.assertEqual(chosen.requested_draw, draw)

    def test_owned_brokerage_is_bounded_by_the_whole_deduction(self) -> None:
        """The range that owes no tax grows by the deduction, and by no more."""
        tax = year_tax('Single', (66, 0))
        self.assertEqual(tax.federal_deduction + tax.senior.at(0.), 24_700.)
        for value, held in ((24_700, True), (24_701, False)):
            amount = Decimal(value)
            owned = BrokerageOwnership((BrokerageAmounts(amount, Decimal(0)),), 1, 1)
            cash = FundingInputs(0, 100., 0, 0, float(value), 0, 0, 0, 0, 0, 0., 0, 1, False, opening_brokerage_basis=0.,
                                 brokerage_ownership=owned)
            with self.subTest(value=value):
                if held:
                    self.assertEqual(quote(quote_facts(tax, TaxInputs(0), cash), amount, False).tax.total_tax, 0)
                    with self.assertRaisesRegex(ValueError, 'tax-free'):
                        quote_facts(replace(tax, senior=NO_SENIOR_DEDUCTION), TaxInputs(0), cash)
                else:
                    with self.assertRaisesRegex(ValueError, 'tax-free'):
                        quote_facts(tax, TaxInputs(0), cash)


def knot_years() -> Iterator[tuple[str, QuoteFacts, float]]:
    """Years whose income passes both points as the draw rises, with the income at no draw."""
    for filing, ages, base in (('Single', (66, 0), 60_000.), ('MFJ', (66, 64), 130_000.), ('MFJ', (66, 65), 130_000.)):
        yield f'{filing} {ages}', facts(year_tax(filing, ages), TaxInputs(base)), base


class Knots(unittest.TestCase):
    """The two continuous points: where the reduction starts and where nothing is left."""

    def test_both_are_reported_at_their_income(self) -> None:
        """From each side, the nearest change is the point itself, and it is no jump."""
        for name, year, base in knot_years():
            senior = year.tax.senior
            for rule, income in zip(RULES, (senior.start, senior.start + senior.amount / senior.rate), strict=True):
                for side in (1, -1):
                    with self.subTest(year=name, rule=rule, side=side):
                        found = [change for change in local_quote(year, income - base - side * 10., False, side).changes
                                 if change.rule == rule]
                        self.assertEqual([(change.jump, change.owner) for change in found], [(False, '')])
                        self.assertAlmostEqual(found[0].distance, 10., delta=EXACT)

    def test_margin_is_continuous_and_bends(self) -> None:
        """Just below, at and just above each point: no step, and the slope differs across it."""
        for name, year, base in knot_years():
            senior = year.tax.senior
            for income in (senior.start, senior.start + senior.amount / senior.rate):
                with self.subTest(year=name, income=income):
                    draw = income - base
                    below, at, above = (quote_cash(year, draw + step, False).margin for step in (-.01, 0., .01))
                    self.assertLess(max(abs(at - below), abs(above - at)), .01)
                    down, up = (local_quote(year, draw, False, side).piece[1] for side in (-1, 1))
                    self.assertGreater(abs(up - down), .005)

    def test_no_point_without_the_deduction(self) -> None:
        """Neither rule is reported when nobody has the deduction."""
        for name, year, base in knot_years():
            bare = replace(year, tax=replace(year.tax, senior=NO_SENIOR_DEDUCTION))
            seen = {change.rule for draw in range(0, 150_000, 500) for side in (1, -1)
                    for change in local_quote(bare, float(draw), False, side).changes}
            with self.subTest(year=name):
                self.assertTrue(seen)
                self.assertFalse(seen & set(RULES))

    def test_the_minimum_tax_points_do_not_move(self) -> None:
        """The points of the alternative minimum tax that depend on income alone stand at the same draws."""
        held = ('AmtPhaseOut', 'AmtExemptionGone', 'AmtIncomeFloor')
        year = facts(year_tax('Single', (66, 0)), TaxInputs(20_000.), traditional_available=900_000., opening_traditional=900_000.)
        bare = replace(year, tax=replace(year.tax, senior=NO_SENIOR_DEDUCTION))
        found: list[set[tuple[str, int]]] = []
        for asked in (year, bare):
            changes = ((draw, change) for draw in fixture._walk(asked, False, 1, 100)
                       for change in local_quote(asked, draw - 1., False, 1).changes)
            found.append({(change.rule, round(draw - 1. + change.distance)) for draw, change in changes if change.rule in held})
        self.assertGreater(len(found[0]), 0)
        self.assertEqual(*found)

    def test_every_piece_predicts_the_margin(self) -> None:
        """Halfway to the next change of every request of the grid, the piece is the plain margin."""
        asked = 0
        for case in grid():
            for op, convert, side, draw in case.requests:
                if op == fixture.OP_LOCAL and side in (1, -1) and 0 < draw <= case.facts.allocation.capacity:
                    status, values, _ = fixture.expected_answer(case.facts, op, convert, side, draw)
                    if status == 0:
                        asked += 1
                        self.assertEqual(values[-1], 0., f'{case.name} at {draw!r}, side {side}')
        self.assertGreater(asked, 1_000)
        print(f'\nsenior deduction: {asked:,} pieces of the grid predict the margin')


class NothingMoves(unittest.TestCase):
    """Without the deduction every quote is what it was."""

    def test_the_replay_of_v170_has_no_deduction(self) -> None:
        """The recorded years, replayed with the rules of v1.7.0, quote with a deduction of 0: four zeros in the vector."""
        self.assertEqual(fixture.QUOTE_FACT_FIELDS[-4:], PLACES)
        cases = fixture.capture()
        self.assertTrue(all(case.facts.tax.senior is NO_SENIOR_DEDUCTION for case in cases))
        places = [fixture.PLACE[name] - 1 for name in PLACES]
        self.assertEqual({value for case in cases for value in map(fixture.flatten(case.facts).__getitem__, places)}, {0.})

    def test_the_recorded_populations_are_priced_as_before(self) -> None:
        """Every plain and local answer, with the codes and distances of its changes, has the digest of the old quote."""
        with TemporaryDirectory(prefix='senior-before-') as scratch, \
                mock.patch.object(fixture, 'QUOTE_FACT_FIELDS', fixture.QUOTE_FACT_FIELDS[:-4]):
            counts = fixture.write_fixture(Path(scratch), fixture.build(fixture.capture()))
            digest = fixture.outputs_digest(Path(scratch))
        self.assertEqual(digest, BEFORE)
        print(f'\nsenior deduction of 0: {counts["requests"]:,} quotes of {counts["cases"]:,} recorded years, '
              f'{counts["values"]:,} values, equal by hex to those before')


@cache
def grid() -> tuple[fixture.Case, ...]:
    """Return the years both engines are asked about: every state, filing, count and year, each walked in full.

    Income without a draw is below the start of the reduction and capacity is above its end.
    """
    found: list[fixture.Case] = []
    returns: tuple[tuple[str, tuple[int, int], float], ...] = (
        ('Single', (66, 0), 30_000.), ('MFJ', (66, 64), 90_000.), ('MFJ', (66, 65), 90_000.))
    shared = (KANSAS_SHARED_POLICY, OREGON_SHARED_POLICY, MISSOURI_POLICY)
    accounts = {'taxable_available': 50_000., 'basis_ratio': .6, 'traditional_available': 250_000.,
                'opening_traditional': 250_000., 'roth_available': 20_000.}
    for policy in (FLORIDA_POLICY, CALIFORNIA_POLICY, *shared):
        for filing, ages, base in returns:
            income = TaxInputs(base, qualified_dividends=3_000., investment_interest=2_000., social_security=24_000.,
                               household=household() if policy in shared else None)
            year = facts(year_tax(filing, ages, policy=policy), income, spending=base + 40_000., **accounts)
            found.append(fixture.Case(f'{policy.jurisdiction}/{filing}-{ages[0]}-{ages[1]} 2027', year))
    # A conversion and a premium credit, in the second withdrawal order, and a loss carried in.
    premium = (9_000., 12_000., 40_000.)
    for policy in (FLORIDA_POLICY, OREGON_SHARED_POLICY):
        income = TaxInputs(90_000., qualified_dividends=3_000., investment_interest=2_000., opening_federal_loss=8_000.,
                           household=household(marketplace=premium) if policy in shared else None)
        year = facts(year_tax('MFJ', (66, 64), policy=policy), income, spending=130_000., order=2, headroom=30_000.,
                     requested_conversion=45_000., conversion_allowed=True, aca_actual=premium[0], aca_benchmark=premium[1],
                     aca_fpl=premium[2], **accounts)
        found.append(fixture.Case(f'{policy.jurisdiction}/conversion-and-credit 2027', year))
    for when in (2024, 2025, 2028, 2029):
        for filing, ages, base in returns[::2]:
            year = facts(year_tax(filing, ages, when), TaxInputs(base), spending=base, **accounts)
            found.append(fixture.Case(f'FL/{filing}-{ages[0]}-{ages[1]} {when}', year))
    return tuple(fixture.build(found, seed=65, thorough=True))


class Offline(unittest.TestCase):
    """The VBA quote in an interpreter, without LibreOffice."""

    def test_vba_equals_python_on_a_part_of_the_grid(self) -> None:
        machine = Interpreter()
        for name, source in parity.kernel_sources().items():
            if name in ('EngineSchedule', 'EngineStatePolicy', 'EngineQuote', 'EngineState', 'EngineLegal', 'EngineMath',
                        'EngineFunding', 'EngineDecimal'):
                machine.add_module(source, name=name)
        machine.initialise()
        seen: Counter[str] = Counter()
        for case in grid()[::3]:
            vector = fixture.flatten(case.facts)
            values = machine.make_array([(1, len(vector))], 'Double', machine.module('EngineQuote'))
            for place, value in enumerate(vector, 1):
                values.set([place], value)
            machine.run('EngineQuote_Load', [values, len(vector)])
            points = [request for request in case.requests if request[2] in (1, -1)]
            for op, convert, side, draw in points[::23]:
                status, expected, changes = fixture.expected_answer(case.facts, op, convert, side, draw)
                with self.subTest(case=case.name, op=op, side=side, draw=draw):
                    asked = 'EngineQuote_Plain' if op == fixture.OP_PLAIN else 'EngineQuote_Local'
                    self.assertEqual(machine.run(asked, [draw, convert, side][:2 if op == fixture.OP_PLAIN else 3]), status)
                    if status:
                        continue
                    if op == fixture.OP_PLAIN:
                        got = [machine.run('EngineQuote_Out', [k]) for k in range(1, len(expected) + 1)]
                        self.assertEqual([float(x).hex() for x in got], [x.hex() for x in expected])
                    else:
                        got = [machine.run('EngineQuote_LocalPiece', [k]) for k in (1, 2, 3)]
                        self.assertEqual([float(x).hex() for x in got], [x.hex() for x in expected[1:4]])
                        told = [(machine.run('EngineQuote_ChangeDistance', [k]), machine.run('EngineQuote_ChangeRule', [k]))
                                for k in range(1, len(changes) + 1)]
                        self.assertEqual(told, [change[:2] for change in changes])
                seen[case.name] += 1
            self.assertTrue(machine.run('EngineQuote_Pure'))
        print(f'\nsenior deduction: {sum(seen.values())} quotes of {len(seen)} years equal by hex in the interpreter')


class InCalc(unittest.TestCase):
    """The VBA quote in LibreOffice equals Python's by hex on the whole grid."""

    folder: Path
    profile: Path
    created: parity.Outcome
    counts: dict[str, int]

    @classmethod
    def setUpClass(cls) -> None:
        """Write the grid and make a profile."""
        scratch = TemporaryDirectory(prefix='senior-quote-')
        cls.addClassCleanup(scratch.cleanup)
        root = Path(scratch.name).resolve()
        cls.folder, cls.profile = root / 'fixture', root / 'profile'
        cls.counts = fixture.write_fixture(cls.folder, grid())
        cls.created = parity.create_profile(cls.profile)

    def report(self, source: str) -> tuple[parity.Outcome, fixture.QuoteReport]:
        """Run the grid through one text of EngineQuote and compare the answers with Python's."""
        self.settled(self.created)
        parity.install_profile(self.profile, {**parity.loader_sources(), 'EngineQuote': source})
        outcome, found = fixture.run_quote(self.profile, self.folder)
        self.settled(outcome)
        assert found is not None
        return outcome, found

    def settled(self, outcome: parity.Outcome) -> None:
        """Fail when Calc is required and the run did not end; else skip by name."""
        verdict, reason = parity.settle(outcome, required=parity.calc_required())
        if verdict == 'fail':
            self.fail(reason)
        if verdict == 'skip':
            self.skipTest(reason)

    def test_the_grid_is_pinned_and_reaches_both_points(self) -> None:
        """The counts are fixed, and both rules are reported from both sides."""
        self.assertEqual(self.counts, GRID)
        reached = fixture.coverage(grid())
        for side in (1, -1):
            self.assertLessEqual(set(RULES), set(reached[side]))

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every value, change, code and refusal."""
        outcome, found = self.report(VBA.read_text(encoding='ascii'))
        self.assertEqual((found.compared, found.differing[:5], found.missing[:5], found.extra[:5], found.vba_only),
                         (GRID['values'], [], [], [], {}))
        self.assertTrue(found.exact)
        print(f'\nsenior deduction: {found.compared:,} values of {GRID["requests"]:,} quotes on {GRID["cases"]} years equal by '
              f'hex in {outcome.seconds:.1f} s of LibreOffice')

    def test_a_different_order_of_arithmetic_is_seen(self) -> None:
        """The comparison sees one changed rounding: the rate taken of the income and of the start, then subtracted."""
        text = VBA.read_text(encoding='ascii')
        old = ('mF(QF_SENIOR_PEOPLE) * PyMax(0, mF(QF_SENIOR_AMOUNT) _\n'
               '            - mF(QF_SENIOR_PHASEOUT_RATE) * PyMax(0, agi - mF(QF_SENIOR_PHASEOUT_START)))')
        self.assertEqual(text.count(old), 1)
        new = ('mF(QF_SENIOR_PEOPLE) * PyMax(0, mF(QF_SENIOR_AMOUNT) _\n            - PyMax(0, mF(QF_SENIOR_PHASEOUT_RATE) * agi '
               '- mF(QF_SENIOR_PHASEOUT_RATE) * mF(QF_SENIOR_PHASEOUT_START)))')
        _, found = self.report(text.replace(old, new))
        self.assertGreater(len(found.differing), 0)


class Reversal(unittest.TestCase):
    """Each registered mistake turns a named test of this module red, in a copy of the tree."""

    def test_each_mutant_is_seen(self) -> None:
        """Every entry of the quote part of cp5-m1 is ready, and none survives. ``test_policy_m1`` has those of the wiring."""
        entries = [item for item in mutation_cp5.load()
                   if item['task'] == 'cp5-m1' and not item['test'].startswith('test_policy_m1.')]
        self.assertEqual([item['id'] for item in entries if item['status'] != 'ready'], [])
        self.assertGreaterEqual(len(entries), 11)
        for item in entries:
            with self.subTest(mutant=item['id']):
                self.assertTrue(item['test'].startswith('test_risk_senior_deduction.'))
                self.assertFalse(mutation_cp5.survives(item))
        print(f'\nsenior deduction: {len(entries)} mutants seen')


if __name__ == '__main__':
    unittest.main()
