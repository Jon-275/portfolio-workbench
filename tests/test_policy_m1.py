"""Task cp5-m1: the federal deduction for each person aged 65 or over, for the tax years 2025 to 2028.

The rule (26 U.S.C. 151(d)(5)(C)): 6,000 for each person on the return who is 65 or over by the end of the year, less 6 percent of the
income above 75,000, or above 150,000 on a joint return, and never below 0. No figure follows prices. It lowers taxable income only.
A spouse counts on a joint return while alive. The first plan year is 2027 or later, so a plan has it in at most two years.

``test_risk_senior_deduction`` holds the rule in one tax quote. Here a whole plan has it: ``Rule`` holds the worked cases and what else
moves, ``Law`` the six figures of the law block and their refusals, ``Written`` the six ledger fields, ``Kernel`` the VBA procedures in an
interpreter and ``InCalc`` the VBA engine in LibreOffice. ``Movement`` holds what moves and ``Reversal`` the mistakes of the wiring.
"""
from __future__ import annotations

import re
import unittest
from collections.abc import Mapping
from dataclasses import replace
from fractions import Fraction
from pathlib import Path
from types import MappingProxyType
from typing import Any
from unittest.mock import patch

import engine_fixture as fixture
import engine_identities
import engine_parity as parity
import engine_year_opening as opening
import law_sources
import mutation_cp5
import policy_moves as chain
import python_baseline as baseline
import python_baseline_model
import test_policy_c1 as c1
import test_policy_h1_2 as h12
import test_policy_h1_3 as h13
import test_policy_h1_4 as h14
import test_policy_h1_5 as h15
import test_policy_h5b as h5b
import test_written_rows as written_rows
from parity_fields import LEDGER_FIELDS, fields_digest
from policy_reference import LAW, MODULES
from pyopenvba.interpreter import Interpreter
from risk_engine import funding, ledger
from risk_engine.plan_inputs import PlanInputs
from risk_engine.quote import quote_cash
from risk_engine.quote_local import local_quote
from risk_engine.scenario import ScenarioError
from risk_engine.tax import TaxInputs
from test_new_fields_inactive import with_sources

HAND = h13.HAND
CASH = MODULES['cash']
ENGINE = Path(__file__).resolve().parents[1] / 'tools' / 'vba' / 'engine'
DEDUCTION, AGI = 'projection.senior_deduction', 'projection.federal_agi'
TAXABLE, TAX = 'projection.federal_ordinary_taxable', 'projection.federal_ordinary_tax'
GAINS_TAX, STATE_TAX, ALL_TAX = 'projection.federal_ltcg_tax', 'projection.state_income_tax', 'projection.current_year_tax'
DRAW, SHORT = 'projection.traditional_withdrawal', 'projection.essential_funding_shortfall'
PEOPLE = 'year_policy.senior_deduction_qualified_count'
FIGURES = {'year_policy.senior_deduction_per_person': 6_000, 'year_policy.senior_phaseout_start_single': 75_000,
           'year_policy.senior_phaseout_start_joint': 150_000, 'year_policy.senior_phaseout_rate': 0.06}
FILLED = frozenset((DEDUCTION, PEOPLE, *FIGURES))
# The rows of the law block, in its order, with a figure of each that no plan can use and what is said of it.
AMOUNTS, YEARS = ('B507', 'B508', 'B509', 'B510'), ('B511', 'B512')
BAD: tuple[tuple[str, Any, str], ...] = (
    *((cell, None, f'Tax_Tables!{cell} needs a number.') for cell in (*AMOUNTS, *YEARS)),
    *((cell, value, f'Tax_Tables!{cell} needs a number above 0.') for cell in AMOUNTS for value in (0.0, -1.0)),
    *((cell, 2026.5, f'Tax_Tables!{cell} needs a whole year.') for cell in YEARS),
    ('B512', 2024.0, 'Tax_Tables!B512 needs a year that is not before Tax_Tables!B511.'))
KERNEL_SAYS = {'above 0.': 'A figure of the senior deduction on Tax_Tables must be a number above 0.',
               'whole year.': 'A year of the senior deduction on Tax_Tables must be a whole year.'}
CLOSE = 1e-6
# A plan with nothing but the income of row 52, all of it cash, and a Roth account that pays the rest. No brokerage account is left to earn.
_PAYS: Mapping[str, Any] = {'r26': 0, 'r27': 2_000_000, 'r29': 2015, 'r30': 2_000_000, 'r31': 0, 'r37': 200_000, 'r53': 80, 'r67': None,
                            'r86': 1, 'r87': 0, 'r88': 125, 'r92': 2015}


def alone(income: float, age: int = 65, **changes: Any) -> PlanInputs:
    """Return a retired Single of this age in 2026 with this other income a year and no prices to follow."""
    return h12.single(age, 70, 0, **{**_PAYS, 'r52': income, **changes})


def pair(income: float, ages: tuple[int, int] = (65, 64), alive: int = h12.NEVER, **changes: Any) -> PlanInputs:
    """Return a retired couple of these ages in 2026 with this other income a year and no prices to follow."""
    return h12.couple(ages, (70, 70), (0, 0), alive, **{**_PAYS, 'r52': income, **changes})


def from_2027(held: PlanInputs) -> PlanInputs:
    """Return the same people with 2027 as the opening year, so that 2028 is the first plan year."""
    return h5b.changed(held, {130: 2027, 8: held.values[8] + 1, **({9: held.values[9] + 1} if held.values[137] == 'Joint' else {})})


def without(held: PlanInputs) -> PlanInputs:
    """Return a plan under a law whose last tax year is over."""
    return h14.with_law(held, {'B512': 2025.0})


def view(held: PlanInputs) -> chain.Priced:
    """Price a plan through the annual engine and its written view."""
    return chain.price(c1.model(held))


def refusal(held: PlanInputs) -> str:
    """Return what the Python engine says of a plan when it sets it up, or nothing."""
    try:
        c1.model(held)
    except ValueError as error:
        return str(error)
    return ''


def wanted(agi: float, people: int, single: bool, year: int) -> Fraction:
    """Return the deduction of a return by the reference."""
    return CASH.senior_deduction(LAW, 'single' if single else 'mfj', Fraction(agi), people, year)


class Rule(unittest.TestCase):
    """The deduction in a priced plan, against the reference and the worked cases."""

    def near(self, found: float, hand: str | float) -> None:
        """Hold an amount to a figure worked by hand."""
        self.assertAlmostEqual(found, float(hand), delta=CLOSE)

    def test_edges_and_exhaustion(self) -> None:
        """At 75,000 all of it, one dollar over it 6 cents less, at 174,999 6 cents, and from 175,000 on nothing."""
        for income in (75_000, 75_001, 174_999, 175_000, 200_000):
            with self.subTest(income=income):
                found = view(alone(income))
                self.near(found.ledger(AGI, 2027), income)
                self.near(found.ledger(DEDUCTION, 2027), HAND[f'm1.deduction_single.{income}'])
                if income < 80_000:
                    self.near(found.ledger(TAX, 2027), HAND[f'm1.single.{income}'])
        for income in (150_000, 249_999, 250_000):
            with self.subTest(joint=income):
                self.near(view(pair(income, (65, 65))).ledger(DEDUCTION, 2027), HAND[f'm1.deduction_mfj.{income}'])

    def test_couple_one_and_two(self) -> None:
        """One person of 65 has one amount and two have two, each less the same 6 percent. A spouse turns 65 in the year."""
        for ages, income in (((65, 63), 160_000), ((65, 64), 160_000), ((65, 63), 200_000), ((65, 64), 200_000)):
            with self.subTest(ages=ages, income=income):
                found = view(pair(income, ages))
                deduction, tax = map(float, HAND[f'm1.joint_66_{ages[1] + 1}.{income}'].split(' / '))
                self.near(found.ledger(DEDUCTION, 2027), deduction)
                self.near(found.ledger(TAX, 2027), tax)
                self.assertEqual(found.ledger(PEOPLE, 2027), ages[1] - 62)
        self.near(view(without(pair(160_000, (65, 63)))).ledger(TAX, 2027), HAND['m1.joint_66_64.before'])

    def test_only_the_age_and_the_return_count(self) -> None:
        """Nobody of 64, no spouse of a Single plan and no spouse who has died has the amount."""
        for name, held, people in (('single 64', alone(60_000, 63), 0), ('couple 64 and 64', pair(60_000, (63, 63)), 0),
                                   ('spouse alone', pair(60_000, (60, 64)), 1),
                                   ('spouse row of a Single', h5b.changed(alone(60_000), {9: 70}), 1)):
            with self.subTest(case=name):
                self.assertEqual(view(held).ledger(PEOPLE, 2027), people)

    def test_sunset(self) -> None:
        """2028 is the last tax year that has it. In 2029 the same plan pays as it did without it, and the law figures of its row are 0."""
        found, plain = (view(from_2027(held)) for held in (alone(60_000), without(alone(60_000))))
        for year in (2028, 2029):
            deduction, tax = map(float, HAND[f'm1.single_60000.{year}'].split(' / '))
            with self.subTest(year=year):
                self.near(found.ledger(DEDUCTION, year), deduction)
                self.assertAlmostEqual(found.ledger(TAX, year), tax, delta=0.01)  # The one dollar left over in 2028 earns a cent.
        self.assertEqual([found.ledger(name, 2029) for name in (PEOPLE, *FIGURES)], [0.0] * 5)
        self.near(plain.ledger(TAX, 2028), HAND['m1.single_60000.2029'].split(' / ')[1])
        # The people of 65 in an earlier year of the law have it as well: 2025 and 2026 are no plan years.
        self.assertEqual(min(period.sheet.year for period in c1.model(alone(60_000)).periods), 2027)

    def test_no_figure_follows_prices(self) -> None:
        """With prices up 9 percent a year the standard deduction grows and the amount, the start and the rate do not."""
        found = view(alone(80_000, r14=0.09))
        for year in (2027, 2028):
            self.near(found.ledger(DEDUCTION, year), wanted(found.ledger(AGI, year), 1, True, year))
            self.assertEqual({name: found.ledger(name, year) for name in FIGURES}, FIGURES)
        self.assertGreater(found.ledger('projection.federal_standard_deduction', 2028), found.ledger('projection.federal_standard_deduction', 2027))

    def test_not_in_amt_or_state(self) -> None:
        """Nothing before the tax moves: not AGI, the incomes of credits and surcharges, or the minimum tax's income.

        Of the five states only Oregon and Missouri move, by the federal tax they let a household deduct."""
        same = (AGI, 'projection.aca_magi', 'projection.provisional_income', 'projection.amt_taxable_after_exemption', 'projection.niit',
                'projection.federal_standard_deduction', 'projection.state_adjusted_gross_income', 'projection.payroll_tax')
        for state in ('TX', 'CA', 'KS', 'OR', 'MO'):
            held = pair(120_000, (65, 65), r136=state)
            found, plain = view(held), view(without(held))
            with self.subTest(state=state):
                self.assertEqual([found.ledger(name, 2027) for name in same], [plain.ledger(name, 2027) for name in same])
                self.near(plain.ledger(TAXABLE, 2027) - found.ledger(TAXABLE, 2027), 12_000)
                moved = found.ledger(STATE_TAX, 2027) - plain.ledger(STATE_TAX, 2027)
                self.assertEqual(moved > 0, state in ('OR', 'MO'))
                self.assertGreaterEqual(moved, 0)

    def test_gains_use_the_room_it_leaves(self) -> None:
        """Gains stand on lower ordinary income, so more of them are in the band taxed at nothing."""
        year = c1.model(alone(0)).periods[0].year_tax
        self.near(year.evaluate(TaxInputs(10_000.0), 0.0, 0.0, 80_000.0).total_tax, HAND['m1.gain_80000'])

    def test_loss_carry(self) -> None:
        """The loss carried on counts the standard deduction alone, 26 U.S.C. 1212(b)(2)(B)(ii): 3,700 left of 5,000."""
        self.near(view(alone(20_000, r127=5_000)).ledger('projection.federal_capital_loss_carryforward', 2027), HAND['m1.loss_carry'])

    def test_knots_are_listed(self) -> None:
        """A plan's own quote names where the reduction starts and where nothing is left, as the draw passes each."""
        model = c1.model(alone(60_000, r26=400_000))
        quotes = quotes_of(model, 2027)
        self.assertTrue(quotes)
        for rule, draw in (('SeniorPhaseOut', 15_000.0), ('SeniorDeductionGone', 115_000.0)):
            with self.subTest(rule=rule):
                found = [change for change in local_quote(quotes[0], draw - 10.0, False, 1).changes if change.rule == rule]
                self.assertEqual([change.jump for change in found], [False])
                self.assertAlmostEqual(found[0].distance, 10.0, delta=CLOSE)

    def test_a_required_withdrawal_lowers_it(self) -> None:
        """H7 and M1: the withdrawal the law requires raises AGI and lowers the deduction in the same quote."""
        plan = chain.priced('households', 'audit-cohort-cohort73')
        self.assertAlmostEqual(plan.ledger(DEDUCTION, 2027), float(HAND['m1.with_required_withdrawal.deduction']), delta=0.005)
        self.assertAlmostEqual(plan.ledger(TAX, 2027), float(HAND['m1.with_required_withdrawal.tax']), delta=0.005)

    def test_a_conversion_through_the_reduction(self) -> None:
        """M1 and a conversion: 20,000 on 70,000 costs 3,925.50, for it takes 900 of the deduction with it."""
        plain, moved = (view(alone(70_000, r26=20_000, r37=50_000, r47=amount, r50=80)) for amount in (0, 20_000))
        self.near(moved.ledger('projection.roth_conversion', 2027), 20_000)
        deduction, tax = map(float, HAND['m1.conversion_20000'].split(' / '))
        self.near(moved.ledger(DEDUCTION, 2027), deduction)
        self.near(moved.ledger(TAX, 2027), tax)
        self.near(moved.ledger(TAX, 2027) - plain.ledger(TAX, 2027), HAND['m1.conversion_20000.cost'])

    def test_a_survivor_files_alone(self) -> None:
        """A survivor and M1: the first year alone has one person and the start of a Single return, 75,000."""
        found = view(from_2027(pair(85_000, (66, 66), alive=67)))
        deduction, tax = map(float, HAND['m1.survivor_2028'].split(' / '))
        self.assertEqual(found.ledger('projection.filing_status', 2028), 'Single')
        self.assertEqual(found.ledger(PEOPLE, 2028), 1)
        self.near(found.ledger(DEDUCTION, 2028), deduction)
        self.near(found.ledger(TAX, 2028), tax)

    def test_medicare_and_marketplace_incomes_stay(self) -> None:
        """M1, the Marketplace and Medicare: no year's own income measure moves, so neither does the credit or the surcharge it sets."""
        for name in ('x-mo-joint-survivor-sales', 'audit-control-medicare'):
            held = python_baseline_model.inputs(baseline.read(name))
            found, plain = view(held), view(without(held))
            with self.subTest(plan=name):
                self.assertGreater(found.ledger(DEDUCTION, 2027), 0)
                for field in ('healthcare.irmaa_lookback_magi', 'healthcare.medicare_income_surcharge', 'healthcare.applicable_poverty_guideline'):
                    self.assertEqual(found.ledger(field, 2027), plain.ledger(field, 2027), field)
        household = pair(60_000, (65, 60), r101=1, r102=4, r103=4, r107=12_000, r108=2_400, r117=1, r120=14_000, r122=80_000, r123=80_000, r138='MFJ', r139='MFJ',
                         r140=2025, r141=2026)
        found, plain = view(household), view(without(household))
        self.assertGreater(found.ledger('healthcare.marketplace_tax_credit', 2027), 0)
        for field in ('healthcare.marketplace_tax_credit', 'healthcare.marketplace_household_magi'):
            self.assertEqual(found.ledger(field, 2027), plain.ledger(field, 2027), field)

    def test_oregon_twins_pay_at_the_draw(self) -> None:
        """The spending of 161,383 needs a draw of 732 and leaves 0.1352, where 731 is 0.5309 short: the twin of the Oregon audit case."""
        plan = python_baseline_model.inputs(baseline.read('audit-other-oregon'))
        held = replace(plan, values=MappingProxyType({**plan.values, 37: 161_383}))
        found = view(held)
        self.assertEqual((found.ledger(DRAW, 2027), found.ledger(SHORT, 2027)), (732, 0))
        year = quotes_of(c1.model(held), 2027)[0]
        for draw in (731, 732):
            self.assertAlmostEqual(quote_cash(year, float(draw), False).margin, float(HAND[f'm1.oregon.twin_{draw}']), delta=5e-5)

    def test_the_bracket_ceiling_of_a_conversion_stays(self) -> None:
        """Order 2 fills the bracket to a ceiling that counts the standard deduction alone, so it leaves the deduction's room unused.

        Of the recorded plans one is short of its bracket, in one year: a Single in Oregon in 2028, by 4,315.38."""
        short = {}
        for name in chain.names('households'):
            plan = chain.priced('households', name)
            for period in plan.model.periods:
                year, room = period.sheet.year, plan.ledger('projection.ordinary_income_headroom', period.sheet.year)
                used = (max(0.0, plan.ledger(DRAW, year) - plan.ledger('projection.forced_distributions', year))
                        + plan.ledger('projection.roth_conversion', year))
                if plan.model.inputs[48] == 2 and plan.ledger(DEDUCTION, year) and room > 0 and abs(used - room) <= 1:
                    short[name, year] = round(plan.ledger(DEDUCTION, year), 2)
        self.assertEqual(short, {('x-or-single-o2-conv', 2028): 4_315.38})


def quotes_of(model: Any, year: int) -> list[Any]:
    """Return the facts of each quote a run asks for in one year, in their order."""
    kept: list[Any] = []
    own = funding.quote_facts

    def keep(*arguments: Any, **named: Any) -> Any:
        """Build the facts as the engine does, and keep those of the year."""
        found = own(*arguments, **named)
        if found.tax.tax_year == year:
            kept.append(found)
        return found

    with patch.object(funding, 'quote_facts', keep):
        model.run(model.baseline_returns, audit=True)
    return kept


class Law(unittest.TestCase):
    """The six figures of the law block of Tax_Tables."""

    def test_the_block_is_the_law(self) -> None:
        """The block holds the figures of the statute, in the order both engines read, and is used by the plan."""
        block = law_sources.BLOCKS['senior_deduction']
        self.assertEqual(tuple(block.figures), (*AMOUNTS, *YEARS))
        self.assertEqual(tuple(block.figures.values()), (6_000, 0.06, 75_000, 150_000, 2025, 2028))
        self.assertEqual(block.status, law_sources.BLOCKS['medicare_surcharge'].status)
        said = ' '.join(str(cell) for row in block.rows for cell in row if isinstance(cell, str))
        for text in ('65 or over by the end of the year', 'must file jointly', 'No figure follows prices',
                     'A valid Social Security number is assumed'):
            self.assertIn(text, said)

    def test_a_figure_that_cannot_be_used_is_refused(self) -> None:
        """Each blank, 0, amount below 0 and year that is none stops every plan by its cell, with someone of 65 or without."""
        for cell, value, said in BAD:
            for held in (alone(60_000), h12.single(40, 67, 0)):
                with self.subTest(cell=cell, value=value, age=held.values[8]):
                    self.assertEqual(refusal(h14.with_law(held, {cell: value})), said)

    def test_the_order_of_the_refusals(self) -> None:
        """The first figure in the order of the block is named, after the figures of the earlier blocks and before the surcharge."""
        cells = (*AMOUNTS, *YEARS)
        for number, cell in enumerate(cells):
            broken: dict[str, Any] = dict.fromkeys(cells[number:])
            self.assertEqual(refusal(h14.with_law(alone(60_000), {**broken, 'B465': None})), f'Tax_Tables!{cell} needs a number.')
        self.assertEqual(refusal(h14.with_law(alone(60_000), {'B499': None, 'B507': None})), 'Tax_Tables!B499 needs a number.')

    def test_the_reader_takes_numbers_only(self) -> None:
        """A text, TRUE and a formula in any of the six cells are refused when the workbook is read."""
        for cell in (*AMOUNTS, *YEARS):
            for value in ('6000', True, '=1', '=NA()'):
                with self.subTest(cell=cell, value=value), self.assertRaisesRegex(ScenarioError, rf'^Tax_Tables!{cell}: '):
                    with_sources({cell: value})

    def test_another_law_is_followed(self) -> None:
        """Other figures in the block give another deduction: an amount, a rate, a start and a last year."""
        held = from_2027(alone(80_000))
        for figures, year, due in (({'B507': 4_000.0}, 2028, 3_700), ({'B508': 0.1}, 2028, 5_500), ({'B509': 70_000.0}, 2028, 5_400),
                                   ({'B510': 70_000.0}, 2028, 5_700), ({'B512': 2030.0}, 2029, 5_700), ({'B511': 2029.0, 'B512': 2029.0}, 2028, 0)):
            with self.subTest(figures=figures):
                self.assertAlmostEqual(view(h14.with_law(held, figures)).ledger(DEDUCTION, year), due, delta=0.01)


class Written(unittest.TestCase):
    """The six ledger fields, in the Python view."""

    def test_every_new_field_is_written(self) -> None:
        """No year leaves one of the six blank, with the deduction or without. The opening row shows no deduction."""
        self.assertFalse(FILLED & set(ledger.STAGED))
        for held in (alone(60_000), alone(60_000, 40), pair(60_000, (65, 65), alive=68)):
            found = view(held)
            self.assertEqual(found.ledger(DEDUCTION, found.opening), 0)
            for year in c1.years(found):
                self.assertEqual({field for field in FILLED if found.ledger(field, year) is None}, set(), year)

    def test_the_fields_are_the_reference(self) -> None:
        """The deduction of each year is the reference's on that year's AGI and people, and taxable income is less by exactly it."""
        for held in (alone(82_000.37, r14=0.025), pair(171_000.11, (64, 64), r14=0.0251), pair(88_000, (66, 66), alive=67), h15.couple()):
            found = view(held)
            for year in c1.years(found):
                due = wanted(found.ledger(AGI, year), int(found.ledger(PEOPLE, year)), found.ledger('projection.filing_status', year) == 'Single', year)
                self.assertAlmostEqual(found.ledger(DEDUCTION, year), float(due), delta=CLOSE)
                left = (found.ledger('projection.federal_ordinary_income', year) - found.ledger('projection.federal_standard_deduction', year)
                        - found.ledger(DEDUCTION, year))
                self.assertAlmostEqual(found.ledger(TAXABLE, year), max(0.0, left), delta=CLOSE)

    def test_every_year_adds_up(self) -> None:
        """The cash and the balances of each year add up with the deduction."""
        report = engine_identities.Report()
        for name, held in cases().items():
            model = c1.model(held)
            engine_identities.check_path(report, 'policy', name, lambda model=model: model.run(model.baseline_returns, audit=True))
        self.assertEqual((dict(report.failed), report.first), ({}, []))


# The arrays the annual loop reads with the module in front, each in a stand-in for its module.
STORES = {'EngineFacts': 'mFact', 'EnginePolicy': 'mPolicy', 'EngineStatePolicy': 'mValue'}


def procedures(module: str, names: tuple[str, ...]) -> str:
    """Return some procedures of an engine module, as its source has them."""
    source = (ENGINE / f'{module}.bas').read_text(encoding='ascii')
    found = []
    for name in names:
        match = re.search(rf'^(?:Private|Public) (Sub|Function) {name}\(.*?^End \1$', source, re.MULTILINE | re.DOTALL)
        if match is None:
            raise ValueError(f'{module} has no procedure {name}.')
        found.append(match[0])
    return '\n'.join(found)


def policy_stub() -> str:
    """Return the two procedures of EnginePolicy that work out the deduction, with a stand-in for the plan and its facts."""
    source = (ENGINE / 'EnginePolicy.bas').read_text(encoding='ascii')
    constants = '\n'.join(re.findall(r'^(?:Private|Public) Const SENIOR_\w+ As Long = \d+$', source, re.MULTILINE))
    return f"""Option Explicit
Private Const ENGINE_ERROR As Long = 20000
Private Const COLUMN_B As Long = 2
Private Const FACT_YEAR As Long = 1
Private Const POLICY_SENIOR_DEDUCTION_COUNT As Long = 1
{constants}
Private mSeniorLaw(1 To 6) As Double
Private mSenior(1 To 1, 1 To 5) As Double
Private mPolicy(1 To 1, 1 To 1) As Double
Private mHeld(1 To 6) As Double
Private Sub Refuse(ByVal reason As String)
    Err.Raise ENGINE_ERROR, "EnginePolicy", reason
End Sub
Private Function EnginePlan_Source(ByVal r As Long, ByVal c As Long) As Double
    EnginePlan_Source = mHeld(r - SENIOR_ROW + 1)
End Function
{procedures('EnginePolicy', ('ReadSenior', 'SeniorYear'))}
Public Sub Hold(ByVal place As Long, ByVal value As Double)
    mHeld(place) = value
End Sub
Public Function Said(ByVal calendarYear As Double, ByVal people As Double) As String
    Dim j As Long
    EngineFacts.mFact(1, FACT_YEAR) = calendarYear
    mPolicy(1, 1) = people
    For j = 1 To 5
        mSenior(1, j) = 0
    Next j
    On Error Resume Next
    ReadSenior
    Said = Err.Description
    On Error GoTo 0
    If Said = "" Then SeniorYear 1
End Function
Public Function Found(ByVal place As Long) As Double
    Found = mSenior(1, place)
End Function
"""


def vector_stub() -> str:
    """Return the procedure of EngineYear that fills the quote's vector, with a stand-in for the plan, its policy and its facts."""
    body = procedures('EngineYear', ('EngineYear_PolicyPlaces',))
    named = {name: value for path in sorted(ENGINE.glob('*.bas'))
             for name, value in re.findall(r'^Public Const (\w+) As Long = (\d+)$', path.read_text(encoding='ascii'), re.MULTILINE)}
    constants = '\n'.join(f'Private Const {name} As Long = {named[name]}' for name in sorted(set(re.findall(r'\b[A-Z][A-Z_0-9]+\b', body)) & set(named)))
    zeros = '\n'.join(f'Private Function {name}(ByVal k As Long, ByVal place As Long) As Double\nEnd Function'
                      for name in ('EngineStatePolicy_Schedule', 'EngineSocialSecurity_PrimaryShare'))
    return f"""Option Explicit
{constants}
Private mSenior(1 To 5) As Double
Private mV() As Double
{zeros}
Private Function EngineStatePolicy_Status(ByVal k As Long) As Long
    EngineStatePolicy_Status = PS_PRICED
End Function
Private Function EngineStatePolicy_Row(ByVal j As Long) As Double
End Function
Private Function EnginePlan_Count(ByVal value As Double) As Long
End Function
Private Function EngineFacts_YearTotal() As Long
    EngineFacts_YearTotal = 1
End Function
Private Function EnginePolicy_Senior(ByVal k As Long, ByVal place As Long) As Double
    EnginePolicy_Senior = mSenior(place)
End Function
Private Sub Fault(ByVal reason As String)
    Err.Raise 20000, "EngineYear", reason
End Sub
{body}
Public Sub Hold(ByVal place As Long, ByVal value As Double)
    mSenior(place) = value
End Sub
Public Function Filled(ByVal filing As Double) As Long
    EngineFacts.mFact(1, FACT_FILING_STATUS) = filing
    ReDim mV(1 To QF_TOTAL)
    Filled = EngineYear_PolicyPlaces(1, mV)
End Function
Public Function Found(ByVal place As Long) As Double
    Found = mV(place)
End Function
"""


def reader_stub() -> str:
    """Return the check of the sheet reader for the six cells, over an array of the block's own rows."""
    return f"""Option Explicit
Private Const ENGINE_ERROR As Long = 20000
Private Const SOURCE_FIRST_ROW As Long = 507
{procedures('EngineSheetRead', ('Refuse', 'CheckPositive', 'CheckSenior'))}
Private mHeld(1 To 6, 1 To 2) As Variant
Public Sub Hold(ByVal place As Long, ByVal value As Variant)
    mHeld(place, 2) = value
End Sub
Public Sub Clear(ByVal place As Long)
    mHeld(place, 2) = Empty
End Sub
Public Function Said() As String
    Dim held As Variant
    held = mHeld
    On Error Resume Next
    CheckSenior held
    Said = Err.Description
    On Error GoTo 0
End Function
"""


class Kernel(unittest.TestCase):
    """The VBA procedures of the wiring, in an interpreter, without LibreOffice."""

    published = tuple(float(value) for value in (6_000, 0.06, 75_000, 150_000, 2025, 2028))

    def machine(self, source: str) -> Interpreter:
        """Return an interpreter with one module, and beside it the arrays the year's vector is filled from."""
        found = Interpreter()
        for name, held in STORES.items():
            found.add_module(f'Option Explicit\nPublic {held}(1 To 1, 1 To 400) As Double\n', name=name)
        found.add_module(source, name='Probe')
        found.initialise()
        return found

    def test_the_years_of_the_law(self) -> None:
        """2025 to 2028 have the four figures and the people of the return, in the order of the policy row. No other year has any."""
        machine = self.machine(policy_stub())
        for place, value in enumerate(self.published, 1):
            machine.run('Hold', [place, value])
        for year in range(2024, 2031):
            for people in (0.0, 1.0, 2.0):
                with self.subTest(year=year, people=people):
                    self.assertEqual(machine.run('Said', [float(year), people]), '')
                    found = [machine.run('Found', [place]) for place in range(1, 6)]
                    self.assertEqual(found, [6_000, 75_000, 150_000, 0.06, people] if 2025 <= year <= 2028 else [0] * 5)

    def test_the_quote_is_given_the_start_of_its_return(self) -> None:
        """A Single year's vector has 75,000 and a Joint year's 150,000, with the same people, amount and rate. With nobody all four are 0."""
        machine = self.machine(vector_stub())
        text = (ENGINE / 'EngineQuote.bas').read_text(encoding='ascii')
        slots = [int(re.findall(rf'^Public Const QF_SENIOR_{name} As Long = (\d+)$', text, re.MULTILINE)[0])
                 for name in ('PEOPLE', 'AMOUNT', 'PHASEOUT_RATE', 'PHASEOUT_START')]
        filed = (ENGINE / 'EngineFactFields.bas').read_text(encoding='ascii')
        for filing, start in (('SINGLE', 75_000), ('MFJ', 150_000)):
            code = float(re.findall(rf'^Public Const CODE_FILING_STATUS_{filing} As Long = (\d+)$', filed, re.MULTILINE)[0])
            for people in (0.0, 1.0):
                for place, value in enumerate((6_000.0, 75_000.0, 150_000.0, 0.06, people), 1):
                    machine.run('Hold', [place, value])
                with self.subTest(filing=filing, people=people):
                    machine.run('Filled', [code])
                    self.assertEqual([machine.run('Found', [slot]) for slot in slots], [1, 6_000, 0.06, start] if people else [0] * 4)

    def test_the_kernel_refuses_what_python_refuses(self) -> None:
        """Every figure Python refuses by its cell the kernel refuses. A blank never reaches it: EnginePlan_Source refuses that."""
        machine = self.machine(policy_stub())
        for cell, value, said in BAD:
            if value is None:
                continue
            for place, figure in enumerate(self.published, 1):
                machine.run('Hold', [place, value if place == int(cell[1:]) - 506 else figure])
            with self.subTest(cell=cell, value=value):
                expected = next((told for end, told in KERNEL_SAYS.items() if said.endswith(end)), said)
                self.assertEqual(machine.run('Said', [2027.0, 1.0]), expected)

    def test_the_sheet_reader_says_what_python_says(self) -> None:
        """The reader of the open workbook names the same cell in the same words, and the first one when more are wrong."""
        machine = self.machine(reader_stub())

        def told(changes: Mapping[str, Any]) -> str:
            """Return what the reader says with these cells changed."""
            for place, figure in enumerate(self.published, 1):
                cell = f'B{506 + place}'
                if cell in changes and changes[cell] is None:
                    machine.run('Clear', [place])
                else:
                    machine.run('Hold', [place, changes.get(cell, figure)])
            return str(machine.run('Said', []))

        self.assertEqual(told({}), '')
        for cell, value, said in BAD:
            with self.subTest(cell=cell, value=value):
                self.assertEqual(told({cell: value}), said)
        for value in ('6000', True):
            self.assertEqual(told({'B507': value}), 'Tax_Tables!B507 needs a number.')
            self.assertEqual(told({'B511': value}), 'Tax_Tables!B511 needs a number.')
        cells = (*AMOUNTS, *YEARS)
        for number, cell in enumerate(cells):
            self.assertEqual(told(dict.fromkeys(cells[number:])), f'Tax_Tables!{cell} needs a number.')


def cases() -> dict[str, PlanInputs]:
    """Return the plans both engines price: each side of each point, one and two people, the last years, survivors, states and recorded plans."""
    recorded = {name: python_baseline_model.inputs(baseline.read(name)) for name in Movement.MOVED['households']}
    return {
        **{f'm1-single-{income:g}': alone(income) for income in (60_000, 75_000, 75_001, 174_999, 175_000)},
        **{f'm1-{state}-{first}-{second}': pair(152_000.37, (first, second), r136=state, r14=0.0251) for state, first, second in (
            ('TX', 65, 63), ('CA', 65, 64), ('KS', 63, 64), ('OR', 65, 65), ('MO', 66, 60))},
        'm1-nobody': alone(60_000, 50), 'm1-sunset': from_2027(alone(60_000, r14=0.0251)), 'm1-first-is-2029': h5b.changed(alone(60_000, 67), {130: 2028}),
        'm1-survivor': from_2027(pair(85_000, (66, 66), alive=67)), 'm1-crossing': alone(60_000, r26=900_000, r37=130_000, r27=0, r30=0),
        'm1-conversion': alone(70_000, r26=20_000, r47=20_000, r50=80), 'm1-order-2': alone(70_000, r26=900_000, r48=2, r49=100_000, r47=20_000, r50=80),
        'm1-loss': alone(20_000, r127=5_000), 'm1-other-law': h14.with_law(alone(90_000), {'B507': 5_000.5, 'B508': 0.05, 'B509': 80_000.25}),
        **{f'm1-{name}': held for name, held in recorded.items()},
    }


class InCalc(written_rows.LedgerInCalc):
    """The deduction in the VBA engine, in LibreOffice."""

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every ledger value of each case is Python's by hex, and no new field is blank in either engine."""
        for name, held in cases().items():
            with self.subTest(name=name):
                found = self.compare(name, held, (None,))
                places = {written_rows.FIELDS[key[3] - 1].name for key in found}
                self.assertLessEqual(FILLED, places)

    def test_the_first_moved_year_is_the_same(self) -> None:
        """In the first year each recorded plan moves, every field the rule sets is Python's by hex."""
        for name, year in Movement.MOVED['households'].items():
            held = python_baseline_model.inputs(baseline.read(name))
            found, plan = self.compare(name, held, (None,)), view(held)
            assert year is not None
            for field in (DEDUCTION, PEOPLE, *FIGURES, TAXABLE, TAX, STATE_TAX, ALL_TAX):
                own = ledger.BY_NAME[field]
                row = ledger.FIRST_ROW + year - plan.opening - (0 if own.sheet in ('Projection', 'Healthcare') else 1)
                values = [value for key, value in found.items() if key[2] == row and written_rows.FIELDS[key[3] - 1].name == field]
                self.assertEqual([value.hex() for value in values], [float(plan.ledger(field, year)).hex()], field)

    def test_the_engine_refuses_what_python_refuses(self) -> None:
        """VBA stops on a figure it cannot use and writes no ledger."""
        right = alone(60_000)
        base = opening.run_household('m1-refused', right)
        for cell, value, said in BAD:
            if value is None:
                continue
            with self.subTest(cell=cell, value=value):
                opening.write_supplied(self.folder, replace(base, inputs=h14.with_law(right, {cell: value})), (None,))
                fixture.write_manifest(self.folder, fixture.Manifest(
                    'ledger', fields_digest(LEDGER_FIELDS), {'households': 1, 'years': len(base.opened)}))
                for answer in ('actual_ledger.txt', 'answered.txt'):
                    (self.folder / answer).unlink(missing_ok=True)
                result = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run', {parity.FOLDER_VARIABLE: str(self.folder)},
                                          done=self.folder / 'done.txt', started=self.folder / 'started.txt', limit=600)
                self.assertEqual(result.status, 'failed', result)
                self.assertIn(next((told for end, told in KERNEL_SAYS.items() if said.endswith(end)), said), result.detail)
                self.assertFalse((self.folder / 'actual_ledger.txt').exists())


class Movement(chain.ChainTests):
    """What the unit moves: the ten recorded plans in which someone of 65 or over pays income tax in 2027 or 2028, and seven of the added ones."""

    TASK = 'cp5-m1'
    MOVED = {
        'households': {'audit-cohort-cohort73': 2027, 'audit-cohort-default75': 2027, 'audit-control-medicare': 2027, 'audit-control-smaller': 2027,
                       'audit-edge-oregon': 2027, 'audit-edge-senior': 2027, 'audit-other-oregon': 2027, 'x-ks-joint-survivor-health': 2027,
                       'x-mo-joint-survivor-sales': 2027, 'x-or-single-o2-conv': 2028},
        'added': {'x-mo-joint-cohort1956-spouse-owner': 2027, 'x-tx-single-cohort1950': 2027, 'x-tx-single-cohort1953': 2027,
                  'x-tx-single-cohort1954-typed75': 2027, 'x-tx-single-cohort1958': 2027, 'x-tx-single-cohort1959': 2027,
                  'x-tx-single-cohort1960': 2027},
        'price_paths': dict.fromkeys(('audit-cohort-cohort73', 'audit-cohort-default75', 'audit-control-medicare', 'audit-control-smaller',
                                      'audit-edge-oregon', 'audit-edge-senior', 'audit-other-oregon', 'x-ks-joint-survivor-health',
                                      'x-mo-joint-survivor-sales', 'x-or-single-o2-conv')),
        'checks': dict.fromkeys(('cohort/cohort73', 'cohort/default75', 'control/medicare', 'control/smaller', 'edge/oregon', 'edge/senior',
                                 'other/oregon'))}
    CAUSES = (
        chain.Cause('households', 'audit-cohort-cohort73', 'One person of 73: 6,000 less 6% of 22,735.85', 2027,
                    {DEDUCTION: 4_635.849056603773, ALL_TAX: 10_909.5}),
        chain.Cause('households', 'audit-cohort-default75', 'The same household with the start age blank', 2027,
                    {DEDUCTION: 4_635.849056603773, ALL_TAX: 10_909.5}),
        chain.Cause('households', 'audit-control-medicare', 'One person, all of it: 12% of 6,000 less tax', 2027, {DEDUCTION: 6_000, ALL_TAX: 4_160}),
        chain.Cause('households', 'audit-edge-senior', 'One person, all of it: 12% of 6,000 less tax', 2027, {DEDUCTION: 6_000, ALL_TAX: 3_980}),
        chain.Cause('households', 'audit-edge-oregon', 'Two people at 199,250: income pays, so the draw of 64 ends', 2027,
                    {DEDUCTION: 6_090, ALL_TAX: 38_354.45, STATE_TAX: 14_828.25, DRAW: 0}),
        chain.Cause('households', 'audit-other-oregon', 'Two people at 199,250: income pays, so the draw of 733 ends', 2027,
                    {DEDUCTION: 6_090, ALL_TAX: 38_354.45, STATE_TAX: 14_828.25, DRAW: 0}),
        chain.Cause('households', 'audit-other-oregon', 'The first shortfall ends', 2028, {SHORT: 0}),
        chain.Cause('households', 'audit-control-smaller', 'Two people at 199,250: income pays, so the draw of 733 ends', 2027,
                    {DEDUCTION: 6_090, ALL_TAX: 38_354.45, STATE_TAX: 14_828.25, DRAW: 0}),
        chain.Cause('households', 'audit-control-smaller', 'The first shortfall ends', 2028, {SHORT: 0}),
        chain.Cause('households', 'x-ks-joint-survivor-health', 'One person near the end: 6,000 less 6% of 89,066', 2027, {DEDUCTION: 656.04}),
        chain.Cause('households', 'x-mo-joint-survivor-sales', 'One person, all of it. Missouri lets the household deduct less federal tax', 2027,
                    {DEDUCTION: 6_000, STATE_TAX: 1_495.7121874}),
        chain.Cause('households', 'x-or-single-o2-conv', 'The year this person turns 65', 2028, {DEDUCTION: 4_315.382835}),
        chain.Cause('added', 'x-mo-joint-cohort1956-spouse-owner', 'Two people, all of it: 10% of 12,000 less tax, and more Missouri tax', 2027,
                    {DEDUCTION: 12_000, ALL_TAX: 1_858.49}),
        chain.Cause('added', 'x-tx-single-cohort1950', 'One person of 77: 6,000 less 6% of 28,668.12', 2027, {DEDUCTION: 4_279.91, ALL_TAX: 12_292.91}),
        chain.Cause('added', 'x-tx-single-cohort1953', 'One person of 74: 6,000 less 6% of 24,215.69', 2027, {DEDUCTION: 4_547.06, ALL_TAX: 11_254.6}),
        *(chain.Cause('added', f'x-tx-single-cohort{name}', 'One person, all of it: 12% of 6,000 less tax', 2027, {DEDUCTION: 6_000, ALL_TAX: 3_980})
          for name in ('1954-typed75', '1958', '1959', '1960')))
    FACTS: frozenset[str] = frozenset()
    # Less tax leaves more to earn, so the incomes that later surcharges test move in those plans.
    FILLED = FILLED | {h5b.TESTED}
    EDITS: Mapping[str, Mapping[str, tuple[str, ...]]] = {
        'literals': {'Projection': ('DJ3',), 'Tax_Tables': ('A514', 'B505'), 'Year_Policy': ('FS3', 'FT3', 'FU3', 'FV3', 'FW3')},
        'looks': {'Projection': ('conditionalFormatting', 'sheetData'), 'Tax_Tables': ('sheetData',), 'Year_Policy': ('conditionalFormatting', 'sheetData')},
        'modules': {
            'EngineKernel': ('EngineKernel_Policy', 'ProjectRows'),
            'EngineLedger': ('(order)', 'DecisionRows', 'EngineLedger_Base', 'EngineLedger_PolicyRow', 'SeniorDeduction'),
            'EngineLedgerFields': ('EngineLedgerFields_BlankStaged',),
            'EnginePolicy': ('(declarations)', '(order)', 'EnginePolicy_Build', 'EnginePolicy_Senior', 'ReadSenior', 'SeniorYear'),
            'EngineQuote': ('(declarations)', 'Candidate', 'LocalFederal'),
            'EngineSheetRead': ('(order)', 'CheckSenior', 'ReadBaseArea'), 'EngineYear': ('EngineYear_PolicyPlaces',)}}
    UNUSED = tuple(name for name in h15.Movement.UNUSED if name != 'senior_deduction')
    ROUNDING = 1e-9

    def reference(self, plan: chain.Recorded, year: int) -> Mapping[str, float]:
        """Return the deduction of a year by the reference, on that plan's own AGI and people, with the figures of the law."""
        values, step = plan.inputs.values, year - plan.opening
        single = values[137] == 'Single' or values[8] + step > values[54]
        people = int(values[8] + step >= 65) + int(not single and values[9] + step >= 65)
        due = float(wanted(plan.ledger(AGI, year), people, single, year))
        within = 2025 <= year <= 2028
        return {DEDUCTION: due, PEOPLE: people if within else 0, **{name: figure if within else 0 for name, figure in FIGURES.items()}}

    def test_chain_is_the_engine_now(self) -> None:
        """(a, b) The base and every unit's moves are, by hex, the facts of this tree. The figures and the build are held elsewhere."""
        self.hold_the_engine()

    def test_only_the_named_plans_move(self) -> None:
        """(c) The named plans move, from the years typed here on. No fact moves."""
        self.hold_the_named_plans()

    def test_each_cause(self) -> None:
        """(d) The deduction and the taxes of the first year are the figures typed here."""
        self.hold_each_cause()

    def test_moved_plans_are_the_reference(self) -> None:
        """(e) In every year of the moved plans the deduction is the reference's, and the year's cash adds up."""
        self.hold_the_reference()

    def test_unused_inputs_change_no_figure(self) -> None:
        """(f) An input or law block no rule uses yet gives the same figures blank and with a value."""
        self.hold_the_unused_inputs()

    def test_only_the_named_edits(self) -> None:
        """(g) The cells and VBA procedures that change are those typed here."""
        self.hold_the_named_edits()

    def test_nobody_in_the_example_is_65(self) -> None:
        """The people of the example are 36 and 34 in 2027, so no scenario moves, in the base plan or in its market trials."""
        for name, entry in self._moved()['readings'].items():
            with self.subTest(reading=name):
                self.assertEqual(entry['status'], 'words')
                self.assertEqual({field.removeprefix('view.') for field in entry['fields']} - FILLED, set())
        self.assertEqual(list(self._moved().get('tapes', {})), [])


class Reversal(unittest.TestCase):
    """Each registered mistake of the wiring turns a named test of this module red, in a copy of the tree."""

    def test_each_mutant_is_seen(self) -> None:
        """Every entry of the wiring is ready, and none survives."""
        entries = [item for item in mutation_cp5.load() if item['task'] == 'cp5-m1' and item['test'].startswith('test_policy_m1.')]
        self.assertEqual([item['id'] for item in entries],
                         ['m1.not_wired', 'm1.rows_swapped', 'm1.count_by_age', 'm1.vba_in_2029', 'm1.vba_start_swapped', 'm1.vba_quote_start_swapped'])
        for item in entries:
            with self.subTest(mutant=item['id']):
                self.assertEqual(item['status'], 'ready')
                self.assertFalse(mutation_cp5.survives(item))


if __name__ == '__main__':
    unittest.main()
