"""Treasury interest is left out of state income tax and out of nothing else.

``TaxInputs.state_exempt_interest`` is the part of a year's interest that funds marked Y pay. These tests price it in each
state against amounts worked out by hand, against the plain oracle (``state_plain``) and along the traced price. All
figures are fictional.
"""

from __future__ import annotations

import itertools
import math
import random
import unittest
from dataclasses import replace
from functools import cache, lru_cache
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import mock

import engine_parity as parity
import engine_quote_fixture as quote_fixture
import python_baseline
import python_baseline_model
import state_gap
import state_plain
import test_written_rows as written_rows
from fresh_risk_fixture import fresh_risk_workbook
from pyopenvba.interpreter import Interpreter
from risk_engine import facts as plan_facts
from risk_engine import ledger, state_schedules
from risk_engine.funding import FundingInputs, solve_funding
from risk_engine.plan_inputs import PlanInputs
from risk_engine.quote import quote, quote_facts
from risk_engine.quote_local import local_quote
from risk_engine.state_quote import SharedHousehold
from risk_engine.tax import TaxInputs, TaxResult, TaxTables, YearTax
from state_policy import (
    CALIFORNIA_POLICY, FLORIDA_POLICY, KANSAS_SHARED_POLICY, MISSOURI_POLICY, OREGON_SHARED_POLICY, TEXAS_POLICY, StatePolicy,
)
from xlsx_read import Workbook

INFLATION = .025
INTEREST = 3_500.0
TAXED = {'CA': CALIFORNIA_POLICY, 'KS': KANSAS_SHARED_POLICY, 'OR': OREGON_SHARED_POLICY, 'MO': MISSOURI_POLICY}
FREE = {'FL': FLORIDA_POLICY, 'TX': TEXAS_POLICY}
# Single, 60, 2027, wages of $100,000 and $3,500 of Treasury interest: the state tax saved when nothing, half and all of
# the taxable account is sold.
SAVED = {'CA': (325.50, 162.75, 0), 'KS': (195.30, 97.65, 0), 'OR': (306.25, 153.125, 0), 'MO': (228.70, 144.64, 0),
         'FL': (0, 0, 0), 'TX': (0, 0, 0)}
# What an exempt amount may change in a year's tax, for the same withdrawals.
STATE_LINES = {'total_tax', 'ca_loss', 'california_taxable', 'california_tax', 'california_agi', 'california_exemption_credit',
               'state_income_tax'}


@lru_cache(maxsize=1)
def cells() -> dict[str, float]:
    """The current federal planning tables."""
    with Workbook(fresh_risk_workbook()) as book:
        found = {cell.coordinate: cell.value for row in book['Tax_Tables'].iter_rows()
                 for cell in row if type(cell.value) in (int, float)}
    return {**found, 'B219': 1}


def year_tax(policy: StatePolicy, *, status: str = 'Single', ages: tuple[int, int] = (60, 0), year: int = 2027) -> YearTax:
    """One tax year of a state."""
    index = (1 + INFLATION) ** (year - 2026)
    return TaxTables.from_cells(cells(), state_policy=policy).for_year(year, INFLATION, index, status, *ages)


def income(wages: float = 100_000.0, *, primary: float | None = None, interest: float = INTEREST, exempt: float = INTEREST,
           **changes: object) -> TaxInputs:
    """A year of wages and interest. ``primary`` is the first person's part of the wages, all of them if not given."""
    household = SharedHousehold(primary_benefit_share=0.5, primary_wages=wages if primary is None else primary, primary_deferral=0.0,
                                primary_hsa=0.0, other_income=0.0, account_owner=1, marketplace=(0.0, 0.0, 0.0))
    return TaxInputs(**{'ordinary_income': wages, 'investment_interest': interest, 'household': household,
                        'state_exempt_interest': exempt, **changes})


def cash(value: float = 100_000.0, **changes: object) -> FundingInputs:
    """The cash facts of a year with a taxable account at cost and no other account."""
    return FundingInputs(**{
        'cash_income': 100_000.0, 'required_spending': 60_000.0, 'hsa_paid': 0.0, 'opening_tax_payable': 0.0,
        'taxable_available': value, 'traditional_available': 0.0, 'roth_available': 0.0, 'mandatory': 0.0, 'headroom': 0.0,
        'opening_traditional': 0.0, 'roth_access': (0.0,) * 7, 'basis_ratio': 1.0, 'requested_conversion': 0.0, 'order': 1,
        'conversion_allowed': False, 'aca_actual': 0.0, 'aca_benchmark': 0.0, 'aca_fpl': 0.0, **changes})


def priced(tax: YearTax, inputs: TaxInputs, sold: float = 0.0) -> TaxResult:
    """The year's tax after a sale of part of the $100,000 taxable account."""
    return quote(quote_facts(tax, inputs, cash()), sold, False).tax


def saved(tax: YearTax, inputs: TaxInputs, sold: float = 0.0) -> float:
    """The state tax an exempt amount saves."""
    return priced(tax, replace(inputs, state_exempt_interest=0.0), sold).state_income_tax - priced(tax, inputs, sold).state_income_tax


class SavingsTests(unittest.TestCase):
    """The amounts of the approved design, section 6."""

    def test_each_state_saves_what_the_design_says(self) -> None:
        """With nothing, half and all of the account sold. Federal tax does not move."""
        for state, policy in (TAXED | FREE).items():
            for sold, wanted in zip((0.0, 50_000.0, 100_000.0), SAVED[state], strict=True):
                with self.subTest(state=state, sold=sold):
                    self.assertAlmostEqual(saved(year_tax(policy), income(), sold), wanted, delta=.006)

    def test_only_the_lines_of_the_state_return_change(self) -> None:
        """Federal tax, taxable benefits, surcharge and Marketplace income keep every digit."""
        for state, policy in (TAXED | FREE).items():
            with self.subTest(state=state):
                tax = year_tax(policy, ages=(66, 0))
                inputs = income(40_000.0, social_security=30_000.0, qualified_dividends=2_000.0, opening_ca_loss=5_000.0, opening_federal_loss=5_000.0)
                with_it, without = (tax.evaluate(replace(inputs, state_exempt_interest=amount), 20_000.0, 0.0, 1_000.0) for amount in (INTEREST, 0.0))
                changed = {name for name in TaxResult.__slots__ if getattr(with_it, name) != getattr(without, name)}
                self.assertLessEqual(changed, STATE_LINES)
                self.assertEqual('state_income_tax' in changed, state in TAXED)

    def test_oregon_credit_ends_on_federal_income(self) -> None:
        """Wages of $97,000 and $3,500 of exempt interest: Oregon income is $97,000 but the credit is still lost."""
        tax = year_tax(OREGON_SHARED_POLICY)
        self.assertGreater(priced(tax, income(97_000.0, interest=0.0, exempt=0.0)).california_exemption_credit, 0)
        found = priced(tax, income(97_000.0))
        self.assertEqual((found.agi, found.california_agi, found.california_exemption_credit), (100_500.0, 97_000.0, 0))

    def test_only_the_exempt_part_of_the_interest_is_left_out(self) -> None:
        """One fund marked Y and one marked N: the second one's interest is taxed."""
        for state, policy in TAXED.items():
            with self.subTest(state=state):
                tax = year_tax(policy)
                partly = priced(tax, income(interest=5_000.0, exempt=2_000.0))
                self.assertAlmostEqual(partly.california_agi, 103_000.0, delta=1e-9)

    def test_a_missouri_couple_takes_half_each(self) -> None:
        """One earner. Each owner's Missouri income falls by half, so the owner split moves too."""
        tax = year_tax(MISSOURI_POLICY, status='MFJ', ages=(60, 58))
        inputs = income(10_000.0, primary=10_000.0, interest=40_000.0, exempt=40_000.0)
        found, = {priced(tax, inputs).california_agi}
        self.assertEqual(found, 10_000.0)
        shares = {}
        for exempt in (0.0, 40_000.0):
            with mock.patch.object(state_schedules, '_primary_income_percent', side_effect=state_schedules._primary_income_percent) as split:
                priced(tax, replace(inputs, state_exempt_interest=exempt))
            shares[exempt] = split.call_args.args[0]
        self.assertEqual(shares, {0.0: (30_000.0, 20_000.0), 40_000.0: (10_000.0, 0.0)})

    def test_no_amount_runs_the_old_arithmetic(self) -> None:
        """A year without exempt interest prices no subtraction, so it keeps every digit of the earlier engine."""
        for state, policy in TAXED.items():
            with self.subTest(state=state), mock.patch.object(state_schedules, '_exempt', side_effect=AssertionError('priced')):
                priced(year_tax(policy), income(exempt=0.0))


class AgreementTests(unittest.TestCase):
    """The point price against the plain oracle, and the traced price against the point price."""

    @staticmethod
    def drawn(seed: int) -> tuple[YearTax, TaxInputs, FundingInputs]:
        """One fictional year, some with losses, a negative spouse amount and interest above all other income."""
        pick = random.Random(seed)
        joint = pick.random() < .6
        policy = tuple(TAXED.values())[seed % 4]
        ages = (pick.choice((45, 60, 62, 66)), pick.choice((44, 61, 63, 67)) if joint else 0)
        # Wages on a tier of Missouri's federal-tax deduction: the order of the additions then decides the tier.
        wages = pick.choice((0.0, 9_000.0, pick.uniform(0, 160_000), pick.choice((25_000.0, 50_000.0, 100_000.0, 125_000.0))))
        primary = pick.choice((0.0, wages, wages * pick.random())) if joint else wages
        value = pick.choice((50_000.0, 400_000.0, pick.uniform(1_000, 2_000_000)))
        interest = value * pick.choice((.035, .01, .08))
        exempt = interest * pick.choice((1.0, 1.0, .5, pick.random()))
        benefits = pick.choice((0.0, 24_000.0, 48_000.0))
        inputs = replace(
            income(wages, primary=primary, interest=interest, exempt=exempt), qualified_dividends=value * pick.choice((0, .01)),
            social_security=benefits, opening_federal_loss=pick.choice((0.0, 0.0, 9_000.0)), opening_ca_loss=pick.choice((0.0, 9_000.0)))
        assert inputs.household is not None
        inputs = replace(inputs, household=replace(inputs.household, account_owner=pick.choice((1, 2)) if joint else 1,
                                                   primary_benefit_share=pick.choice((0.0, .5, 1.0))))
        traditional = pick.choice((0.0, 300_000.0))
        facts = cash(value, cash_income=wages + benefits, required_spending=pick.uniform(10_000, 200_000), basis_ratio=pick.choice((1.0, .6, 1.2)),
                     traditional_available=traditional, opening_traditional=traditional)
        return year_tax(policy, status='MFJ' if joint else 'Single', ages=ages, year=pick.choice((2027, 2035))), inputs, facts

    def test_the_point_price_is_the_plain_oracle(self) -> None:
        """800 years at several sales: within the bound the state form is always held to."""
        prices, seen = 0, set()
        priced_state = state_schedules.price_state
        for seed in range(800):
            tax, inputs, facts = self.drawn(seed)
            requests: list[tuple[object, ...]] = []

            def keep(*args: object, **options: object) -> object:
                """Keep a request and price it."""
                requests.append(args)
                return priced_state(*args, **options)

            with mock.patch.object(state_schedules, 'price_state', keep):
                for part in (0.0, .37, 1.0):
                    quote(quote_facts(tax, inputs, facts), part * facts.taxable_available, False)
            for year, year_income, request, share in requests:
                found = priced_state(year, year_income, request, share, detail=False)
                plain = state_plain.plain_price_state(year, year_income, request, share, detail=False)
                limit = state_gap.bound(state_schedules.request_measures(request, share))
                self.assertLessEqual(abs(found.income_tax - plain.income_tax), limit, (seed, request))
                self.assertLessEqual(abs(found.state_agi - plain.state_agi), limit, (seed, request))
                prices += 1
                seen.add((tax.state.policy.jurisdiction, found.state_agi < 0, plain.income_tax > 0))
        self.assertEqual(prices, 2_400)
        self.assertLessEqual({(state, False, True) for state in TAXED} | {('MO', True, False), ('KS', True, False)}, seen)

    def test_the_traced_price_is_the_point_price(self) -> None:
        """At a start and halfway along each piece the walk's prediction is the plain margin."""
        pieces = 0
        for seed in range(160):
            tax, inputs, facts = self.drawn(seed)
            year = quote_facts(tax, inputs, facts)
            position, capacity = 0.0, year.allocation.capacity
            for _ in range(60):
                local = local_quote(year, position, False)
                end = min(position + local.distance, capacity)
                if end - position > .002:
                    half = (end - position) / 2
                    predicted = local.piece[0] + local.piece[1] * half + local.piece[2] * half * half
                    self.assertAlmostEqual(predicted, float(quote(year, position + half, False).cash.margin), delta=1e-6,
                                           msg=f'{seed} at {position + half}')
                    pieces += 1
                if end >= capacity:
                    break
                position = math.nextafter(end, math.inf) if end == position else end
        self.assertGreater(pieces, 1_000)

    def test_an_exempt_amount_does_not_raise_the_tax(self) -> None:
        """Except where Missouri's whole-percent split of a couple's income moves: the most it adds is measured here."""
        raised: dict[str, float] = {}
        for seed, part in itertools.product(range(800), (0.0, .5)):
            tax, inputs, facts = self.drawn(seed)
            sold = part * facts.taxable_available
            with_it, without = (quote(quote_facts(tax, replace(inputs, state_exempt_interest=amount), facts), sold, False).tax.state_income_tax
                                for amount in (inputs.state_exempt_interest, 0.0))
            state = tax.state.policy.jurisdiction + (' joint' if tax.filing_status == 'MFJ' else '')
            if with_it > without + 1e-9:
                raised[state] = max(raised.get(state, 0.0), with_it - without)
        self.assertLessEqual(set(raised), {'MO joint'}, raised)
        # A wider run of 3,000 years found four, the largest $29.35. The guide gives that figure.
        self.assertLess(max(raised.values(), default=0.0), 25.0, raised)


# Wages on a tier of Missouri's federal tax deduction, on a half percent of a couple's split or on a step of Oregon's chart, and two that
# are on none of them: filing, wages, the first person's part.
ROUND = (('Single', 25_000.0, 25_000.0), ('Single', 50_000.0, 50_000.0), ('Single', 100_000.0, 100_000.0), ('Single', 125_000.0, 125_000.0),
         ('MFJ', 50_000.0, 50_000.0), ('MFJ', 100_000.0, 100_000.0), ('MFJ', 125_000.0, 125_000.0), ('MFJ', 60_000.0, 4_500.0),
         ('MFJ', 80_000.0, 2_000.0), ('Single', 14_620.0, 14_620.0), ('Single', 127_970.0, 127_970.0), ('MFJ', 255_945.0, 255_945.0),
         ('Single', 100_000.5, 100_000.5), ('MFJ', 80_000.0, 6_100.0))


def round_year(policy: StatePolicy, filing: str, wages: float, primary: float, pick: random.Random) -> tuple[YearTax, TaxInputs, FundingInputs]:
    """A year whose taxable account holds Treasury funds alone, some of them bought for less than they are worth now."""
    value = round(pick.uniform(100_000, 2_000_000), 2)
    return (year_tax(policy, status=filing, ages=(60, 58 if filing == 'MFJ' else 0)),
            income(wages, primary=primary, interest=value * .035, exempt=value * .035),
            cash(value, cash_income=wages, required_spending=round(wages + pick.uniform(5_000, 60_000), 2), basis_ratio=pick.choice((1.0, 1.0, .97))))


# The same wages after a deducted loss of $3,000, with an account that pays less interest than that.
LOSS = tuple((wages, primary) for wages in (53_000.0, 103_000.0, 128_000.0) for primary in (wages, 0.0))


def loss_year(policy: StatePolicy, wages: float, primary: float, pick: random.Random) -> tuple[YearTax, TaxInputs, FundingInputs]:
    """A couple's year with a capital loss carried in and one earner, so the other's income is below zero."""
    value = round(pick.uniform(20_000, 85_000), 2)
    return (year_tax(policy, status='MFJ', ages=(60, 58)),
            income(wages, primary=primary, interest=value * .035, exempt=value * .035, opening_federal_loss=9_000.0, opening_ca_loss=9_000.0),
            cash(value, cash_income=wages, required_spending=round(wages + pick.uniform(5_000, value / 2), 2)))


# A couple's wages and the first person's share of them. Each share is on a half percent, where the whole percent of the split turns.
HALF = tuple((wages, share) for share in (.145, .875, .925, .955) for wages in (52_000.0, 87_350.0, 95_000.0, 103_000.0))


def half_year(policy: StatePolicy, wages: float, share: float, pick: random.Random) -> tuple[YearTax, TaxInputs, FundingInputs]:
    """A couple's year with two earners, wages that have grown for some years, and Treasury funds alone."""
    wages, value = wages * 1.035 ** pick.randrange(6), round(pick.uniform(100_000, 900_000), 2)
    return (year_tax(policy, status='MFJ', ages=(60, 58)),
            income(wages, primary=share * wages, interest=value * .035, exempt=value * .035),
            cash(value, cash_income=wages, required_spending=round(wages + pick.uniform(5_000, 40_000), 2)))


class RoundIncomeTests(unittest.TestCase):
    """Interest that is left out in full leaves a year's state income the same at every sale, to the last digit."""

    def ends_as_without(self, tax: YearTax, inputs: TaxInputs, facts: FundingInputs) -> None:
        """The year is solved, and is funded if it is with no exempt amount. A year that needs review raises."""
        without = solve_funding(tax, replace(inputs, state_exempt_interest=0.0), facts).status
        self.assertIn(solve_funding(tax, inputs, facts).status, {without, 'Funded'})

    def test_a_couple_on_a_half_percent_is_solved(self) -> None:
        """The split stays on its half percent at every sale. Point price and traced price must round it the same way."""
        for number, (wages, share) in enumerate(HALF):
            pick = random.Random(number)
            for _ in range(60):
                year = half_year(TAXED['MO'], wages, share, pick)
                with self.subTest(wages=wages, share=share, spending=year[2].required_spending):
                    self.ends_as_without(*year)

    def test_a_year_on_a_tier_or_a_step_is_solved(self) -> None:
        """60 accounts for each income and state. None goes to review. With the interest added and taken off again a quarter did."""
        for state, policy in TAXED.items():
            for number, (filing, wages, primary) in enumerate(ROUND):
                pick = random.Random(number)
                for _ in range(60):
                    year = round_year(policy, filing, wages, primary, pick)
                    with self.subTest(state=state, filing=filing, wages=wages, primary=primary, account=year[2].taxable_available):
                        self.ends_as_without(*year)

    def test_a_couple_with_a_loss_and_one_earner_is_solved(self) -> None:
        """150 accounts for each income. Many of Missouri's went to review when the two incomes were added."""
        for state, policy in TAXED.items():
            for number, (wages, primary) in enumerate(LOSS):
                pick = random.Random(number)
                for _ in range(150 if state == 'MO' else 20):
                    year = loss_year(policy, wages, primary, pick)
                    with self.subTest(state=state, wages=wages, primary=primary, account=year[2].taxable_available):
                        self.ends_as_without(*year)

    def test_the_drawn_years_are_solved_as_without_an_exempt_amount(self) -> None:
        """A drawn year ends with the same status, or a better one, as with every fund at N."""
        for seed in range(400):
            tax, inputs, facts = AgreementTests.drawn(seed)
            with self.subTest(seed=seed):
                self.ends_as_without(tax, inputs, facts)


class RefusalTests(unittest.TestCase):
    """An amount that cannot be is refused before any price."""

    def test_an_impossible_amount_is_refused(self) -> None:
        """Below zero, above the interest, or not a number."""
        tax = year_tax(KANSAS_SHARED_POLICY)
        for amount in (-1.0, INTEREST + .01, math.nan, math.inf):
            with self.subTest(amount=amount), self.assertRaisesRegex(ValueError, 'valid account and tax facts'):
                solve_funding(tax, income(exempt=amount), cash())
        solve_funding(tax, income(exempt=INTEREST), cash())


@cache
def asked() -> tuple[quote_fixture.Case, ...]:
    """The first years of the drawn sample, each walked in full by both engines."""
    cases = [quote_fixture.Case(f'{tuple(TAXED)[seed % 4]}/{seed}', quote_facts(*AgreementTests.drawn(seed))) for seed in range(48)]
    pick = random.Random(117)
    cases += [quote_fixture.Case(f'MO round/{number}', quote_facts(*round_year(MISSOURI_POLICY, *row, pick))) for number, row in enumerate(ROUND)]
    cases += [quote_fixture.Case(f'MO loss/{number}', quote_facts(*loss_year(MISSOURI_POLICY, *row, pick))) for number, row in enumerate(LOSS)]
    cases += [quote_fixture.Case(f'OR round/{number}', quote_facts(*round_year(OREGON_SHARED_POLICY, *row, pick)))
              for number, row in enumerate(ROUND) if row[1] in (14_620.0, 127_970.0, 255_945.0)]
    cases += [quote_fixture.Case(f'MO half/{number}', quote_facts(*half_year(MISSOURI_POLICY, *row, pick))) for number, row in enumerate(HALF)]
    return tuple(quote_fixture.build(cases, seed=117, thorough=True))


def level(name: str, salary: float, account: float, share: float) -> PlanInputs:
    """A plan whose salary is not saved from, with every taxable dollar in the marked cash fund.

    The salary never grows, unless two people earn it (`share` below 1).
    """
    held = plan(name)
    cash_only = (0.0, 0.0, 0.0, 1.0, 0.0)
    mix = replace(held.allocation, working=(cash_only, *held.allocation.working[1:]), retirement=(cash_only, *held.allocation.retirement[1:]))
    return replace(held, allocation=mix, values=held.values | {12: salary, 13: 0.0, 25: account, 30: 0.0, 32: 0.0, 33: 0.0, 35: 0.0,
                                                               36: salary * .9} | OTHERS[name]
                   | ({} if share == 1.0 else {11: 2, 13: .035, 36: salary * 1.15, 126: share, 127: 0.0}))


# What else such a plan needs. Missouri's couple has one earner and a capital loss to carry. Oregon's worker is 45 with this account alone.
OTHERS: dict[str, dict[int, object]] = {
    'mo-single': {}, 'mo-joint': {11: 1, 42: 0.0, 126: 1.0, 127: 60_000.0},
    'x-or-single-o2-conv': {8: 45, 10: 60, 26: 0.0, 27: 0.0, 42: 0.0, 43: 0.0, 51: 1_500_000.0, 127: 0.0}}
LEVEL = (*(('mo-single', salary, 300_000.0 + 12_345.67 * number, 1.0) for salary in (25_000.0, 50_000.0, 100_000.0) for number in range(3)),
         *(('mo-joint', salary, 40_000.0 + 2_345.67 * number, 1.0) for salary in (53_000.0, 103_000.0, 128_000.0) for number in range(2)),
         *(('x-or-single-o2-conv', 127_970.0, 1_500_000.0 + 98_765.43 * number, 1.0) for number in range(2)),
         *(('mo-joint', 95_000.0, 900_000.0 + 12_345.67 * number, share) for share in (.145, .925) for number in range(2)))
LEFT_OUT = '    If EngineQuote.mF(QF_STATE_EXEMPT_INTEREST) <> 0 Then agi = LSub(agi, ExemptInterest())\n'
NOTED = '    mNoteAgi = EngineSchedule.mV(agi)\n'
# One mistake each: name, module, the text and what replaces it.
PLANTED = (
    *((f'{state} leaves nothing out', 'EngineState', LEFT_OUT + NOTED + line, NOTED + line) for state, line in (
        ('California', '    taxable = Max2(RULE_CALIFORNIA_DEDUCTION'), ('Kansas', '    PriceKansas = '))),
    ('Missouri leaves nothing out', 'EngineState', '    excluded = (EngineQuote.mF(QF_STATE_EXEMPT_INTEREST) <> 0)\n', ''),
    ('Oregon leaves nothing out', 'EngineState', ', KeptIncome(mSlotCapital))\n', ', LAdd(KeptIncome(mSlotCapital), ExemptInterest()))\n'),
    ('Missouri adds the interest and takes it off again', 'EngineState', '                   LAdd(LAdd(LPlus(moved, EngineQuote.mF(QF_ORDINARY_INCOME)), kept), mSlotTaxableSs))\n',
     '                   LSub(LSub(mSlotAgi, ExemptInterest()), gain))\n'),
    ('The split of two still incomes is read by its trace', 'EngineState', '    If still Then\n', '    If EngineSchedule.mPlain Then\n'),
    ('A sale does not lower it', 'EngineState', 'LScale(EngineQuote.mF(QF_STATE_EXEMPT_INTEREST), mSlotShare)',
     'LConst(EngineQuote.mF(QF_STATE_EXEMPT_INTEREST))'),
    ('Oregon ends its credit on state income', 'EngineState', 'credit = Lookup(3, mSlotAgi)', 'credit = Lookup(3, agi)'),
)
# Bonds and cash of a recorded plan of asset classes are Treasury funds here.
MARKED = (False, False, True, True, False)
# The plain plans of Kansas and Oregon hold no bonds in the taxable account.
PLANS = ('ca-single', 'x-ks-joint-save-cobra-sell', 'x-or-joint-o2-conv', 'x-or-single-o2-conv', 'mo-joint', 'mo-single', 'tx-single')


def plan(name: str, marks: tuple[object, ...] | None = MARKED) -> PlanInputs:
    """A recorded fictional plan with these answers."""
    return replace(python_baseline_model.inputs(python_baseline.read(name)), state_exempt=marks)


class PlanTests(unittest.TestCase):
    """The answers of the funds reach each year of a plan."""

    def test_the_yield_counts_the_marked_funds_alone(self) -> None:
        """The taxable account's share of each marked fund times its interest yield, for each phase."""
        held = plan('mo-joint')
        mix = held.allocation
        found = plan_facts.assumptions(held)
        for weights, exempt, whole in zip((mix.working[0], mix.retirement[0]), found.state_exempt_yields,
                                          (found.yields_working[1], found.yields_retired[1]), strict=True):
            self.assertAlmostEqual(exempt, weights[2] * mix.ordinary_yields[2] + weights[3] * mix.ordinary_yields[3], places=15)
            self.assertLess(0, exempt)
            self.assertLessEqual(exempt, whole)
        for marks in (None, (False,) * 5):
            self.assertEqual(plan_facts.assumptions(plan('mo-joint', marks)).state_exempt_yields, (0, 0))
        self.assertEqual(plan_facts.assumptions(plan('mo-joint', (True,) * 5)).state_exempt_yields, (found.yields_working[1], found.yields_retired[1]))

    def test_a_plan_pays_less_state_tax_and_less_tax_in_its_first_year(self) -> None:
        """In a state without an income tax no figure of any year moves."""
        for name in PLANS:
            with self.subTest(name):
                with_it, without = (written_rows.expected(name, plan(name, marks), (None,)) for marks in (MARKED, (False,) * 5))
                self.assertEqual(with_it.keys(), without.keys())
                if name == 'tx-single':
                    self.assertEqual(with_it, without)
                    continue
                place = {field.name: number for number, field in enumerate(written_rows.FIELDS, 1)}
                state = place['projection.state_income_tax']
                self.assertLess(*(sum(value for key, value in rows.items() if key[3] == state) for rows in (with_it, without)))
                # The first year the state tax falls. A smaller bill then takes less money out of the accounts, so a
                # little more interest and less gain is left on the federal return. The tax of the year still falls.
                first = min(key[2] for key in without if key[3] == state and with_it[key] != without[key])
                for key in without:
                    if key[2] == first and key[3] in (state, place['projection.current_year_tax']):
                        self.assertLess(with_it[key], without[key])

    def test_marks_of_another_shape_are_refused(self) -> None:
        """One answer for each fund."""
        for marks in ((True,) * 4, (False, False, 2, True, False), (False, False, 1.0, True, False)):
            with self.subTest(marks=marks), self.assertRaises(ValueError):
                plan_facts.assumptions(plan('mo-joint', marks))


    def test_a_level_salary_on_a_tier_runs_to_the_end(self) -> None:
        """Every year of each plan is computed. Before, most stopped for review."""
        for name, salary, account, share in LEVEL:
            with self.subTest(name, salary=salary, account=account, share=share):
                self.assertTrue(written_rows.expected(name, level(name, salary, account, share), (None,)))


class QuoteInTheInterpreter(unittest.TestCase):
    """The VBA quote without LibreOffice."""

    def test_vba_equals_python_on_a_part_of_the_years(self) -> None:
        """The margin and the state tax of some draws, by hex."""
        machine = Interpreter()
        for name, source in parity.kernel_sources().items():
            if name in ('EngineSchedule', 'EngineStatePolicy', 'EngineQuote', 'EngineState', 'EngineLegal', 'EngineMath', 'EngineFunding',
                        'EngineDecimal'):
                machine.add_module(source, name=name)
        machine.initialise()
        checked = 0
        for case in asked()[:16]:
            vector = quote_fixture.flatten(case.facts)
            self.assertGreater(vector[quote_fixture.PLACE['STATE_EXEMPT_INTEREST'] - 1], 0)
            values = machine.make_array([(1, len(vector))], 'Double', machine.module('EngineQuote'))
            for place, value in enumerate(vector, 1):
                values.set([place], value)
            machine.run('EngineQuote_Load', [values, len(vector)])
            for op, convert, side, draw in [request for request in case.requests if request[0] == quote_fixture.OP_PLAIN][::9]:
                status, expected, _ = quote_fixture.expected_answer(case.facts, op, convert, side, draw)
                with self.subTest(case=case.name, draw=draw):
                    self.assertEqual(machine.run('EngineQuote_Plain', [draw, convert]), status)
                    if not status:
                        self.assertEqual([float(machine.run('EngineQuote_Out', [k])).hex() for k in range(1, len(expected) + 1)],
                                         [x.hex() for x in expected])
                        checked += 1
        self.assertGreater(checked, 50)


class QuoteInCalc(unittest.TestCase):
    """The VBA quote in LibreOffice equals Python's by hex on every drawn year, along the whole walk."""

    folder: Path
    part: Path
    profile: Path
    counts: dict[str, int]

    @classmethod
    def setUpClass(cls) -> None:
        """Write the years and make a disposable profile."""
        scratch = TemporaryDirectory(prefix='treasury-quote-')
        cls.addClassCleanup(scratch.cleanup)
        root = Path(scratch.name).resolve()
        cls.folder, cls.profile = root / 'fixture', root / 'profile'
        verdict, reason = parity.settle(parity.create_profile(cls.profile), required=parity.calc_required())
        if verdict == 'skip':
            raise unittest.SkipTest(reason)
        if verdict == 'fail':
            raise AssertionError(reason)
        cls.counts = quote_fixture.write_fixture(cls.folder, asked())
        cls.part = root / 'part'
        quote_fixture.write_fixture(cls.part, (*asked()[8:20], *asked()[48:]))

    def report(self, folder: Path, changes: tuple[tuple[str, str, str], ...] = ()) -> quote_fixture.QuoteReport:
        """Run the years through the engine, or through one with a planted mistake, and compare the answers with Python's."""
        sources = parity.loader_sources()
        for module, old, new in changes:
            self.assertEqual(sources[module].count(old), 1, old)
            sources[module] = sources[module].replace(old, new)
        parity.install_profile(self.profile, sources)
        outcome, found = quote_fixture.run_quote(self.profile, folder)
        self.assertEqual(outcome.status, 'done', outcome.detail)
        assert found is not None
        return found

    def test_vba_equals_python_and_sees_each_mistake(self) -> None:
        """Every value, change, code and refusal. Then one mistake at a time, on three years of each state and Missouri's round incomes."""
        found = self.report(self.folder)
        self.assertTrue(found.exact, (found.differing[:5], found.missing[:5], found.extra[:5]))
        self.assertEqual(found.compared, self.counts['values'])
        print(f'\nTreasury interest: {found.compared:,} values of {self.counts["requests"]:,} quotes on {self.counts["cases"]} years equal by hex')
        for name, module, old, new in PLANTED:
            with self.subTest(name):
                self.assertFalse(self.report(self.part, ((module, old, new),)).exact)


class YearsInCalc(written_rows.LedgerInCalc):
    """Whole plans in the VBA engine, in LibreOffice."""

    def test_every_written_value_equals_python(self) -> None:
        """Each state's plan with its bonds and cash marked."""
        for name in PLANS:
            with self.subTest(name):
                self.compare(name, plan(name), (None,))
        for name, salary, account, share in LEVEL:
            with self.subTest(name, salary=salary, account=account, share=share):
                self.compare(name, level(name, salary, account, share), (None,))


if __name__ == '__main__':
    unittest.main()
