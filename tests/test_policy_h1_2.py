"""Task cp5-h1-2: a couple has two Social Security benefits, and a survivor has one.

The rule: each person's yearly amount is paid from the year they reach their own claim age, or from the first plan year when
they are past it. It rises with prices from that year on and never falls. In a survivor year the entered share of both amounts
together is paid on the primary's index, from the primary's claim year on, and the spouse's benefit has ended (owner decision
of 2026-12-15). A Single plan never reads a spouse row, whatever it holds.

``Rule`` holds that in the Python engine against ``reference/social_security.py`` and the hand figures of
``reference/worked_cases.json``. ``Entries`` holds what is refused and by which cell, and what an older workbook stands for.
``Written`` holds the ledger fields and the reader of a saved workbook, ``Shown`` the words of the report, ``InCalc`` the VBA
engine, its sheet reader and the formulas, and ``Movement`` what moves.
"""
from __future__ import annotations

import json
import re
import unittest
from collections.abc import Mapping, Sequence
from dataclasses import replace
from fractions import Fraction
from pathlib import Path
from typing import Any
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

import engine_candidate_workbook
import engine_fixture as fixture
import engine_parity as parity
import engine_year_opening as opening
import input_order
import policy_moves as chain
import python_baseline as baseline
import python_baseline_model
import reader_refusal_census_cases as reader
import reader_refusal_census_live as live
import saved_ledger
import test_policy_c1 as c1
import test_policy_h1_1 as h11
import test_policy_h4_5 as h45
import test_policy_h5b as h5b
import test_written_rows as written_rows
from parity_fields import LEDGER_FIELDS, fields_digest
from policy_reference import LAW, social_security
from risk_engine import annual, facts, ledger, market, scenario
from risk_engine.facts import YearFacts
from risk_engine.market import FIXED_STRESSES, PathSpec, path_model, plan_ages
from risk_engine.plan_inputs import PlanInputs, ScenarioError
from workbook_recalc import recalculate

HAND = json.loads((Path(__file__).parent / 'reference' / 'worked_cases.json').read_text(encoding='utf-8'))
AMOUNT, CLAIM, SHARE, THEIRS, THEIR_CLAIM = 44, 45, 55, 146, 147
BENEFIT = 'projection.social_security'
INDEXES = ('projection.benefit_index_primary', 'projection.benefit_index_spouse')
GROSS = ('projection.benefit_gross_primary', 'projection.benefit_gross_spouse')
TOTAL = 'projection.benefit_gross_total'
FILLED = frozenset((*INDEXES, *GROSS, TOTAL))
ASK = 'Enter an amount from 0 to 1 trillion on Plan Inputs row 23'
READER = f'Plan Inputs!D23: {ASK}.'
ENGINE_SAYS = {AMOUNT: 'Inputs row 44 needs a yearly Social Security benefit of 0 or more.',
               THEIRS: 'Inputs row 146 needs a yearly Social Security benefit of 0 or more.',
               SHARE: 'Inputs row 55 needs a survivor share of Social Security from 0 to 1.'}
WRONG: tuple[Any, ...] = (None, '', '30000', 'none', True, -0.01, -30_000)
NEVER = 999
Year = tuple[float, float, float, float]


def single(ages: int = 62, claim: float = 67, amount: float = 30_000, **changes: Any) -> PlanInputs:
    """Return a retired Single of this age in 2026, with prices that stand still unless ``r14`` says otherwise."""
    return h5b.changed(c1.household(2026 - ages, **{'r31': 0, 'r53': 80, 'r44': amount, **changes}), {CLAIM: claim})


def couple(ages: tuple[int, int] = (62, 60), claims: tuple[Any, Any] = (67, 70), amounts: tuple[Any, Any] = (30_000, 10_000),
           alive: int = NEVER, share: Any = 0.6, **changes: Any) -> PlanInputs:
    """Return a retired couple of these ages in 2026. The spouse lives through the primary's age ``alive``."""
    held = single(ages[0], claims[0], amounts[0], r9=ages[1], r54=alive, **{**c1.JOINT, **changes})
    return h5b.changed(held, {THEIRS: amounts[1], THEIR_CLAIM: claims[1], SHARE: share})


def years(held: PlanInputs, path: Sequence[float] | None = None) -> tuple[YearFacts, ...]:
    """Return the facts of a plan's years, on its own prices or on a path of them."""
    return facts.plan_facts(held, path).years


def first_paid(held: PlanInputs, person: int) -> int | None:
    """Return the first year with a benefit of one person."""
    return next((year.year for year in years(held) if year.benefit_by_owner[person] > 0), None)


def reference(values: Mapping[int, Any], found: Sequence[YearFacts]) -> list[Year]:
    """Return each year's two indexes and two benefits by the reference, on the prices of those years."""
    prices = [Fraction(1), *(Fraction(year.cpi) for year in found)]
    amounts = Fraction(values[AMOUNT]), Fraction(values[THEIRS])
    result = []
    for step, year in enumerate(found, 1):
        yours = social_security.price_index(prices, int(values[CLAIM]), int(values[8]), step)
        theirs = Fraction(0)
        if values[137] == 'Joint' and not year.survivor:
            theirs = social_security.price_index(prices, int(values[THEIR_CLAIM]), int(values[9]), step)
        amount = social_security.survivor_amount(Fraction(values[SHARE]), *amounts) if year.survivor else amounts[0]
        result.append((float(yours), float(theirs), float(amount * yours), float(amounts[1] * theirs)))
    return result


def off(held: PlanInputs, path: Sequence[float] | None = None) -> list[str]:
    """List each year whose benefits are not the reference's, or whose household figure is not their sum."""
    found = years(held, path)
    wrong = [f'{year.year}: {year.benefit_by_owner} for {expected}' for year, expected in zip(found, reference(held.values, found), strict=True)
             if any(abs(one - other) > 1e-12 * max(1.0, other) for one, other in zip(year.benefit_by_owner, expected[2:], strict=True))]
    return wrong + [f'{year.year}: the sum' for year in found if year.social_security != sum(year.benefit_by_owner)]


class Rule(unittest.TestCase):
    """The rule in the Python engine."""

    def test_own_claim_year_and_index(self) -> None:
        """Each person is paid from the year of their own claim age, at the prices of that year, and from then on by the highest."""
        held = couple(r14=0.02)
        self.assertEqual(f'{first_paid(held, 0)} {first_paid(held, 1)}', HAND['h12.first_years'])
        self.assertEqual(off(held), [])
        for year in years(held):
            with self.subTest(year=year.year):
                if year.age >= 67:
                    self.assertEqual(year.benefit_by_owner[0] / (30_000 * year.cpi), float(HAND['h12.own_index']))
                self.assertEqual(year.benefit_by_owner[1], 10_000 * year.cpi if year.year >= 2036 else float(HAND['h12.before_the_claim']))
        # Prices of 1, 1.2, 1 and 1.05: the peak before the claim year does not count. Then 1, 1.1 and 0.9 after a claim.
        peak = 0.2, 1 / 1.2 - 1, 0.05
        for person, held in enumerate((single(62, 64, 1, r53=65), couple((62, 62), (70, 64), (0, 1), r53=65))):
            with self.subTest(person=person):
                self.assertAlmostEqual(years(held, peak)[2].benefit_by_owner[person], float(HAND['h12.peak_before_the_claim']), delta=1e-15)
        for person, held in enumerate((single(66, 66, 1, r53=68), couple((66, 66), (70, 66), (0, 1), r53=68))):
            with self.subTest(person=person):
                self.assertAlmostEqual(years(held, (0.1, 0.9 / 1.1 - 1))[1].benefit_by_owner[person], float(HAND['h12.prices_fall']), delta=1e-15)

    def test_every_pair_of_claims(self) -> None:
        """On rising, falling and changing prices, each pair of claim ages and each year of the first death is the reference's."""
        paths = None, tuple(0.03 * (-1) ** step for step in range(12)), (-0.02,) * 12
        for claims in ((62, 62), (62, 70), (70, 62), (66, 68)):
            for alive in (NEVER, 61, 66, 69):
                held = couple((61, 63), claims, (24_000.37, 9_999.99), alive, 0.55, r14=0.0251, r53=73)
                for number, path in enumerate(paths):
                    with self.subTest(claims=claims, alive=alive, path=number):
                        self.assertEqual(off(held, path), [])

    def test_already_claimed(self) -> None:
        """A benefit in payment at the opening rises from the opening prices, for each person, from the first plan year on."""
        both = couple((68, 68), (66, 66), (1, 1), r14=0.02)
        self.assertEqual(years(single(68, 66, 1, r14=0.02))[0].benefit_by_owner, (float(HAND['h12.already_claimed']), 0))
        self.assertEqual(years(both)[0].benefit_by_owner, (float(HAND['h12.already_claimed']),) * 2)
        self.assertEqual((first_paid(both, 0), first_paid(both, 1)), (2027, 2027))
        # Prices fall in the first year: a benefit in payment stays, and one that starts then takes the lower prices.
        fallen = years(couple((68, 65), (66, 66), (1, 1), r53=69), (-0.1,))[0]
        self.assertEqual(fallen.benefit_by_owner, (1, 0.9))

    def test_survivor_share(self) -> None:
        """A survivor has the share of both amounts, once, from the primary's claim year on, and the spouse's benefit has ended."""
        found = {year.age: year for year in years(couple(claims=(62, 62), alive=65))}
        self.assertEqual((found[65].survivor, found[66].survivor), (False, True))
        self.assertEqual((found[65].benefit_by_owner, found[65].social_security), ((30_000, 10_000), 40_000))
        self.assertEqual(found[66].benefit_by_owner, (float(HAND['h12.survivor']), 0))
        self.assertEqual(found[66].social_security, float(HAND['h12.survivor']))
        for share in (0, 0.5, 1):
            with self.subTest(share=share):
                self.assertEqual(years(couple(claims=(62, 62), alive=65, share=share))[-1].social_security, share * 40_000)
        # The spouse was paid from 62 to 65 of the primary, who claims at 67: nothing in the year between, then the share.
        paid = {year.age: year.social_security for year in years(couple(claims=(67, 62), alive=65))}
        self.assertEqual([paid[age] for age in (64, 65, 66, 67)], [10_000, 10_000, 0, 24_000])
        # A spouse who had not claimed still counts, and the survivor's index is the primary's alone.
        late = {year.age: year for year in years(couple(claims=(63, 70), alive=65, r14=0.03))}
        self.assertEqual(late[66].social_security, 0.6 * 40_000 * late[66].cpi)

    def test_single_ignores_spouse(self) -> None:
        """What a spouse row holds changes nothing in a Single plan, and a couple with no benefit of the spouse is as before."""
        plain = facts.plan_facts(single(r14=0.02))
        for row, value in ((THEIRS, 50_000), (THEIRS, -1), (THEIRS, None), (THEIRS, 'x'), (THEIR_CLAIM, 62), (THEIR_CLAIM, 5), (THEIR_CLAIM, None),
                           (SHARE, 1), (SHARE, 7), (SHARE, None)):
            with self.subTest(row=row, value=value):
                self.assertEqual(facts.plan_facts(h5b.changed(single(r14=0.02), {row: value})), plain)
        self.assertEqual({year.benefit_by_owner[1] for year in plain.years}, {0})
        # With an amount of 0 the claim age of the spouse moves nothing.
        self.assertEqual(facts.plan_facts(couple(amounts=(30_000, 0), claims=(67, 62), alive=70)),
                         facts.plan_facts(couple(amounts=(30_000, 0), claims=(67, 70), alive=70)))

    def test_the_household_total_is_what_every_rule_reads(self) -> None:
        """Two equal benefits give, by hex, every result of one of twice the amount: in the base plan and in each stress of the market.

        Only Missouri asks who is paid (task cp5-h1-5). Its split of a couple's benefits is held here, so nothing else may ask.
        """
        compared = 0
        self.enterContext(patch.object(annual, 'primary_share', lambda primary, spouse: 0.5))
        market._last_priced.clear()
        self.addCleanup(market._last_priced.clear)
        for name in ('x-or-joint-o2-conv', 'x-mo-joint-o2-conv-aca', 'x-ks-joint-survivor-health', 'x-mo-joint-survivor-sales', 'ca-joint'):
            base = saved_ledger.without_earnings_test(python_baseline_model.inputs(baseline.read(name)))
            same_year = {CLAIM: 67, THEIR_CLAIM: min(70, max(62, 67 + base.values[9] - base.values[8]))}
            split, whole = (h5b.changed(base, {**same_year, AMOUNT: one, THEIRS: other}) for one, other in ((12_345.5, 12_345.5), (24_691.0, 0)))
            if first_paid(split, 0) != first_paid(split, 1):
                same_year = {CLAIM: 70, THEIR_CLAIM: 70}
                split, whole = (h5b.changed(held, same_year) for held in (split, whole))
            own = FILLED | {field for field in ledger.BY_NAME if field.startswith(('projection.benefit_received_', 'projection.benefit_timing_'))}
            with self.subTest(plan=name):
                pair = [chain.price(c1.model(held)) for held in (split, whole)]
                self.assertEqual({place for place, value in pair[0].view.values.items() if value != pair[1].view.values[place]
                                  and (place[0], place[2]) not in {(ledger.BY_NAME[field].sheet, ledger.BY_NAME[field].column) for field in own}},
                                 set())
                ages = plan_ages(split, split.values[53])
                for stress in FIXED_STRESSES:
                    tapes = tuple((0.01, 0.02, 0.03, 0.02) for _ in ages), (0.021,) * len(ages)
                    spec = PathSpec(stress.code, *tapes, split.values[53], stress.medical_floor, False)
                    one, other = (path_model(held, spec).run(tapes[0], audit=False) for held in (split, whole))
                    self.assertEqual(repr(one), repr(other))
                    compared += 1
        self.assertEqual(compared, 5 * len(FIXED_STRESSES))

    def test_every_recorded_plan_with_two_benefits(self) -> None:
        """With no earnings test each recorded couple, given a benefit of the spouse, has the reference's benefits in every year. Single plans have one."""
        couples = 0
        for population in ('households', 'added'):
            for name in chain.names(population):
                held = saved_ledger.without_earnings_test(chain.priced(population, name).model.plan_inputs)
                joint = held.values[137] == 'Joint'
                couples += joint
                with self.subTest(plan=name):
                    self.assertEqual(off(h5b.changed(held, {THEIRS: 9_000.37, THEIR_CLAIM: 65}) if joint else held), [])
        self.assertGreater(couples, 10)

    def test_refused_before_any_year(self) -> None:
        """The engine refuses an amount or a share that cannot be used with no year built, in each state that reads it."""
        for value in (-1.0, -0.01):
            with self.subTest(value=value):
                self.assertEqual(h11.refusal(h5b.changed(single(), {AMOUNT: value})), ENGINE_SAYS[AMOUNT])
                self.assertEqual(h11.refusal(h5b.changed(couple(), {AMOUNT: value})), ENGINE_SAYS[AMOUNT])
                self.assertEqual(h11.refusal(couple(amounts=(0, value))), ENGINE_SAYS[THEIRS])
        for value in (-0.01, 1.01, float('nan')):
            with self.subTest(share=value):
                self.assertEqual(h11.refusal(couple(share=value)), ENGINE_SAYS[SHARE])
        for value in (None, '30000', True):
            for row in (AMOUNT, THEIRS, SHARE):
                with self.subTest(row=row, value=value):
                    self.assertEqual(h11.refusal(h5b.changed(couple(), {row: value})), f'Inputs row {row} needs a number.')
        with self.assertRaisesRegex(ValueError, ENGINE_SAYS[THEIRS]):
            years(couple(amounts=(0, -1)), (0.02,) * 18)


# States of a couple in which the two rows move money: both live to the end, a survivor, and a benefit in payment.
STATES: Mapping[str, Mapping[int, Any]] = {
    'joint': h5b.PAIR, 'survivor': {**h5b.PAIR, 54: 70}, 'alone from the first year': {**h5b.PAIR, 54: 66}, 'no own benefit': {**h5b.PAIR, AMOUNT: 0}}


class Entries(unittest.TestCase):
    """What Plan Inputs accepts, and what an older workbook stands for."""

    def test_each_entry_is_refused_by_its_cell(self) -> None:
        """In every state of a couple a blank, a text, TRUE and an amount or age outside the limits are refused by the cell a person sees."""
        self.assertEqual((input_order.ROWS[THEIRS], input_order.ROWS[THEIR_CLAIM]), (23, 24))
        for state, pair in STATES.items():
            for value in (*WRONG, 1e12 + 1):
                with self.subTest(state=state, amount=value):
                    self.assertEqual(h5b.said({**pair, THEIRS: value}), READER)
            for value in h11.WRONG:
                with self.subTest(state=state, claim=value):
                    self.assertEqual(h5b.said({**pair, THEIR_CLAIM: value}), h11.SPOUSE_READER)
            for value in (0, 0.01, 1e12):
                self.assertEqual(h5b.entered({**pair, THEIRS: value}).values[THEIRS], value)

    def test_the_older_rows_a_survivor_reads(self) -> None:
        """The primary's amount and the share are refused as before, in every state of a couple. Zero and one are shares."""
        for state, pair in STATES.items():
            for value in (None, 'x', True, -0.01, 1.01):
                with self.subTest(state=state, value=value):
                    self.assertRegex(h5b.said({**pair, SHARE: value}), r'^Inputs!D55: ')
            for value in (None, 'x', True, -1):
                with self.subTest(state=state, amount=value):
                    self.assertRegex(h5b.said({**pair, AMOUNT: value}), r'^Inputs![BD]44: ')
            for value in (0, 0.6, 1):
                self.assertEqual(h5b.entered({**pair, SHARE: value}).values[SHARE], value)

    def test_a_single_plan_does_not_read_them(self) -> None:
        """No value of the two rows or of the share is looked at in a Single plan."""
        plain = h5b.entered(h5b.PERSON)
        self.assertEqual([plain.values[row] for row in (SHARE, THEIRS, THEIR_CLAIM)], [0, 0, 67])
        for row in (THEIRS, THEIR_CLAIM, SHARE):
            for value in (*WRONG, 5):
                with self.subTest(row=row, value=value):
                    self.assertEqual(h5b.entered({**h5b.PERSON, row: value}), plain)

    def test_a_v170_workbook_has_one_benefit(self) -> None:
        """The household amount of a v1.7.0 workbook is read as the primary's, the spouse's is 0, and the share is as entered."""
        for name, share in (('x-ks-joint-survivor-health', 0.6), ('tx-joint', 0.6)):
            with self.subTest(plan=name):
                record = baseline.read(name)
                held = saved_ledger.plan_inputs(record)
                recorded = baseline.uncell(record['scenario']['inputs']['44'])
                self.assertEqual([held.values[row] for row in (AMOUNT, THEIRS, THEIR_CLAIM, SHARE)], [recorded, 0, 67, share])
                self.assertEqual(baseline.uncell(record['scenario']['inputs']['55']), share * recorded)

    def test_a_saved_older_layout(self) -> None:
        """The active cell of a saved v1.7.0 workbook shows the survivor's dollars, and the oldest layouts have dollars as the entry."""
        def share(formula: str, entry: float, *, modern: bool = True) -> tuple[float, float]:
            """Read the row from a workbook with this formula in its active cell and a household benefit of 30,000."""
            book = Workbook()
            sheet = book.create_sheet('Inputs')
            sheet['B55'] = formula
            return scenario._survivor_share(sheet, entry, 30_000, 'Inputs!D55', modern=modern)

        self.assertEqual(share('=IF(EXACT(B137,"Single"),0,B44*CHOOSE(B4,D55,E55,F55))', 0.6), (0.6, 18_000))
        self.assertEqual(share('=IF(EXACT(B137,"Single"),0,CHOOSE(B4,D55,E55,F55))', 0.6), (0.6, 0.6))
        self.assertEqual(share('=CHOOSE(B4,D55,E55,F55)', 18_000, modern=False), (0.6, 18_000))
        for entry, modern in ((1.2, True), (-0.1, True), (30_001, False), (-1, False)):
            with self.subTest(entry=entry), self.assertRaisesRegex(ScenarioError, r'^Inputs!D55: expected a '):
                share('=B44*CHOOSE(B4,D55,E55,F55)', entry, modern=modern)

    def test_the_rows_say_whose_amount_they_hold(self) -> None:
        """The notes ask for each person's own amount, and no row says that it is not used."""
        literals = chain.now('literals')[input_order.SHEET]
        self.assertIn('your own yearly benefit', literals['G21'][''])
        self.assertIn('None: 0.', literals['G23'][''])
        # The primary's own age counts even with no benefit of their own.
        self.assertIn('In a Joint plan it still sets when a survivor’s benefit starts.', literals['G22'][''])
        unused = {row: literals.get(f'H{input_order.ROWS[row]}', {}).get('', '') for row in (THEIRS, THEIR_CLAIM, 143)}
        self.assertEqual({row for row, text in unused.items() if 'Not used yet' in text}, set())
        self.assertLessEqual({THEIRS, THEIR_CLAIM}, {entry.row for entry in input_order.STAGED if entry.used})


class Written(unittest.TestCase):
    """The ledger fields, and the reader of a saved workbook."""

    def test_the_fields_are_written(self) -> None:
        """Every plan year shows both indexes, both benefits and their sum, and the opening year none."""
        self.assertFalse(FILLED & set(ledger.STAGED))
        held = couple(alive=75, r14=0.02)
        found = chain.price(c1.model(held))
        facts_ = years(held)
        for year, expected in zip(facts_, reference(held.values, facts_), strict=True):
            with self.subTest(year=year.year):
                for field, figure in zip((*INDEXES, *GROSS), expected, strict=True):
                    self.assertAlmostEqual(found.ledger(field, year.year), figure, delta=1e-9)
                self.assertEqual(found.ledger(TOTAL, year.year), found.ledger(BENEFIT, year.year))
        self.assertEqual([found.ledger(field, found.opening) for field in (*INDEXES, *GROSS, TOTAL)], [0] * 5)

    def test_a_saved_plan_with_two_benefits_is_read(self) -> None:
        """The reader of a saved workbook accepts each year of both benefits, a survivor's too, and refuses another figure."""
        held = couple((68, 60), (66, 62), alive=73, r14=0.02)
        found = chain.price(c1.model(held))
        computed = facts.entry_rows(held)
        # The spouse claims in 2028 and dies after 2031, when the primary is 73. The survivor is paid 60% of 40,000, on the primary's index.
        both, alone = (sum(amount * found.ledger(index, year) for amount, index in zip(paid, INDEXES, strict=True))
                       for year, paid in ((2031, (30_000, 10_000)), (2032, (24_000, 0))))
        self.assertAlmostEqual(found.ledger(BENEFIT, 2031), both, 6)
        self.assertAlmostEqual(found.ledger(BENEFIT, 2032), alone, 6)
        sheets = {sheet: {column for name, _, column in found.view.values if name == sheet}
                  for sheet in ('Projection', 'Cash_Flow', 'Healthcare', 'Roth_Access', 'Checks')}

        def check(year: int, changes: Mapping[str, float]) -> None:
            """Work the first cells of one saved year out again, with some cells of its projection replaced."""
            row = ledger.FIRST_ROW + year - found.opening
            cells = [{column: found.view.values[sheet, row, column] for column in columns} for sheet, columns in sheets.items()]
            cells[0] |= changes
            lookback = {column: found.view.values['Projection', row - 2, column] for column in ('AK', 'AG')} if year > found.opening + 2 else None
            scenario._validate_year(row, *cells, held.values, held.one_offs, held.conventions.real_wage_growth, lookback_projection=lookback,
                                    computed=computed[year - found.opening - 1])

        for year in c1.years(found):
            with self.subTest(year=year):
                check(year, {})
                with self.assertRaisesRegex(ScenarioError, r'saved calculation differs'):
                    check(year, {'N': found.ledger(BENEFIT, year) + 1})


# What the report says of a plan retired at 65 that opens at 62 and ends at 90: the changes, the line of page 1 and that of the timing.
# After a first death a benefit already in payment can stop until the primary's own claim age, or for good. Wages can withhold all
# of a benefit claimed before 67 in a later year (cp5-h1-4), with both people alive or before a death that ends it.
FROM = 'Social Security is included from age {} in this projection.'
RESTARTS = 'Social Security is included from age {}, stops after the first death and starts again at age {}.'
STOPS = 'Social Security is included from age {}, stops after the first death and is not paid again.'
WAITS = 'Cash income and accessible savings must cover retirement costs until Social Security starts at age {}.'
WORKS = 'Social Security is included from age {}. Wages withhold all of it in years before age {}.'
WORKS_ON = 'Social Security is included from age {}. Wages withhold all of it in some other years.'
WORKS_FIRST = 'Social Security is included from age {}. Wages withhold all of it in earlier years.'
WORKS_ALWAYS = 'Wages withhold all Social Security in this projection.'
BOTH = 'Social Security is included from age {}. A death and wages leave years before age {} without it.'
BOTH_ON = 'Social Security is included from age {}. A death and wages leave some other years without it.'
INCLUDED = 'Social Security is included from the first projected retirement year.'
NEVER_PAID = 'No Social Security benefit is paid by the selected end age.'
AGAIN = 'Social Security stops after the first death. Cash income and accessible savings must cover costs until it starts again at age {}.'
NO_MORE = ('Social Security stops after the first death and is not paid again in this plan. '
           'Cash income and accessible savings must cover costs.')
# Pay that rises by half each year withholds part of a benefit at the primary's 64 and all of it in the next two years.
RISING: Mapping[str, Any] = {'r12': 36_000, 'r13': 0.5, 'r32': 0, 'month': 12, 'retires': 68}
SHARED: Mapping[str, Any] = {**RISING, 'r11': 2, 'r126': 0.5, 'claims': (70, 62), 'alive': 66}
SAID: tuple[tuple[Mapping[str, Any], str, str], ...] = (
    ({'joint': False}, FROM.format(67), WAITS.format(67)),
    ({'joint': False, 'claims': (64, 70)}, FROM.format(64), INCLUDED),
    ({'joint': False, 'amounts': (0, 5_000)}, '', 'No Social Security benefit is entered.'),
    ({'joint': False, 'last': 66}, '', NEVER_PAID),
    ({'amounts': (30_000, 0)}, FROM.format(67), WAITS.format(67)),
    ({'amounts': (0, 0)}, '', 'No Social Security benefit is entered for the couple.'),
    # The spouse is two years younger, so 70 is reached when the primary is 72, and 62 when the primary is 64.
    ({}, FROM.format(67), WAITS.format(67) + ' You claim at 67 and your spouse at 70.'),
    ({'claims': (70, 62)}, FROM.format(64), INCLUDED + ' You claim at 70 and your spouse at 62.'),
    ({'amounts': (0, 10_000)}, FROM.format(72), WAITS.format(72) + ' Your spouse claims at 70.'),
    ({'amounts': (0, 10_000), 'last': 71}, '', NEVER_PAID + ' Your spouse claims at 70.'),
    # The spouse dies before 70, so no claim is named, and the survivor's share starts with the primary's claim.
    ({'amounts': (0, 10_000), 'alive': 66}, FROM.format(67), WAITS.format(67)),
    ({'alive': 71}, FROM.format(67), WAITS.format(67)),
    ({'alive': 72}, FROM.format(67), WAITS.format(67) + ' You claim at 67 and your spouse at 70.'),
    # The spouse is paid from the primary's 64 and dies, before retirement or after it. The primary claims at 70.
    ({'claims': (70, 62), 'alive': 64}, RESTARTS.format(64, 70), AGAIN.format(70) + ' You claim at 70 and your spouse at 62.'),
    ({'claims': (70, 62), 'alive': 66}, RESTARTS.format(64, 70), AGAIN.format(70) + ' You claim at 70 and your spouse at 62.'),
    ({'claims': (70, 62), 'amounts': (0, 10_000), 'alive': 66}, RESTARTS.format(64, 70), AGAIN.format(70) + ' Your spouse claims at 62.'),
    ({'claims': (70, 62), 'alive': 69}, FROM.format(64), INCLUDED + ' You claim at 70 and your spouse at 62.'),
    ({'claims': (70, 62), 'alive': 66, 'retires': 70}, RESTARTS.format(64, 70), INCLUDED + ' You claim at 70 and your spouse at 62.'),
    ({'claims': (70, 62), 'alive': 66, 'retires': 69}, RESTARTS.format(64, 70), AGAIN.format(70) + ' You claim at 70 and your spouse at 62.'),
    # The plan ends before the primary claims, or the survivor's share is 0.
    ({'claims': (70, 62), 'alive': 66, 'last': 69}, STOPS.format(64), NO_MORE + ' You claim at 70 and your spouse at 62.'),
    ({'claims': (70, 62), 'alive': 66, 'last': 70}, RESTARTS.format(64, 70), AGAIN.format(70) + ' You claim at 70 and your spouse at 62.'),
    ({'alive': 75, 'share': 0}, STOPS.format(67), NO_MORE + ' You claim at 67 and your spouse at 70.'),
    ({'alive': 66, 'share': 0}, '', NEVER_PAID),
    # Wages alone, for one person and for two, and a plan that ends in the years they withhold.
    ({**RISING, 'joint': False, 'claims': (64, 70)}, WORKS.format(64, 67), INCLUDED),
    ({**RISING, 'claims': (64, 70)}, WORKS.format(64, 67), INCLUDED + ' You claim at 64 and your spouse at 70.'),
    ({**RISING, 'joint': False, 'claims': (64, 70), 'last': 66}, WORKS_ON.format(64), 'The plan ends before a full retirement year.'),
    # A benefit that wages withhold from the first year is included from the first year that pays some of it.
    ({**RISING, 'joint': False, 'claims': (64, 70), 'r12': 200_000}, WORKS_FIRST.format(67), INCLUDED),
    ({'joint': False, 'claims': (62, 70), 'r12': 200_000, 'r13': 0, 'r32': 0, 'retires': 67}, WORKS_FIRST.format(67), INCLUDED),
    # The plan ends before any of it is paid. The spouse's claim is still said.
    ({'joint': False, 'claims': (62, 70), 'r12': 200_000, 'r13': 0, 'r32': 0, 'retires': 67, 'last': 66}, WORKS_ALWAYS, NEVER_PAID),
    ({'claims': (62, 70), 'r12': 200_000, 'r13': 0, 'r32': 0, 'retires': 67, 'last': 66}, WORKS_ALWAYS,
     NEVER_PAID + ' You claim at 62 and your spouse at 70.'),
    # Wages withhold a later year, and a death ends the benefit after it.
    (SHARED, BOTH.format(64, 70), AGAIN.format(70) + ' You claim at 70 and your spouse at 62.'),
    ({**SHARED, 'last': 69}, BOTH_ON.format(64), NO_MORE + ' You claim at 70 and your spouse at 62.'),
    # Wages withhold the first year, and a death ends the benefit after it is paid.
    ({**SHARED, 'r12': 2_000_000, 'r13': -0.7}, BOTH.format(65, 70), AGAIN.format(70) + ' You claim at 70 and your spouse at 62.'),
    ({**SHARED, 'r12': 2_000_000, 'r13': -0.7, 'last': 69}, BOTH_ON.format(65), NO_MORE + ' You claim at 70 and your spouse at 62.'),
    # The spouse is paid on, so a death alone ends the benefit although the primary has wages.
    ({**SHARED, 'r126': 1}, RESTARTS.format(64, 70), AGAIN.format(70) + ' You claim at 70 and your spouse at 62.'),
)


def told(joint: bool = True, last: int = 90, retires: int = 65, month: int | None = None, **changes: Any) -> PlanInputs:
    """Return a plan of ``SAID``. ``month`` is the birth month of each person."""
    held = h5b.changed(couple(r10=retires, r53=last, **changes), {150: month, 151: month})
    return held if joint else h5b.changed(held, {137: 'Single', 11: 1})


class Shown(unittest.TestCase):
    """What the workbook shows of the two benefits."""

    def test_the_ages_said_are_those_paid(self) -> None:
        """Each age in the lines of the report is the first paid age or the first after the last unpaid year, on the engine's own years."""
        for changes, page, timing in SAID:
            with self.subTest(changes=changes):
                paid = {year.age: year.social_security > 0 for year in years(told(**changes))}
                first = next((age for age, own in paid.items() if own), None)
                lasting = max((age for age, own in paid.items() if not own), default=min(paid) - 1) + 1
                self.assertEqual([int(age) for age in re.findall(r'age ([0-9]+)', page)],
                                 [] if first is None else [first] if first == lasting or lasting > max(paid) else [first, lasting])
                self.assertEqual([int(age) for age in re.findall(r'at age ([0-9]+)', timing)],
                                 [] if first is None or lasting > max(paid) or lasting <= changes.get('retires', 65) else [lasting])

    def test_the_longest_lines_have_room(self) -> None:
        """The sentence of page 1 fits one line of the sheet, and the timing fits two."""
        self.assertLessEqual(max(len(page) for _, page, _ in SAID), 100)
        self.assertLessEqual(max(len(timing) for _, _, timing in SAID), 190)

    def test_the_active_cell_is_the_share(self) -> None:
        """The active cell of row 55 holds the share as a percentage, so no cell holds one household amount."""
        build = chain.now('formulas')['Inputs']
        self.assertEqual(build['B55'][''], 'IF(EXACT(B137,"Single"),0,CHOOSE(B4,D55,E55,F55))')
        self.assertEqual(chain.now('literals')['Inputs']['C55'][''], '"%"')

    def test_the_input_record_names_both(self) -> None:
        """The printed record of the entries has the amount and claim age of each person."""
        summary = {part: chain.now(part)['Summary'] for part in ('formulas', 'literals')}
        labels = {own['']: cell for cell, own in summary['literals'].items()}
        self.assertIn('"Your Social Security claim age"', labels)
        self.assertIn('"Your annual Social Security"', summary['formulas']['B145'][''])
        self.assertIn('Spouse’s Social Security', summary['formulas']['B181'][''])
        for row in (THEIRS, THEIR_CLAIM):
            self.assertIn(f'Inputs!B{row}', summary['formulas']['E181'][''])


def cases() -> dict[str, PlanInputs]:
    """Return the plans both engines price: each worked case, each order of the claims, survivors, falling prices and recorded plans."""
    recorded = {name: python_baseline_model.inputs(baseline.read(name)) for name in ('x-or-joint-o2-conv', 'x-ks-joint-survivor-health', 'texas-example')}
    return {
        'h12-own-years': couple(r14=0.02), 'h12-spouse-first': couple((61, 63), (70, 62), (24_000.37, 9_999.99), r14=0.0251),
        'h12-in-payment': couple((68, 68), (66, 66), r14=0.02), 'h12-prices-fall': couple((66, 65), (66, 66), r14=-0.03),
        'h12-survivor': couple(alive=75, r14=0.0196), 'h12-survivor-before-claim': couple(claims=(70, 62), alive=65, r14=0.03),
        'h12-alone-first-year': couple((68, 68), (66, 66), alive=68, share=0.55), 'h12-spouse-only': couple(amounts=(0, 18_000.01), alive=74),
        'h12-share-0': couple(alive=70, share=0), 'h12-share-1': couple(alive=70, share=1, r14=0.02),
        'h12-single': h5b.changed(single(r14=0.02), {THEIRS: 50_000, THEIR_CLAIM: 62, SHARE: 1}),
        **{name: held if held.values[137] == 'Single' else h5b.changed(held, {THEIRS: 9_000.37, THEIR_CLAIM: 65}) for name, held in recorded.items()},
    }


def probes() -> list[reader.Probe]:
    """Return the entries the workbook must refuse on the example as a couple, and those it must take."""
    joint = {'D137': 'Joint', 'D54': 90, 'D149': 1}
    found = [reader.plan(f'amount-{value}', {**joint, f'D{THEIRS}': value}, READER, ASK) for value in (None, 'none', '30000', -0.01, 1e12 + 1)]
    found += [reader.plan(f'late-{value}', {**joint, 'D54': 60, f'D{THEIRS}': value}, READER, ASK) for value in (None, -1)]
    found += [reader.plan('both', {**joint, f'D{THEIRS}': 9_000.37, f'D{THEIR_CLAIM}': 62}, reader.VALID, reader.VALID),
              reader.plan('single', {f'D{THEIRS}': -1, f'D{THEIR_CLAIM}': 5}, reader.VALID, reader.VALID)]
    return found


class InCalc(written_rows.LedgerInCalc):
    """The rule in the VBA engine and its sheet reader, and the formulas of the report, in LibreOffice."""

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every ledger value of each case is Python's by hex, with the unused rows filled in and the five new fields written."""
        numbers = {written_rows.NAMES.index(field) + 1: field for field in FILLED}
        for name, held in cases().items():
            joint = {row: value for row, value in c1.JOINT_ENTRIES.items() if row not in (THEIRS, THEIR_CLAIM)} if held.values[137] == 'Joint' else {}
            with self.subTest(name=name):
                found = self.compare(name, h5b.changed(held, {**c1.STAGED_ENTRIES, **joint}), (None,))
                self.assertEqual({field for number, field in numbers.items() if number not in {key[3] for key in found}}, set())

    def test_the_engine_refuses_what_python_refuses(self) -> None:
        """VBA stops on an amount or a share that cannot be used in Python's words, and writes no ledger."""
        right = couple(alive=70)
        base = opening.run_household('h12-refused', right)
        for row, value in ((AMOUNT, -1.0), (THEIRS, -1.0), (SHARE, 1.01), (SHARE, -0.01)):
            with self.subTest(row=row, value=value):
                opening.write_supplied(self.folder, replace(base, inputs=h5b.changed(right, {row: value})), (None,))
                fixture.write_manifest(self.folder, fixture.Manifest(
                    'ledger', fields_digest(LEDGER_FIELDS), {'households': 1, 'years': len(base.opened)}))
                for answer in ('actual_ledger.txt', 'answered.txt'):
                    (self.folder / answer).unlink(missing_ok=True)
                result = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run', {parity.FOLDER_VARIABLE: str(self.folder)},
                                          done=self.folder / 'done.txt', started=self.folder / 'started.txt', limit=600)
                self.assertEqual(result.status, 'failed', result)
                self.assertIn(ENGINE_SAYS[row], result.detail)
                self.assertFalse((self.folder / 'actual_ledger.txt').exists())

    def test_the_workbook_refuses_and_keeps_the_last_result(self) -> None:
        """The checks of the workbook refuse each entry of a couple by its row, and nothing is written over the last result."""
        live.exercise(engine_candidate_workbook.candidate(), self.folder.parent / 'refused', cases=probes())

    def test_the_formulas_agree_with_python(self) -> None:
        """The two lines of the report say when the first benefit is paid and who claims when, on the engine's own years."""
        assert parity.SOFFICE is not None
        build, book = chain.now('formulas'), Workbook()
        for number, (changes, *_) in enumerate(SAID):
            held = told(**changes)
            entered, paid, sheet = (book.create_sheet(f'{name}{number}') for name in ('Entries', 'Paid', 'Said'))
            retired = [year.age for year in years(held) if year.age >= held.values[10]]
            for row in (8, 9, 10, AMOUNT, CLAIM, 53, 54, THEIRS, THEIR_CLAIM, 137):
                entered[f'B{row}'] = held.values[row]
            if held.values[137] == 'Single':
                for row in (9, 54, THEIRS, THEIR_CLAIM):
                    entered[f'B{row}'] = '=NA()'  # A Single plan evaluates no cell of a spouse.
            paid['C5'], paid['N5'], paid['CY5'] = held.values[8], 0, 0
            for row, own in enumerate(facts.entry_rows(held), 6):
                for column in ('C', 'N', 'CY'):
                    paid[f'{column}{row}'] = own['Projection', column]
            for page_, cell in (*(('Report_Data', f'Q{row}') for row in range(7, 11)), ('Summary', 'B36'), ('Summary', 'B58')):
                formula = build[page_][cell]['']
                for old, new in (('Inputs!', f'Entries{number}!'), ('Projection!', f'Paid{number}!'), ('Engine_BaseStatus', '"current"'),
                                 ('Report_Data!$Q$2', '1'), ('Report_Data!$Q$4', '1' if retired else '0'),
                                 *((f'Report_Data!$Q${row}', f'Q{row}') for row in range(7, 11)), ('Q2>0', 'TRUE()'), ('Engine_LastAge', f'Entries{number}!$B$53'),
                                 ('Engine_FirstAge', f'Entries{number}!$B$8')):
                    formula = formula.replace(old, new)
                sheet[cell] = f'={formula}'
        source, target = self.folder.parent / 'timing.xlsx', self.folder.parent / 'calculated-timing'
        book.save(source)
        target.mkdir()
        found = load_workbook(recalculate(source, target, self.folder.parent / 'timing-profile', parity.SOFFICE, 120), data_only=True)
        for number, (changes, page, timing) in enumerate(SAID):
            with self.subTest(changes=changes):
                self.assertEqual([found[f'Said{number}'][cell].value or '' for cell in ('B36', 'B58')], [page, timing])


class Movement(chain.ChainTests):
    """What the unit moves: no figure of a recorded plan, as none has a benefit of the spouse. It fills five fields."""

    TASK = 'cp5-h1-2'
    FACTS = frozenset(('benefit_by_owner',))
    FILLED = FILLED
    # The survivor's row of the Joint readings holds the share, not dollars. Its digest moves with it.
    INPUTS = dict.fromkeys(('2', '2 on detailed healthcare', '3'), ('inputs.values.55',))
    EDITS: Mapping[str, Mapping[str, tuple[str, ...]]] = {
        'formulas': {
            # One checked amount less: no entry is worked out from two others any more, and the checks after it move up a row.
            'Engine_State': ('B11', *(f'B{row}' for row in range(64, 100)), *(f'M{row}' for row in range(763, 799)), 'N43'),
            'Inputs': ('B55', 'B71'), 'Report_Data': ('Q7', 'Q8'), 'Summary': ('B181', 'B36', 'B58', 'E181')},
        'literals': {
            'Engine_State': tuple(f'A{row}' for row in range(64, 100)),
            'Inputs': ('A44', 'C55', 'G146', 'G44', 'G45', 'G55'),
            'Plan Inputs': ('A21', 'C123', 'G123', 'G21', 'G22', 'G23', 'H23', 'H24'),
            'Projection': ('CG3', 'CQ3', 'CR3', 'CS3', 'CT3', 'CY3'), 'Report_Data': ('P7', 'P8'), 'Summary': ('B145', 'B146')},
        'looks': {'Projection': ('sheetData',), 'Report_Data': ('conditionalFormatting', 'sheetData'), 'Summary': ('sheetData',)},
        'names': {'names': ('Engine_InputErrors',)},
        'modules': {
            'EngineFactFields': ('(end)',),
            'EngineFacts': ('(declarations)', '(order)', 'BenefitCells', 'BenefitIndex', 'Calendar', 'CheckBenefits', 'CheckedClaimAge', 'ClaimAge', 'YearCells', 'YearFacts'),
            'EngineLedger': ('EngineLedger_PathInputs', 'PostedAmounts'),
            'EngineLedgerFields': ('EngineLedgerFields_BlankStaged',),
            'EnginePlan': ('IsMoneyRow',),
            'EngineSheetRead': ('ReadPlanEntries',),
            # The pure functions join the engine whole. This unit runs Gross and SurvivorGross. The others wait for cp5-h1-3 to cp5-h1-5.
            'EngineSocialSecurity': ('(declarations)', '(end)', '(order)', *(f'EngineSocialSecurity_{name}' for name in (
                'ClaimAmount', 'ClaimNumerator', 'FullRetirementMonths', 'Gross', 'MonthlyExempt', 'Received', 'SurvivorGross', 'Tested',
                'Withheld')), 'ExcessEarnings', 'Fault', 'SmallerOf')}}
    UNUSED = tuple(name for name in h45.Movement.UNUSED if name not in ('spouse_benefit_amount', 'spouse_claim_age'))

    def test_chain_is_the_engine_now(self) -> None:
        """(a, b) The base and every unit's moves are, by hex, what this tree gives in every population."""
        self.hold_the_engine()

    def test_only_the_named_plans_move(self) -> None:
        """(c) No plan moves. Exactly this fact and these fields do."""
        self.hold_the_named_plans()

    def test_unused_inputs_change_no_figure(self) -> None:
        """(f) An input or law block no rule uses yet gives the same figures blank and with a value."""
        self.hold_the_unused_inputs()

    def test_only_the_named_edits(self) -> None:
        """(g) The cells and VBA procedures that change are those typed here."""
        self.hold_the_named_edits()

    def test_the_new_fields_are_the_reference(self) -> None:
        """In every year of every recorded plan each index and each benefit is the reference's. Their sum is the cash and what wages withhold."""
        compared = 0
        for population in ('households', 'added'):
            for name in chain.names(population):
                found = chain.priced(population, name)
                held = found.model.plan_inputs
                own = years(held)
                with self.subTest(plan=name):
                    for year, expected in zip(own, reference(held.values, own), strict=True):
                        for field, figure in zip((*INDEXES, *GROSS), expected, strict=True):
                            compared += 1
                            self.assertLessEqual(abs(found.ledger(field, year.year) - figure), 1e-12 * max(1.0, figure), (field, year.year))
                        paid = found.ledger(BENEFIT, year.year) + found.ledger('projection.benefit_withheld_total', year.year)
                        self.assertEqual(found.ledger(TOTAL, year.year), paid)
        self.assertGreater(compared, 8_000)

    def test_the_example_keeps_every_result(self) -> None:
        """No scenario of the example moves, in its base plan or in its market trials: only the new fields are filled."""
        for name, entry in self._moved()['readings'].items():
            with self.subTest(reading=name):
                self.assertEqual(entry['status'], 'words')
                share = {'inputs.values.55', 'inputs.digest.text'} if name in self.INPUTS else set()
                self.assertEqual({field.removeprefix('view.') for field in entry['fields']} - FILLED, share)
        self.assertEqual({population: list(self._moved().get(population, {})) for population in ('tapes', 'price_paths')},
                         {'tapes': [], 'price_paths': []})


if __name__ == '__main__':
    unittest.main()
