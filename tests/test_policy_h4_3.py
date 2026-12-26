"""Task cp5-h4-3: one yearly limit on what a person and an employer put in, and Missouri's own amounts for each spouse.

The rule, for one person and year: the person's own 401(k) saving and the employer's money together stay within 75,000 in 2027,
or within pay if that is less. A catch-up takes none of that room. What the employer is asked to add beyond it is shown as not
made: it is never pay, cash or income. The limit follows prices as the other limits do, in whole steps of 1,000, and never
falls. Two earners split the entry as they split pay. One earner, or a survivor, has all of it.

On a joint Missouri return each spouse's income starts from their own pay, less their own saving and, for the owner of the
health savings account, what is saved there. Before, both were split by the share of pay.

``Rule`` holds that in the Python engine against ``reference/contributions.py`` and the hand figures of
``reference/worked_cases.json``. ``Table`` holds the figures on ``Tax_Tables`` and what is refused, ``Written`` the three ledger
fields the unit fills, ``SavedPlan`` the reader of a saved workbook, ``InCalc`` the VBA engine and ``Movement`` what the unit moves.
"""
from __future__ import annotations

import itertools
import re
import unittest
from collections.abc import Mapping
from fractions import Fraction
from typing import Any
from unittest import mock

import engine_candidate_workbook
import law_sources
import policy_moves as chain
import python_baseline as baseline
import python_baseline_model
import reader_refusal_census_cases as reader
import reader_refusal_census_live as live
import test_policy_c1 as c1
import test_policy_h4_1 as h41
import test_policy_h5b as h5b
import test_written_rows as written_rows
import workbook_guide
from contribution_policy import published_limits
from policy_reference import LAW, contributions
from risk_engine import annual, facts, ledger, missouri_shared_quote, missouri_tax
from risk_engine.plan_inputs import PlanInputs
from risk_engine.scenario import ScenarioError

MATCH, HSA, HSA_OWNER = 33, 34, 121
MADE = 'projection.employer_match'
UNMADE = ('projection.employer_unmade_primary', 'projection.employer_unmade_spouse')
LIMIT = 'year_policy.annual_additions_limit'
FILLED = frozenset((*UNMADE, LIMIT))
FIGURE, STEP = 'C416', 'B422'
STATE_TAX, STATE_TAXABLE, STATE_AGI = 'projection.state_income_tax', 'projection.state_taxable_income', 'projection.state_adjusted_gross_income'

# The split between two owners can leave dust such as 3.6e-12: an amount not made counts from half a cent on.
HALF_CENT = 0.005
# Two people of 40 with pay and saving of 20,000, inflation of 2.5% and a share of 0.35: no room for an employer.
NO_ROOM = (40, 40, 20_000, 20_000, 0.025, 0.35)
# The figures of a year that money paid as cash would change.
CASH = (h41.TAX, *(f'projection.{name}' for name in ('gross_wages', 'deferrals_401k', 'federal_agi', 'current_year_tax', 'payroll_tax',
                                                     'taxable_withdrawal', 'taxable_savings_deposited', 'taxable_balance')))


def words(held: PlanInputs, year: int = 2027, person: int = 0) -> str:
    """Write a year of the only person with an employer as the hand figures do: made, not made."""
    found = h41.plan(held)
    assert found.ledger(UNMADE[1 - person], year) == 0
    return f'{found.ledger(MADE, year):g} {found.ledger(UNMADE[person], year):g}'


def unmade(held: PlanInputs, year: int = 2027) -> tuple[float, ...]:
    """Return what the employer may not add for each person in a year."""
    found = h41.plan(held)
    return tuple(round(found.ledger(field, year), 6) for field in UNMADE)


def reference(values: Mapping[int, Any], found: Any, year: int) -> dict[str, float]:
    """Return a year's employer money and its limit by the independent reference, from the entries alone."""
    step = year - found.opening
    ages = int(values[8]) + step, int(values[9]) + step
    alone = values[137] == 'Single' or ages[0] > values[54]
    works = int(ages[0] < values[10])
    prices = (1 + Fraction(values[h41.INFLATION])) ** step * works
    wages = Fraction(values[h41.SALARY]) * (1 + Fraction(values[h41.GROWTH])) ** step * works
    now = h41.limits(values, found.opening, year)
    split = [contributions.owner_split(total, Fraction(values[h41.SHARE]), not alone and values[h41.EARNERS] == 2)
             for total in (wages, Fraction(values[h41.REQUEST]) * prices, Fraction(values[MATCH]) * prices)]
    parts = []
    for age, (prior, _), pay, asked, employer in zip(ages, h41.prior_wages(values, found.opening, year), *split, strict=True):
        saved, _ = contributions.deferral(LAW, now, age, pay, asked, prior)
        parts.append(contributions.match(now, pay, saved, employer))
    return {MADE: float(sum(made for made, _ in parts)), **dict(zip(UNMADE, (float(short) for _, short in parts), strict=True)),
            LIMIT: float(now.additions)}


def off(held: PlanInputs, found: chain.Priced) -> dict[tuple[int, str], tuple[Any, float]]:
    """Name each figure of a plan that is not the reference's."""
    return {(year, field): (found.ledger(field, year), figure) for year in c1.years(found)
            for field, figure in reference(held.values, found, year).items()
            if abs(found.ledger(field, year) - figure) > 1e-9 * max(1, abs(figure))}


def missouri(share: float, request: float, hsa: float, owner: int, **changes: Any) -> PlanInputs:
    """Return a working couple of 40 in Missouri with pay of 200,000 and no other income in 2027."""
    return h41.couple(40, 40, 200_000, request, share=share, **{'r136': 'MO', 'r26': 0, 'r34': hsa, 'r121': owner, **changes})


def own_amounts(held: PlanInputs) -> tuple[float, float]:
    """Return the pay less own savings of each spouse in 2027. The primary's is read from what the engine hands to the return."""
    year, build = facts.plan_facts(held).years[0], annual.SharedHousehold
    with mock.patch.object(annual, 'SharedHousehold', side_effect=build) as handed:
        h41.plan(held)
    given = build(**handed.call_args_list[0].kwargs)
    primary = given.primary_wages - given.primary_deferral - given.primary_hsa
    return primary, year.wages - year.deferral - year.hsa_contribution - primary


def missouri_tax_of(found: chain.Priced, own: tuple[float, float]) -> float:
    """Return the tax of 2027 on two such incomes: the return's taxable income in whole percents of them, each on the chart."""
    kept = tuple(min(max(0.0, amount), sum(own)) for amount in own)
    parts = missouri_tax._state_taxable_income(kept, found.ledger(STATE_TAXABLE, 2027))
    return sum(missouri_shared_quote.chart_tax(amount, 1.0) for amount in parts)


class Rule(unittest.TestCase):
    """What an employer adds, and each spouse's Missouri income, in the Python engine."""

    def test_match_room(self) -> None:
        """The employer adds what the limit, or pay if less, leaves beside the person's own saving."""
        for label, salary, own, asked in (('ordinary', 200_000, 25_500, 60_000), ('wages_40000', 40_000, 25_500, 60_000), ('no_wages', 0, 0, 5_000)):
            with self.subTest(case=label):
                self.assertEqual(words(h41.earner(36, salary, own, r33=asked)), h41.HAND[f'h43.match.{label}'])
        # At the limit all of it is made, and a dollar more is not.
        self.assertEqual([words(h41.earner(36, 200_000, 25_500, r33=asked)) for asked in (49_500, 49_501)], ['49500 0', '49500 1'])
        # Without own saving the whole limit is the employer's. A request above the limit on own saving leaves the same room.
        self.assertEqual(words(h41.earner(36, 200_000, 0, r33=80_000)), '75000 5000')
        self.assertEqual(words(h41.earner(36, 200_000, 40_000, r33=60_000)), h41.HAND['h43.match.ordinary'])
        # Pay that is all saved leaves nothing.
        self.assertEqual(words(h41.earner(36, 20_000, 25_000, r33=5_000)), '0 5000')
        # The person of 62 in Missouri who saves 30,000 and whose employer is asked for 70,000.
        self.assertEqual(words(h41.earner(62, 90_000, 30_000, r33=70_000)), h41.HAND['cx6.match'])

    def test_match_of_two_earners(self) -> None:
        """Each person has a limit of their own on their own share. One earner, and a survivor, has all of it."""
        self.assertEqual(unmade(h41.couple(40, 40, 300_000, 51_000, r33=120_000)), (10_500, 10_500))
        self.assertEqual(unmade(h41.couple(40, 40, 200_000, 0, share=0.875, r33=100_000)), (12_500, 0))
        self.assertEqual(unmade(h41.couple(40, 40, 200_000, 0, share=0.9, r33=100_000, r32=30_000)), (40_500, 0))
        self.assertEqual(unmade(h41.couple(40, 40, 200_000, 0, share=0, r33=100_000)), (0, 25_000))
        self.assertEqual(unmade(h41.couple(40, 40, 200_000, 0, share=1, r33=100_000)), (25_000, 0))
        self.assertEqual(unmade(h41.couple(40, 40, 200_000, 0, r11=1, r33=100_000)), (25_000, 0))
        held = h41.couple(40, 40, 200_000, 0, share=0.25, r33=100_000, r54=41)
        self.assertEqual([unmade(held, year) for year in (2028, 2029)], [(0, 0), (25_000, 0)])

    def test_match_is_never_below_zero(self) -> None:
        """Two earners who save all their pay leave no room. The last bits of the split make no negative match."""
        found = h41.plan(h41.couple(*NO_ROOM, r33=50_000))
        self.assertEqual({found.ledger(MADE, year) for year in c1.years(found)}, {0})
        self.assertGreater(min(unmade(h41.couple(*NO_ROOM, r33=50_000))), 0)

    def test_catch_up_outside_room(self) -> None:
        """Saving above the limit on deferrals is a catch-up and leaves the employer's room as it is."""
        self.assertEqual(words(h41.earner(55, 200_000, 34_000, r33=60_000)), h41.HAND['h43.match.catch_up_outside'])
        self.assertEqual(words(h41.earner(61, 200_000, 37_250, r33=60_000)), h41.HAND['h43.match.catch_up_outside'])
        # Pay limits both: 40,000 less the 25,500 that is no catch-up.
        self.assertEqual(words(h41.earner(55, 40_000, 34_000, r33=60_000)), h41.HAND['h43.match.wages_40000'])

    def test_index_steps(self) -> None:
        """The limit rises with prices in whole steps of 1,000 and never falls."""
        held = h41.earner(36, 200_000, 25_500, r33=60_000)
        for growth in ('1.02', '1.0196', '1.025', '1.1'):
            with self.subTest(growth=growth):
                expected = float(h41.HAND[f'h41.limits_at_{growth}'].split()[3])
                years = facts.plan_facts(held, (0.0, float(growth) - 1, 0.0, 0.0)).years
                self.assertEqual([year.contribution_limits.annual_additions for year in years], [75_000, *[expected] * 3])
        fallen = facts.plan_facts(held, (0.0, 0.1, 0.9 / 1.1 - 1, 0.0)).years
        self.assertEqual(fallen[-1].contribution_limits.annual_additions, float(h41.HAND['h41.no_limit_falls'].split()[3]))

    def test_unmade_is_not_cash(self) -> None:
        """An entry above the room gives the very plan of one at the room: what is not made is no pay, tax, cash or balance."""
        cases = {'saves': (h41.earner(36, 200_000, 25_500, r33=60_000), 49_500),
                 'sells': (h41.earner(36, 98_325, 25_500, r33=60_000, r36=95_000, r25=400_000, r51=100_000), 49_500),
                 'both': (h41.couple(40, 40, 300_000, 51_000, r33=120_000), 99_000)}
        for name, (held, room) in cases.items():
            with self.subTest(case=name):
                over, at = h41.plan(held), h41.plan(h5b.changed(held, {MATCH: room}))
                self.assertEqual({place for place, value in over.view.values.items() if value != at.view.values[place]},
                                 {('Projection', year - 2021, ledger.BY_NAME[field].column) for year in c1.years(over)
                                  for field in UNMADE[:1 + (name == 'both')]})
                # What is made goes to the account alone: every other figure of the first year is that of a plan without it.
                none = h41.plan(h5b.changed(held, {MATCH: 0}))
                self.assertEqual(*([found.ledger(field, 2027) for field in CASH] for found in (none, over)))
                kept = [found.ledger('projection.traditional_balance', 2027) for found in (over, none)]
                self.assertAlmostEqual(kept[0] - kept[1], room * (1 + facts.plan_facts(held).years[0].baseline[1]), places=2)

    def test_no_cap_is_bit_for_bit(self) -> None:
        """Where the limit does not bind the employer adds the entry in the year's prices, by hex."""
        for name in ('texas-example', 'mo-joint', 'x-fl-joint-sepp-spouse-owner', 'x-ks-joint-save-cobra-sell', 'audit-claim-employed62'):
            held = python_baseline_model.inputs(baseline.read(name))
            with self.subTest(plan=name):
                now, free = h41.plan(held), h41.plan(h41.with_sources(held, {FIGURE: h41.NO_LIMIT}))
                self.assertEqual(now.figures, free.figures)
                self.assertEqual({now.ledger(field, year) for field in UNMADE for year in c1.years(now)}, {0})
        for asked, share, salary in itertools.product((0, 0.1, 7_777.77, 33_333.33), (0.3, 0.7), (180_000, 240_000.37)):
            held = h41.couple(40, 57, salary, 10_000.01, 0.025, share, r33=asked)
            for period in facts.plan_facts(held).years:
                self.assertEqual(period.match, asked * period.cpi)

    def test_every_kind_of_household(self) -> None:
        """Ages, pay, requests, shares, deaths and prices together: every year is the reference's."""
        short = 0
        for age, salary, asked, inflation in itertools.product((36, 58, 62), (60_000, 240_000), (15_000, 130_000), (-0.01, 0.025, 0.06)):
            for held in (h41.earner(age, salary, 40_000, inflation, r13=0.01, r33=asked),
                         h41.couple(age, 49, salary, 40_000, inflation, 0.35, r33=asked),
                         h41.couple(age, 61, salary, 70_000, inflation, 0.8, r54=age + 1, r33=asked),
                         h41.couple(age, 60, salary, 0, inflation, r11=1, r33=asked, r10=age + 2)):
                with self.subTest(age=age, salary=salary, asked=asked, inflation=inflation, household=held.values[137]):
                    found = h41.plan(held)
                    self.assertEqual(off(held, found), {})
                    short += sum(found.ledger(field, 2027) > HALF_CENT for field in UNMADE)
        self.assertGreater(short, 80)

    def test_missouri_own_amounts(self) -> None:
        """Each spouse's Missouri income is their own pay less their own saving, and the tax follows from the two."""
        cases = {
            # Only the primary is limited. Pay 140,000 and 60,000, saving 25,500 (of 35,000 asked for) and 15,000, and 4,500 to the spouse's health account.
            'worked case': (missouri(0.7, 50_000, 4_500, 2), tuple(map(float, h41.HAND['h43.missouri'].split()))),
            # Only the spouse asks for more than the limit: 12,000 of 40,000 is the primary's, and the spouse saves 25,500 of 28,000.
            'only the spouse is limited': (missouri(0.3, 40_000, 0, 1), (48_000, 114_500)),
            'the primary owns the HSA': (missouri(0.7, 20_000, 4_000, 1), (122_000, 54_000)),
            'the spouse owns the HSA': (missouri(0.7, 20_000, 4_000, 2), (126_000, 50_000)),
            # The spouse's income is in the lower Missouri bands, so whose the health account is moves the tax.
            'low pay, the primary owns the HSA': (missouri(0.96, 20_000, 4_500, 1), (168_300, 7_200)),
            'low pay, the spouse owns the HSA': (missouri(0.96, 20_000, 4_500, 2), (172_800, 2_700)),
            # The primary asks for 48,000 and saves 25,500. Without an HSA only whose 401(k) saving it is moves the tax.
            'low pay, only the primary is limited': (missouri(0.96, 50_000, 0, 1), (166_500, 6_000)),
            'one earner': (missouri(0.7, 20_000, 4_000, 1, r11=1), (176_000, 0)),
            'one earner, the spouse owns the HSA': (missouri(0.7, 20_000, 4_000, 2, r11=1), (180_000, -4_000)),
            'no pay of the primary': (missouri(0, 20_000, 4_000, 1), (-4_000, 180_000)),
            'all pay of the primary': (missouri(1, 20_000, 4_000, 2), (180_000, -4_000)),
        }
        for label, (held, own) in cases.items():
            with self.subTest(case=label):
                self.assertEqual(tuple(round(amount, 6) for amount in own_amounts(held)), own)
                found = h41.plan(held)
                self.assertEqual(found.ledger('projection.federal_agi', 2027), sum(own))
                self.assertEqual(found.ledger(STATE_AGI, 2027), sum(own))
                self.assertAlmostEqual(found.ledger(STATE_TAX, 2027), missouri_tax_of(found, own), places=6)
        # The older split by the share of pay gave both of these the same tax.
        low = [h41.plan(cases[f'low pay, the {owner} owns the HSA'][0]).ledger(STATE_TAX, 2027) for owner in ('primary', 'spouse')]
        self.assertEqual([round(tax, 2) for tax in low], [6_342.42, 6_397.30])
        # That split gave 6,202.857 here.
        limited = h41.plan(cases['low pay, only the primary is limited'][0])
        self.assertAlmostEqual(limited.ledger(STATE_TAX, 2027), 6_227.228, places=3)

    def test_missouri_survivor(self) -> None:
        """A survivor files alone, so the share of pay changes no figure. Nothing is saved to an account of the spouse (task cp5-h4-5)."""
        for asked in (((0.7, 4_000, 1), (0.2, 4_000, 1)), ((0.7, 4_000, 2), (0.2, 4_000, 2), (0.7, 0, 1))):
            plans = [h41.plan(missouri(share, 20_000, hsa, owner, r54=39)) for share, hsa, owner in asked]
            self.assertEqual({found.ledger('projection.household_profile', 2027) for found in plans}, {'Survivor'})
            for field in (STATE_TAX, STATE_TAXABLE, STATE_AGI):
                self.assertEqual(len({tuple(found.ledger(field, year) for year in c1.years(found)) for found in plans}), 1, field)

    def test_missouri_equal_shares(self) -> None:
        """With equal pay and no HSA saving the amounts are the older split bit for bit. Another share moves the recorded plan."""
        held = python_baseline_model.inputs(baseline.read('mo-joint'))
        self.assertEqual((held.values[h41.SHARE], held.values[HSA]), (0.5, 0))
        for year in facts.plan_facts(held).years:
            share = year.primary_wages / year.wages if year.wages > 0 else 0.0
            self.assertEqual(year.primary_wages - year.deferral_by_owner[0] - year.primary_hsa_contribution,
                             year.primary_wages - (year.deferral + year.hsa_contribution) * share)
        now, other = h41.plan(held), h41.plan(h5b.changed(held, {h41.SHARE: 0.7}))
        self.assertNotEqual(*([found.ledger(STATE_TAX, year) for year in c1.years(found)] for found in (now, other)))


UNUSABLE: tuple[tuple[str, Any, str], ...] = tuple(
    (cell, value, said) for cell in (FIGURE, STEP)
    for value, said in ((None, h41.MISSING), ('75000', h41.MISSING), (0, h41.NOT_POSITIVE), (-500, h41.NOT_POSITIVE)))


# Several such figures at once, and the one that is named.
FIRST_OF: tuple[tuple[Mapping[str, Any], str], ...] = (
    ({FIGURE: 0, STEP: None}, f'Tax_Tables!{FIGURE} {h41.NOT_POSITIVE}'), ({'B421': 0, FIGURE: None}, f'Tax_Tables!{FIGURE} {h41.MISSING}'),
    ({'C415': None, FIGURE: 0, STEP: 0}, f'Tax_Tables!C415 {h41.MISSING}'),
    ({'B421': 0, STEP: None}, f'Tax_Tables!B421 {h41.NOT_POSITIVE}'))


class Table(unittest.TestCase):
    """The figures on ``Tax_Tables``, the rows that decide on the split, and what is said of an entry that cannot be used."""

    def test_the_figure_is_the_published_one(self) -> None:
        """The block holds the figure that the contribution policy keeps in cents, and its note says that it is used."""
        block = law_sources.BLOCKS['contribution_limits']
        self.assertEqual(block.figures[FIGURE], published_limits(2027).annual_additions_cents / 100)
        self.assertIn('total additions limit', block.notes[0])

    def test_a_figure_that_cannot_be_used_is_refused(self) -> None:
        """A blank, a text and a figure that is not above 0 stop every plan and name the cell, with an employer or without one."""
        for held in (h41.earner(36, 98_325, 25_500, r33=60_000), h41.earner(36, 98_325, 0, r33=0), c1.household(1960)):
            for cell, figure, said in UNUSABLE:
                with self.subTest(cell=cell, figure=figure), self.assertRaisesRegex(ValueError, f'^{re.escape(f"Tax_Tables!{cell} {said}")}$'):
                    c1.model(h41.with_sources(held, {cell: figure}))
        # Of several such figures each engine and the sheet reader name the same first one.
        for figures, said in FIRST_OF:
            with self.subTest(figures=figures), self.assertRaisesRegex(ValueError, f'^{re.escape(said)}$'):
                c1.model(h41.with_sources(held, figures))

    def test_the_reference_figure_changes_nothing(self) -> None:
        """No year reads the 2026 column, and it may be blank."""
        held = h41.earner(36, 98_325, 25_500, 0.025, r33=60_000)
        for figure in (None, 1.0):
            self.assertEqual(h41.plan(h41.with_sources(held, {'B416': figure})).view.values, h41.plan(held).view.values)

    def test_the_rows_of_the_split_are_checked(self) -> None:
        """The rows that now decide on money refuse a blank, a text and an entry out of range by their cell, in the state they newly act in."""
        # A couple that saves nothing itself: the split of the employer's money is what rows 11 and 126 decide on beside pay.
        idle = {8: 1987, 9: 1987, 10: 60, 53: 70, 54: 90, 137: 'Joint', h41.EARNERS: 2, h41.SALARY: 300_000, h41.REQUEST: 0, MATCH: 120_000, h41.SHARE: 0.5}
        # A Missouri couple whose saving and health account are now each spouse's own.
        missouri_pair = {**idle, 136: 'MO', h41.REQUEST: 20_000, MATCH: 0, HSA: 4_000, HSA_OWNER: 2, h41.SHARE: 0.7}
        amount, share, choice = (None, 'much', -1, True), (None, 'half', -0.01, 1.01, True), (None, 'two', 0, 3, 1.5, True)
        for label, entries, rows in (
                ('idle', idle, {h41.EARNERS: choice, h41.SALARY: amount, h41.REQUEST: amount, MATCH: amount, h41.SHARE: share}),
                ('Missouri', missouri_pair, {h41.EARNERS: choice, h41.SALARY: amount, h41.REQUEST: amount, HSA: amount, HSA_OWNER: choice, h41.SHARE: share})):
            self.assertEqual(h5b.said(entries), '')
            for row, wrong in rows.items():
                for value in wrong:
                    with self.subTest(state=label, row=row, value=value):
                        self.assertRegex(h5b.said({**entries, row: value}), rf'{re.escape(h5b.place(row))}\b|Inputs![BD]{row}\b')


class Written(unittest.TestCase):
    """The three ledger fields the unit fills, in the Python view."""

    def test_the_fields_are_written(self) -> None:
        """Each working year shows what the employer may not add for each person. The opening row and a retired year have none."""
        self.assertFalse(FILLED & set(ledger.STAGED))
        found = h41.plan(h41.couple(40, 40, 300_000, 51_000, share=0.75, r10=42, r33=120_000))
        self.assertEqual([[found.ledger(field, year) for field in (MADE, *UNMADE)] for year in range(2026, 2031)],
                         [[0, 0, 0], [79_500, 40_500, 0], [79_500, 40_500, 0], [0, 0, 0], [0, 0, 0]])
        self.assertEqual([found.ledger(LIMIT, year) for year in range(2026, 2031)], [None, *[75_000] * 4])

    def test_the_workbook_says_where_the_amount_shows(self) -> None:
        """The two headings say what was not made, and the note of row 33 names the sheet."""
        self.assertEqual([ledger.BY_NAME[field].header for field in UNMADE], ['Match not made, primary', 'Match not made, spouse'])
        notes: dict[tuple[str, str], Any] = {}
        workbook_guide.configure(lambda sheet, cell, value, *_: notes.update({(sheet, cell): value}), with_state_filing=True)
        self.assertIn('Projection shows', notes['Inputs', 'G33'])


class SavedPlan(unittest.TestCase):
    """The Python reader of a saved workbook."""

    def test_a_year_with_a_limited_match_is_read(self) -> None:
        """A saved engine run whose match is limited is read. A saved match that is the entry, or a dollar off, is refused."""
        column = ledger.BY_NAME[MADE].column
        entries = {h41.SALARY: 200_000, h41.REQUEST: 40_000, MATCH: 60_000}
        found, read = h41.read_back(entries)
        self.assertEqual([year.projection[column] for year in read.years], [found.ledger(MADE, year) for year in c1.years(found)])
        self.assertEqual(read.years[0].projection[column], 49_500)
        entered = 60_000 * read.years[0].projection[ledger.BY_NAME['projection.inflation_index'].column]
        for figure in (entered, 49_501):
            with self.subTest(figure=figure), self.assertRaisesRegex(ScenarioError, f'^Projection!{column}6: saved calculation differs'):
                h41.read_back(entries, {'Projection': {f'{column}6': figure}})


def cases() -> dict[str, PlanInputs]:
    """Return the plans both engines price: each worked case, the index, the split, a survivor and Missouri couples."""
    return {
        'h43-over': h41.earner(36, 200_000, 25_500, r33=60_000), 'h43-low-pay': h41.earner(36, 40_000, 25_500, r33=60_000),
        'h43-no-pay': h41.earner(36, 0, 0, r33=5_000), 'h43-catch-up': h41.earner(55, 200_000, 34_000, 0.025, r33=60_000),
        'h43-joint': h41.couple(40, 57, 240_000.37, 70_000.11, 0.0196, 0.35, r33=150_000.33),
        'h43-no-room': h41.couple(*NO_ROOM, r33=50_000), 'h43-missouri-low-pay': missouri(0.96, 50_000, 0, 1),
        'h43-one-earner': h41.couple(40, 60, 200_000, 60_000, 0.02, r11=1, r33=70_000),
        'h43-survivor': h41.couple(40, 40, 200_000, 60_000, 0.1, 0.25, r54=41, r33=100_000),
        'h43-prices-fall': h41.earner(36, 200_000, 25_500, -0.1, r33=90_000), 'h43-retires': h41.earner(47, 98_325, 20_000, 0.03, r10=49, r33=80_000),
        'h43-missouri': missouri(0.7, 50_000, 4_500, 2), 'h43-missouri-primary': missouri(0.7, 50_000.37, 4_500.11, 1, r14=0.025, r33=120_000),
        'h43-missouri-spouse-limited': missouri(0.3, 40_000.37, 0, 1, r14=0.025),
        'h43-missouri-one-earner': missouri(0.7, 20_000, 4_000, 2, r11=1, r14=0.02), 'h43-missouri-share-0': missouri(0, 20_000, 4_000, 1),
        'h43-missouri-share-1': missouri(1, 20_000, 4_000, 2), 'h43-missouri-survivor': missouri(0.7, 20_000, 4_000, 2, r54=41, r14=0.03),
        **{name: python_baseline_model.inputs(baseline.read(name)) for name in ('mo-joint', 'texas-example')},
    }


class InCalc(written_rows.LedgerInCalc):
    """The rule in the VBA engine and the check of its sheet reader, in LibreOffice."""

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every ledger value of each case is Python's by hex, with the unused rows filled in and the three new fields written."""
        numbers = {written_rows.NAMES.index(field) + 1: field for field in FILLED}
        for name, held in cases().items():
            entries = {**c1.STAGED_ENTRIES, **(c1.JOINT_ENTRIES if held.values[137] == 'Joint' else {})}
            with self.subTest(name=name):
                found = self.compare(name, h5b.changed(held, entries), (None,))
                self.assertEqual({field for number, field in numbers.items() if number not in {key[3] for key in found}}, set())

    def test_the_sheet_reader_names_the_cell(self) -> None:
        """The workbook's reader stops on a figure that cannot be used, in Python's words, and names a text as any other cell."""
        probes = [reader.Probe(f'{cell}-{figure}', 'Tax_Tables', {cell: figure}, f'Tax_Tables!{cell} {said}', f'Tax_Tables!{cell} {said}')
                  for cell, figure, said in UNUSABLE if not isinstance(figure, str)]
        probes += [reader.Probe(f'text-{cell}', 'Tax_Tables', {cell: '75000'}, '', f'Expected a number at Tax_Tables!{cell}') for cell in (FIGURE, STEP)]
        probes += [reader.Probe(f'first-of-{number}', 'Tax_Tables', dict(figures), said, said) for number, (figures, said) in enumerate(FIRST_OF)]
        live.exercise(engine_candidate_workbook.candidate(), self.folder.parent / 'refused', cases=probes)


class Movement(chain.ChainTests):
    """What the unit moves: no figure of a recorded plan. It fills three fields."""

    TASK = 'cp5-h4-3'
    FACTS = frozenset(('contribution_limits', 'primary_hsa_contribution'))
    FILLED = FILLED
    EDITS = {
        'literals': {'Inputs': ('G33',), 'Plan Inputs': ('G33',), 'Projection': ('CL3', 'CL4', 'CM3', 'CM4'), 'Tax_Tables': ('A426',), 'Year_Policy': ('ES3',)},
        'looks': {'Projection': ('sheetData',), 'Year_Policy': ('sheetData',)},
        'modules': {
            'EngineFactFields': ('(end)',),
            'EngineFacts': ('(declarations)', '(order)', 'ContributionLimits', 'EmployerUnmade', 'FirstShare', 'OwnerSavings', 'OwnerUnmade',
                            'YearCells', 'YearFacts'),
            'EngineKernel': ('EngineKernel_Policy',),
            'EngineLedger': ('DecisionRows', 'EngineLedger_PathInputs', 'EngineLedger_PolicyRow', 'PostedAmounts'),
            'EngineLedgerFields': ('EngineLedgerFields_BlankStaged',),
            'EngineQuote': ('(declarations)',),
            'EngineSheetRead': ('ReadBaseArea',),
            'EngineState': ('PriceMissouri',),
            'EngineYear': ('EngineYear_OpenRates', 'EngineYear_PolicyPlaces')},
    }
    UNUSED = h41.Movement.UNUSED

    def test_chain_is_the_engine_now(self) -> None:
        """(a, b) The base and every unit's moves are, by hex, what this tree gives in every population."""
        self.hold_the_engine()

    def test_only_the_named_plans_move(self) -> None:
        """(c) No plan moves. Exactly these facts and new fields do."""
        self.hold_the_named_plans()

    def test_unused_inputs_change_no_figure(self) -> None:
        """(f) An input or law block no rule uses yet gives the same figures blank and with a value."""
        self.hold_the_unused_inputs()

    def test_only_the_named_edits(self) -> None:
        """(g) The cells and VBA procedures that change are those typed here."""
        self.hold_the_named_edits()

    def test_the_new_fields_are_the_reference(self) -> None:
        """In every year of every recorded plan the unit fills in, the three fields are the reference's."""
        compared = 0
        for population in ('households', 'added'):
            for name in chain.names(population):
                found = chain.priced(population, name)
                compared += len(c1.years(found)) * 4
                with self.subTest(plan=name):
                    self.assertEqual(off(found.model.plan_inputs, found), {})
        self.assertGreater(compared, 8_000)

    def test_the_example_keeps_every_result(self) -> None:
        """No scenario of the example moves, in its base plan or in its market trials: only the new fields are filled."""
        for name in h41.READINGS:
            with self.subTest(reading=name):
                entry = self._moved()['readings'][name]
                self.assertEqual(entry['status'], 'words')
                self.assertEqual({field.removeprefix('view.') for field in entry['fields']} - FILLED, set())


if __name__ == '__main__':
    unittest.main()
