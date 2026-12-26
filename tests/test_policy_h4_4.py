"""Task cp5-h4-4: a catch-up that must be Roth is not made, because the plan saves before tax only.

The rule, for a person of 50 or over in a year: when their own wages of the year before from this employer are strictly above
the threshold of the year, 155,000 in 2027, they have no catch-up. What they asked for above the limit without it stays in
pay, is taxed once, and then pays spending or is saved. The threshold follows prices as the limits do, in whole steps of
5,000, and never falls. From the second plan year on the wages of the year before are the plan's own, shared as in that year.
For the first plan year they are the entries of rows 152 and 153. A blank one takes the person's part of this year's salary, as
an estimate that the plan discloses beside the entry, on the report pages and in the status of the year. An entered 0 is 0.

``Rule`` holds that in the Python engine against ``reference/contributions.py`` and the hand figures of
``reference/worked_cases.json``. ``Table`` holds the figures on ``Tax_Tables`` and what is refused, ``Notice`` the words a person
sees, ``Written`` the ledger field the unit fills, ``SavedPlan`` the reader of a saved workbook, ``InCalc`` the VBA engine and
the formulas, and ``Movement`` what moves.
"""
from __future__ import annotations

import itertools
import re
import textwrap
import unittest
from collections.abc import Iterator, Mapping
from dataclasses import replace
from typing import Any

from openpyxl import Workbook, load_workbook

import cp4_gate as gate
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
import state_tax_table
import test_policy_c1 as c1
import test_policy_h4_1 as h41
import test_policy_h4_3 as h43
import test_policy_h5b as h5b
import test_written_rows as written_rows
from contribution_policy import published_limits
from risk_engine import facts, ledger
from risk_engine.plan_inputs import PlanInputs
from risk_engine.scenario import ScenarioError
from workbook_recalc import recalculate

PRIMARY_PRIOR, SPOUSE_PRIOR = 152, 153
THRESHOLD = 'year_policy.roth_catch_up_wage_threshold'
FILLED = frozenset((THRESHOLD,))
FIGURE, STEP = 'C417', 'B423'
NOT_SAVING, WITHIN, ABOVE = h41.NOT_SAVING, h41.WITHIN, h41.ABOVE
ROTH = 'Catch-up must be Roth'
ESTIMATED = ' (wages estimated)'
ROTH_ESTIMATED = 'Catch-up must be Roth (wages estimated)'
WITHIN_ESTIMATED = 'Within limits (wages estimated)'
ABOVE_ESTIMATED = 'Above the limit (wages estimated)'
# A threshold that no pay reaches: with it the plan follows the rule before this unit.
NO_THRESHOLD = 1e12


def saver(prior: float | None, age: int = 55, salary: float = 200_000, request: float = 40_000, **changes: Any) -> PlanInputs:
    """Return a person with these wages of 2026 from this employer; a blank is ``None``."""
    return h41.earner(age, salary, request, **{'r152': prior, **changes})


def pair(first: float | None, second: float | None, ages: tuple[int, int] = (55, 61), salary: float = 400_000, request: float = 80_000,
         **changes: Any) -> PlanInputs:
    """Return a couple with two earners and the wages of 2026 of each."""
    return h41.couple(*ages, salary, request, **{'r152': first, 'r153': second, **changes})


def statuses(held: PlanInputs, year: int = 2027) -> tuple[str, ...]:
    """Return what a year says of each person's saving."""
    found = h41.plan(held)
    return tuple(found.ledger(field, year) for field in h41.STATUS)


class Rule(unittest.TestCase):
    """Whose wages of which year decide on the catch-up, in the Python engine."""

    def test_threshold_is_strict(self) -> None:
        """Wages at the threshold keep the catch-up, and a cent more ends it."""
        for prior, said in ((120_000, ABOVE), (155_000, ABOVE), (155_000.01, ROTH)):
            with self.subTest(prior=prior):
                found = h41.plan(saver(prior))
                self.assertEqual(h41.words(found), h41.HAND[f'h44.prior_{prior}'])
                self.assertEqual(found.ledger(h41.STATUS[0], 2027), said)
        # With the 2026 figures in the column that is read, the threshold is 150,000.
        old = {'C413': 24_500.0, 'C414': 8_000.0, FIGURE: 150_000.0}
        self.assertEqual([h41.words(h41.plan(h41.with_sources(saver(prior), old))) for prior in (150_000, 150_001)],
                         ['32500 / 7500', h41.HAND['h44.prior_150001_in_2026']])

    def test_only_the_catch_up_ends(self) -> None:
        """Every age keeps the limit without the catch-up. Under 50 there is none to lose, and a request within the limit says so."""
        for age, words, said in ((49, '25500 / 14500', ABOVE), (50, '25500 / 14500', ROTH), (60, '25500 / 14500', ROTH), (64, '25500 / 14500', ROTH)):
            with self.subTest(age=age):
                found = h41.plan(saver(1_000_000, age))
                self.assertEqual((h41.words(found), found.ledger(h41.STATUS[0], 2027)), (words, said))
        self.assertEqual([statuses(saver(1_000_000, request=request))[0] for request in (0, 25_500, 25_500.01)], [NOT_SAVING, WITHIN, ROTH])
        self.assertEqual(h41.words(h41.plan(saver(1_000_000, request=25_501))), '25500 / 1')

    def test_year_before(self) -> None:
        """Pay that passes the threshold in a year ends the catch-up of the next year, and pay that falls below it brings it back."""
        found = h41.plan(saver(150_000, salary=160_000))
        self.assertEqual(', '.join(h41.words(found, year) for year in (2027, 2028)), h41.HAND['h44.wages_rise'])
        self.assertEqual([found.ledger(h41.STATUS[0], year) for year in (2027, 2028)], [ABOVE, ROTH])
        # Pay of 200,000, 160,000, 128,000 and 102,400 from 2026 on.
        found = h41.plan(saver(200_000, r13=-0.2))
        self.assertEqual([h41.words(found, year) for year in range(2027, 2031)], ['25500 / 14500'] * 2 + ['34000 / 6000'] * 2)

    def test_threshold_of_the_year(self) -> None:
        """The threshold rises with prices in whole steps of 5,000 and never falls. The one of the year itself is used."""
        held = saver(158_000, salary=158_000, request=60_000)
        for growth, expected in ((1.032, 155_000), (1.0323, 160_000), (1.04, 160_000), (1.0646, 165_000)):
            with self.subTest(growth=growth):
                years = facts.plan_facts(held, (0.0, growth - 1, 0.0, 0.0)).years
                self.assertEqual([year.contribution_limits.roth_catch_up_wage_threshold for year in years], [155_000, *[expected] * 3])
                # Pay of 158,000 is above the threshold of 2027 and, from 160,000 on, not above that of 2028.
                self.assertEqual([year.deferral - year.contribution_limits.deferral for year in years],
                                 [0, *[years[1].contribution_limits.catch_up if expected > 155_000 else 0] * 3])
        fallen = facts.plan_facts(held, (0.0, 0.04, 0.9 / 1.04 - 1, 0.0)).years
        self.assertEqual([year.contribution_limits.roth_catch_up_wage_threshold for year in fallen], [155_000, *[160_000] * 3])

    def test_each_person_alone(self) -> None:
        """Only a person's own wages count, never those of the household or of the other person."""
        self.assertEqual(h41.by_owner(pair(180_000, 100_000)), h41.HAND['h44.joint_each'])
        self.assertEqual(statuses(pair(180_000, 100_000)), (ROTH, ABOVE))
        self.assertEqual(h41.by_owner(pair(100_000, 180_000)), '34000 / 6000, 25500 / 14500')
        # Each earns 150,000 of 300,000, so both keep the catch-up in the later years.
        self.assertEqual(h41.by_owner(pair(0, 0, (55, 55), 300_000), 2028), '34000 / 6000, 34000 / 6000')
        # One earns 180,000 and the other 120,000.
        self.assertEqual(h41.by_owner(pair(0, 0, (55, 55), 300_000, r126=0.6), 2028), '25500 / 22500, 32000 / 0')
        # With one earner the spouse's row decides on nothing.
        for second in (None, 0, 1_000_000):
            self.assertEqual(h41.by_owner(pair(100_000, second, salary=150_000, r11=1)), '34000 / 46000, 0 / 0')

    def test_first_survivor_year(self) -> None:
        """In the first year alone a survivor is tested on their own part of the couple's pay, and then on all of it."""
        held = pair(0, 0, (55, 55), 200_000, 40_000, r126=0.6, r54=55)
        self.assertEqual(h41.by_owner(held, 2028), f'{h41.HAND["h44.first_survivor_year"]}, 0 / 0')
        self.assertEqual(h41.by_owner(held, 2029), '25500 / 14500, 0 / 0')
        # The same when the first year alone is the first plan year, and the entry is blank.
        held = pair(None, None, (55, 60), 200_000, 40_000, r126=0.6, r54=54)
        self.assertEqual(h41.plan(held).ledger('projection.household_profile', 2027), 'Survivor')
        self.assertEqual((h41.by_owner(held), statuses(held)), ('34000 / 6000, 0 / 0', (ABOVE_ESTIMATED, NOT_SAVING)))
        self.assertEqual(h41.by_owner(held, 2028), '25500 / 14500, 0 / 0')

    def test_blank_as_ruled(self) -> None:
        """A blank takes the person's part of this year's salary for the first plan year only, and the status says so."""
        held = pair(None, None, (55, 60), 200_000, 80_000, r126=0.6)
        first, second = facts.first_year_prior_wages(held)
        self.assertEqual(f'{first.amount:g} {"estimated" if first.estimated else "entered"}', h41.HAND['h44.blank_uses_this_salary'])
        self.assertEqual(second, (80_000, True))
        self.assertEqual((h41.by_owner(held), statuses(held)), ('34000 / 14000, 32000 / 0', (ABOVE_ESTIMATED, WITHIN_ESTIMATED)))
        self.assertEqual(statuses(held, 2028), (ABOVE, WITHIN))
        alone = saver(None)
        self.assertEqual((h41.words(h41.plan(alone)), statuses(alone)[0], statuses(alone, 2028)[0]), ('25500 / 14500', ROTH_ESTIMATED, ROTH))
        # One entry may be blank and the other not, and with one earner all of the salary is the primary's.
        self.assertEqual(statuses(pair(0, None, (55, 60), 200_000, 80_000, r126=0.6)), (ABOVE, WITHIN_ESTIMATED))
        self.assertEqual(statuses(pair(None, None, (55, 60), r11=1)), (ROTH_ESTIMATED, NOT_SAVING))
        # Under 50, without saving and after work the wages of the year before decide on nothing.
        self.assertEqual([statuses(plan)[0] for plan in (saver(None, 49), saver(None, request=0), saver(None, r10=54), saver(None, salary=0))],
                         [ABOVE, NOT_SAVING, NOT_SAVING, NOT_SAVING])

    def test_typed_zero_is_not_blank(self) -> None:
        """An entered 0 says that there were no such wages. It is no estimate."""
        first, _ = facts.first_year_prior_wages(saver(0))
        self.assertEqual(f'{first.amount:g} {"estimated" if first.estimated else "entered"}', h41.HAND['h44.typed_zero'])
        self.assertEqual((h41.words(h41.plan(saver(0))), statuses(saver(0))[0]), ('34000 / 6000', ABOVE))

    def test_the_estimate_typed_in_gives_the_same_plan(self) -> None:
        """The value of the estimate, typed in, gives every figure by hex and another fingerprint, so older results are stale."""
        entries = {8: 1971, h41.SALARY: 200_000, h41.REQUEST: 40_000}
        blank, typed = h5b.entered({**entries, PRIMARY_PRIOR: None}), h5b.entered({**entries, PRIMARY_PRIOR: 200_000})
        self.assertNotEqual(blank.digest, typed.digest)
        self.assertEqual(h5b.entered({**entries, PRIMARY_PRIOR: None}).digest, blank.digest)
        estimated, exact = h41.plan(blank), h41.plan(typed)
        self.assertEqual(estimated.figures, exact.figures)
        self.assertEqual({place: (value, exact.view.values[place]) for place, value in estimated.view.values.items() if value != exact.view.values[place]},
                         {('Projection', 6, ledger.BY_NAME[h41.STATUS[0]].column): (ROTH_ESTIMATED, ROTH)})

    def test_excess_is_taxed_pay(self) -> None:
        """What is not saved is pay: the plan is that of a request at the limit without the catch-up, taxed once, spent or saved."""
        cases = {'saves': (saver(None), 25_500), 'both': (pair(None, None, (55, 61), 400_000), 51_000),
                 # Spending needs brokerage sales in every year: the smallest sale is that of the smaller request.
                 'sells': (saver(None, salary=160_000, r36=140_000, r25=800_000, r51=200_000), 25_500)}
        for name, (held, limit) in cases.items():
            with self.subTest(case=name):
                over, at = h41.plan(held), h41.plan(h5b.changed(held, {h41.REQUEST: limit}))
                people = 1 + (name == 'both')
                self.assertEqual({place for place, value in over.view.values.items() if value != at.view.values[place]},
                                 {('Projection', year - 2021, ledger.BY_NAME[field].column) for year in c1.years(over)
                                  for field in (*h41.EXCESS[:people], *h41.STATUS[:people])})
        self.assertGreater(min(h41.plan(cases['sells'][0]).ledger(h41.SALE, year) for year in range(2027, 2031)), 1_000)

    def test_the_employer_keeps_its_room(self) -> None:
        """A catch-up takes none of the room for the employer's money, so losing it gives the employer no more."""
        self.assertEqual({h43.words(saver(prior, r33=60_000)) for prior in (155_000, 155_000.01)}, {h41.HAND['h43.match.catch_up_outside']})

    def test_threshold_not_reached_is_bit_for_bit(self) -> None:
        """Where no wages are above the threshold every figure is the one without it, by hex."""
        for name in ('texas-example', 'mo-joint', 'x-fl-joint-sepp-spouse-owner', 'x-ks-joint-save-cobra-sell', 'audit-claim-employed62',
                     'audit-age-excess', 'audit-edge-pay', 'x-tx-single-late-open', 'x-fl-joint-hsa-limit-aca'):
            held = python_baseline_model.inputs(baseline.read(name))
            with self.subTest(plan=name):
                now, free = h41.plan(held), h41.plan(h41.with_sources(held, {FIGURE: NO_THRESHOLD}))
                self.assertEqual(now.figures, free.figures)
                self.assertEqual({place for place, value in now.view.values.items() if value != free.view.values[place]},
                                 {('Year_Policy', ledger.FIRST_ROW + row, ledger.BY_NAME[THRESHOLD].column) for row in range(now.view.rows)})
        for ages, share, request in itertools.product(((50, 60), (59, 63)), (0.3, 0.7), (33_333.33, 90_000.01)):
            held = pair(None, 0, ages, 200_000.37, request, r14=0.025, r126=share)
            self.assertEqual(h41.plan(held).figures, h41.plan(h41.with_sources(held, {FIGURE: NO_THRESHOLD})).figures)

    def test_every_kind_of_household(self) -> None:
        """Ages, pay, requests, shares, deaths, prices, entries and blanks together: every year is the reference's."""
        barred = estimated = 0
        for age, salary, inflation, prior in itertools.product((48, 55, 61), (140_000, 260_000), (-0.01, 0.04), (None, 0, 155_000, 200_000)):
            for held in (saver(prior, age, salary, 60_000, r14=inflation, r13=0.05), pair(prior, None, (age, 58), salary * 1.5, r14=inflation, r126=0.35),
                         pair(None, prior, (age, 61), salary, r14=inflation, r126=0.8, r54=age + 1, r33=130_000),
                         pair(prior, prior, (age, 60), salary, r14=inflation, r11=1, r54=age - 1)):
                with self.subTest(age=age, salary=salary, inflation=inflation, prior=prior, household=held.values[137]):
                    found = h41.plan(held)
                    self.assertEqual((h41.off(held, found), h43.off(held, found)), ({}, {}))
                    said = [found.ledger(field, year) for year in c1.years(found) for field in h41.STATUS]
                    barred += sum(text.startswith(ROTH) for text in said)
                    estimated += sum(text.endswith(ESTIMATED) for text in said)
        self.assertGreater(barred, 150)
        self.assertGreater(estimated, 60)


UNUSABLE: tuple[tuple[str, Any, str], ...] = tuple(
    (cell, value, said) for cell in (FIGURE, STEP)
    for value, said in ((None, h41.MISSING), ('155000', h41.MISSING), (0, h41.NOT_POSITIVE), (-500, h41.NOT_POSITIVE)))
# Several such figures at once, and the one that is named: every limit comes before the first step.
FIRST_OF: tuple[tuple[Mapping[str, Any], str], ...] = (
    ({FIGURE: 0, 'B421': None}, f'Tax_Tables!{FIGURE} {h41.NOT_POSITIVE}'), ({'C416': None, FIGURE: 0}, f'Tax_Tables!C416 {h41.MISSING}'),
    ({'B422': 0, STEP: None}, f'Tax_Tables!B422 {h41.NOT_POSITIVE}'), ({STEP: 0, FIGURE: None}, f'Tax_Tables!{FIGURE} {h41.MISSING}'))
ASKED = {PRIMARY_PRIOR: 'Enter an amount from 0 to 1 trillion on Plan Inputs row 38, or leave it blank',
         SPOUSE_PRIOR: 'Enter an amount from 0 to 1 trillion on Plan Inputs row 39, or leave it blank'}
WRONG_WAGES: tuple[Any, ...] = ('much', '120000', '#N/A', -0.01, 1e12 + 1, True)
# A working couple of 55 and 61 in 2027 that saves, by Inputs row. Rows 8 and 9 hold birth years.
COUPLE: Mapping[int, Any] = {8: 1972, 9: 1966, 10: 67, 53: 90, 54: 90, 137: 'Joint', h41.EARNERS: 2, h41.SALARY: 300_000, h41.REQUEST: 80_000,
                             h41.SHARE: 0.5}


class Table(unittest.TestCase):
    """The figures on ``Tax_Tables``, the two rows of wages, and what is said of an entry that cannot be used."""

    def test_the_figure_is_the_published_one(self) -> None:
        """The block holds the figure that the contribution policy keeps in cents, and its note says that it is used."""
        block = law_sources.BLOCKS['contribution_limits']
        self.assertEqual(block.figures[FIGURE], published_limits(2027).prior_pay_roth_threshold_cents / 100)
        self.assertIn('the Roth catch-up wage threshold', block.notes[0])

    def test_a_figure_that_cannot_be_used_is_refused(self) -> None:
        """A blank, a text and a figure that is not above 0 stop every plan and name the cell, whatever the age and the wages."""
        for held in (saver(None), h41.earner(36, 98_325, 0), c1.household(1960)):
            for cell, figure, said in UNUSABLE:
                with self.subTest(cell=cell, figure=figure), self.assertRaisesRegex(ValueError, f'^{re.escape(f"Tax_Tables!{cell} {said}")}$'):
                    c1.model(h41.with_sources(held, {cell: figure}))
            for figures, said in FIRST_OF:
                with self.subTest(figures=figures), self.assertRaisesRegex(ValueError, f'^{re.escape(said)}$'):
                    c1.model(h41.with_sources(held, figures))

    def test_the_reference_figure_changes_nothing(self) -> None:
        """No year reads the 2026 column, and it may be blank."""
        held = saver(152_000, r14=0.025)
        for figure in (None, 1.0):
            self.assertEqual(h41.plan(h41.with_sources(held, {'B417': figure})).view.values, h41.plan(held).view.values)

    def test_the_wages_are_checked(self) -> None:
        """Each row takes a blank, 0 and an amount, and refuses a text, an error, a negative and a too large amount by its cell."""
        for row, asked in ASKED.items():
            for value in (None, '', 0, 0.01, 155_000, 1e12):
                with self.subTest(row=row, value=value):
                    self.assertEqual(h5b.said({**COUPLE, row: value}), '')
            for value in WRONG_WAGES:
                with self.subTest(row=row, value=value):
                    self.assertEqual(h5b.said({**COUPLE, row: value}), f'{h5b.place(row)}: {asked}.')
                    # A Single plan reads no row of a spouse.
                    self.assertEqual(bool(h5b.said({**COUPLE, 137: 'Single', row: value})), row == PRIMARY_PRIOR)

    def test_the_rows_say_what_a_blank_does(self) -> None:
        """Both rows are in use and their notes say what is entered and what a blank stands for."""
        self.assertEqual([entry.used for entry in input_order.STAGED if entry.row in ASKED], [True, True])
        literals = chain.now('literals')[input_order.SHEET]
        for row in ASKED:
            note = literals[f'G{input_order.ROWS[row]}']['']
            for said in ('Enter 0 for no wages.', 'Blank', "this year's salary"):
                self.assertIn(said, note)
            self.assertNotIn(f'H{input_order.ROWS[row]}', literals)


# The entries the notice reads, by row of Inputs, where rows 8 and 9 hold ages in the opening year.
PAY: Mapping[int, Any] = {8: 54, 9: 60, 10: 67, 11: 2, 12: 200_000, 13: 0.03, 32: 40_000, 53: 90, 54: 90, 126: 0.6, 130: 2026, 137: 'Joint',
                          PRIMARY_PRIOR: None, SPOUSE_PRIOR: None}
YOURS = ('Your 2026 wages from this employer are not entered. This plan uses your current salary, ${}, to test catch-up contributions '
         'in 2027 only.')
THEIRS = ("Your spouse's 2026 wages from this employer are not entered. This plan uses your spouse's current salary, ${}, to test "
          'catch-up contributions in 2027 only.')
# What differs from PAY, and the salary each person is told of.
TOLD: tuple[tuple[Mapping[int, Any], str | None, str | None], ...] = (
    ({}, '120,000', '80,000'), ({PRIMARY_PRIOR: 0}, None, '80,000'), ({SPOUSE_PRIOR: 0}, '120,000', None),
    ({PRIMARY_PRIOR: 90_000, SPOUSE_PRIOR: 1}, None, None),
    # The first plan year is that of 50.
    ({8: 48}, None, '80,000'), ({8: 49}, '120,000', '80,000'), ({9: 48}, '120,000', None), ({9: 49}, '120,000', '80,000'),
    # The household works while the primary is under the retirement age, and the spouse lives through row 54 of the primary's ages.
    ({10: 55}, None, None), ({10: 56}, '120,000', '80,000'), ({54: 54}, '120,000', None), ({54: 55}, '120,000', '80,000'),
    ({11: 1}, '200,000', None), ({126: 1}, '200,000', None), ({126: 0}, None, '200,000'), ({126: 0, 54: 54}, '0', None),
    ({137: 'Single'}, '200,000', None), ({137: 'Single', 9: 0, 11: '', 54: '', 126: ''}, '200,000', None),
    # What stands in the spouse rows of a Single plan is never read, a text or an error too.
    ({137: 'Single', 9: 'x'}, '200,000', None),
    *(({137: 'Single', 9: wrong, 11: wrong, 54: wrong, 126: wrong, SPOUSE_PRIOR: wrong}, '200,000', None) for wrong in ('x', '=1/0')),
    ({32: 0}, None, None), ({32: 0.01}, '120,000', '80,000'), ({12: 0}, None, None), ({13: -1}, None, None), ({53: 54}, None, None),
    ({12: 123_456.5, 11: 1}, '123,457', None), ({12: 123_456.49, 11: 1}, '123,456', None),
)
# Entries that are not valid, with which the notice waits.
BROKEN: tuple[Mapping[int, Any], ...] = ({12: 'x'}, {12: '=1/0'}, {8: 'x'}, {126: 'half'}, {126: '=1/0'}, {54: ''}, {137: '=1/0'}, {32: '=1/0'}, {53: ''})


def told(yours: str | None, theirs: str | None) -> tuple[str, str, str, int]:
    """Return both sentences, the notice and the count of estimates of such a plan."""
    sentences = [text.format(amount) if amount is not None else '' for text, amount in ((YOURS, yours), (THEIRS, theirs))]
    return sentences[0], sentences[1], ' '.join(filter(None, sentences)), sum(map(bool, sentences))


# The height of a line of a report's small text and of a printed page less its margins, in points.
LINE, PAGE = 13, 792 - (0.42 + 0.45) * 72
CAPTION = max((str(row.value(policy.jurisdiction)) for row in state_tax_table.rows() if row.name == 'Report tax tables, Annual Detail'
               for policy in state_tax_table.TABLE_POLICIES), key=len)
# The cell of each page that shows the notices, its columns, and the longest words of its own before them, with what fills them in.
PAGES: Mapping[str, tuple[str, str, str, str]] = {
    'Summary': ('B14', 'BCDEFGHI', '', ''),
    'Annual Detail': ('B4', 'BCDEFGHIJ', 'Today’s dollars| • |{}|. Opening balances first. Tax due includes carryover. Required withdrawals '
                      'pay spending first; only the rest is saved.', CAPTION),
    'Risk Results': ('B5', 'BCDEFGHI', 'Market variation is |{}| times the workbook setting.', '0.12345678901234')}


# The row of Plan Inputs that each note stands beside, by its row of Inputs, and which notes are estimates.
SEEN_ON = {45: 22, 67: 92, 143: 37, 144: 45, PRIMARY_PRIOR: 38, SPOUSE_PRIOR: 39}
ESTIMATES = frozenset((143, PRIMARY_PRIOR, SPOUSE_PRIOR))


def longest_notes() -> dict[int, str]:
    """Return the longest text of each note: a spouse's start age as entered, an HSA by estimate, both wages at the largest salary, and withheld benefits."""
    ages = (plan_notices.StartAge(2, 1959, 73, used, plan_notices.HYPOTHETICAL, True, 2026, 2099) for used in range(72, 121) if used != 73)
    coverage = [plan_notices.coverage_text(plan_notices.Coverage(2026, 30, 30, 70, 90, 90, True, owns, 126, 1e12, 0, 1, None)) for owns in (False, True)]
    yours, theirs = plan_notices.wages_sentences(pay_of({**PAY, 12: 1e12, 126: 0.5}))
    return {67: max(map(plan_notices.text, ages), key=len), 143: max(coverage, key=len), PRIMARY_PRIOR: yours, SPOUSE_PRIOR: theirs,
            144: plan_notices.HSA_TEXT, 45: plan_notices.WITHHELD}


def combinations() -> Iterator[tuple[dict[int, str], int, str]]:
    """Give each combination of the longest notes, with its count of estimates and what a report page must show of it."""
    longest = longest_notes()
    for size in range(len(longest) + 1):
        for chosen in itertools.combinations(longest, size):
            texts, used = [longest[row] for row in chosen], len(ESTIMATES.intersection(chosen))
            rows = ', '.join(str(row) for row in sorted(SEEN_ON[row] for row in chosen))
            counted = (f'{size} notes apply to this plan, {used} of them {"an estimate" if used == 1 else "estimates"}. '
                       f'Read them on Plan Inputs, rows {rows}.')
            yield {row: longest[row] if row in chosen else '' for row in longest}, used, ' '.join(texts) if len(' '.join(texts)) <= 250 else counted


def pay_of(values: Mapping[int, Any]) -> plan_notices.Pay:
    """Return the facts of the notice from the rows of Inputs."""
    joint = values[137] == 'Joint'
    return plan_notices.Pay(
        ages=(values[8], values[9]), retires=values[10], last_age=values[53], opening=values[130], salary=values[12], growth=values[13],
        request=values[32], joint=joint, earners=values[11] if joint else 1, share=values[126] if joint else 1.0,
        survives=values[54] if joint else 0, entered=(values[PRIMARY_PRIOR], values[SPOUSE_PRIOR]))


class Notice(unittest.TestCase):
    """What a person is told of the estimate, and where."""

    def test_the_words(self) -> None:
        """Each person whose estimate counts has the sentence typed here, with whose, which year and how much. No other plan has one."""
        for changes, yours, theirs in TOLD:
            with self.subTest(changes=changes):
                facts_ = pay_of({**PAY, **changes})
                first, second, both, count = told(yours, theirs)
                self.assertEqual((plan_notices.wages_text(facts_), plan_notices.wages_estimates(facts_)), (both, count))
                self.assertEqual(plan_notices.wages_sentences(facts_), (first, second))
                self.assertLessEqual(max(len(first), len(second)), 200)

    def test_the_notice_and_the_status_agree(self) -> None:
        """A person is told of an estimate in the notice exactly when the status of the first plan year says it."""
        seen = set()
        for ages, share, earners, alive, retires, request, (first, second) in itertools.product(
                ((49, 50), (50, 49), (61, 58)), (0, 0.4, 1), (1, 2), (0, 5), (0, 3), (0, 30_000), ((None, None), (None, 0), (0, None))):
            held = pair(first, second, ages, 200_000, request, r11=earners, r126=share, r54=ages[0] - 1 + alive, r10=ages[0] + retires)
            said = tuple(text.endswith(ESTIMATED) for text in statuses(held))
            with self.subTest(ages=ages, share=share, earners=earners, alive=alive, retires=retires, request=request, entered=(first, second)):
                self.assertEqual(tuple(map(bool, plan_notices.wages_sentences(pay_of(held.values)))), said)
            seen.add(said)
        self.assertEqual(len(seen), 4)
        for prior in (None, 0):
            held = saver(prior)
            self.assertEqual(plan_notices.wages_estimates(pay_of(held.values)), int(statuses(held)[0].endswith(ESTIMATED)))

    def test_where_it_is_shown(self) -> None:
        """Each sentence stands beside its row before any calculation, and both on the three report pages and in the count."""
        build = chain.now('formulas')
        beside = build[input_order.SHEET]
        self.assertEqual([beside[f'H{input_order.ROWS[row]}'][''] for row in (PRIMARY_PRIOR, SPOUSE_PRIOR)], ['Inputs!F157', 'Inputs!G157'])
        for sheet, cell in (('Summary', 'B14'), ('Annual Detail', 'B4'), ('Risk Results', 'B5')):
            self.assertIn('Inputs!$B$160', build[sheet][cell][''])
        self.assertIn('&" "&B157', build['Inputs']['F160'][''])
        self.assertIn('Inputs!C160', beside['A3'][''])
        self.assertIn(',C157', build['Inputs']['C160'][''])
        for place, text in plan_notices.cells().items():
            if text.startswith('='):
                self.assertEqual(build['Inputs'][place][''], text[1:])
                self.assertLessEqual(max(map(len, re.findall(r'"([^"]*)"', text)), default=0), 255)

    def test_the_longest_notices_fit(self) -> None:
        """Every combination of notes is shown in full or counted with each row named, and fits each page with the page's own words."""
        self.assertEqual({entry for entry, _, _ in plan_notices.NOTES}, set(longest_notes()), 'A note needs its longest text here.')
        shown = []
        for notes, used, expected in combinations():
            self.assertEqual(plan_notices.report_text(notes, used), expected)
            shown.append(expected)
        self.assertEqual((len(shown), sum(text.endswith('.') and 'notes apply' in text for text in shown)), (64, 57))
        # Two ordinary notes are both shown.
        pair_of = {143: 'HSA coverage type is not entered. This plan assumes self-only coverage for your HSA, 2027-2035.', PRIMARY_PRIOR: YOURS.format('80,000')}
        shown.append(plan_notices.report_text(pair_of, 2))
        self.assertEqual(shown[-1], ' '.join(pair_of.values()))
        # One note alone is never counted. A text of the full room, in the longest ordinary words, fits too.
        self.assertLessEqual(max(map(len, longest_notes().values())), plan_notices.REPORT_ROOM)
        shown.append(' '.join(['contributions'] * 18)[:plan_notices.REPORT_ROOM])
        build, book = chain.now('formulas'), load_workbook(gate.authored())
        for name, (cell, columns, own, filled) in PAGES.items():
            with self.subTest(page=name):
                sheet = book[name]
                self.assertIn(f'{cell}:{columns[-1]}{cell[1:]}', {str(merged) for merged in sheet.merged_cells.ranges})
                self.assertIn(plan_notices.on_report(), build[name][cell][''])
                for words in own.split('|'):
                    self.assertTrue(words == '{}' or words in build[name][cell][''], words)
                room = int(sum(sheet.column_dimensions[column].width for column in columns))
                lines = max(len(textwrap.wrap(f"{own.replace('|', '').format(filled)} {text}".strip(), room)) for text in shown)
                self.assertGreaterEqual(sheet.row_dimensions[int(cell[1:])].height, lines * LINE, f'{lines} lines')
                # No more than that: a plan without a note has no large empty row.
                self.assertLess(sheet.row_dimensions[int(cell[1:])].height, (lines + 1) * LINE)
        summary = book['Summary']
        first = summary.row_breaks.brk[0].id
        self.assertLessEqual(sum(summary.row_dimensions[row].height for row in range(1, first + 1)), PAGE)


class Written(unittest.TestCase):
    """The ledger field the unit fills, in the Python view."""

    def test_the_field_is_written(self) -> None:
        """Every plan year shows its threshold, whatever the age, in work and after it."""
        self.assertFalse(FILLED & set(ledger.STAGED))
        for held in (h41.earner(36, 98_325, 0), saver(None, 61, r10=62)):
            self.assertEqual([h41.plan(held).ledger(THRESHOLD, year) for year in range(2026, 2031)], [None, *[155_000] * 4])
        # 1.04, 1.0816 and 1.124864 times 155,000.
        self.assertEqual([h41.plan(saver(None, r14=0.04)).ledger(THRESHOLD, year) for year in range(2027, 2031)], [155_000, 160_000, 165_000, 170_000])


def cases() -> dict[str, PlanInputs]:
    """Return the plans both engines price: each worked case, blanks and entries of each person, survivors, prices and recorded plans."""
    return {
        'h44-at': saver(155_000), 'h44-cent-over': saver(155_000.01), 'h44-blank': saver(None, r14=0.04), 'h44-zero': saver(0),
        'h44-rises': saver(150_000, salary=160_000), 'h44-falls': saver(200_000, r13=-0.2, r14=0.02),
        'h44-joint': pair(180_000, 100_000, r14=0.025), 'h44-joint-blank': pair(None, None, (55, 60), 240_000.37, 80_000.11, r126=0.6, r14=0.0196),
        'h44-joint-spouse-blank': pair(0, None, (55, 60), 400_000, r126=0.35), 'h44-joint-primary-blank': pair(None, 170_000, (61, 58), r126=0.65),
        'h44-one-earner': pair(None, 0, r11=1, r14=0.03), 'h44-survivor': pair(0, 0, (55, 55), 200_000, 40_000, r126=0.6, r54=55),
        'h44-first-year-alone': pair(None, None, (55, 60), 200_000, 40_000, r126=0.6, r54=54), 'h44-under-50': pair(None, None, (48, 49)),
        'h44-idle': saver(None, request=0), 'h44-retires': saver(None, 62, r10=64, r14=0.03, r33=70_000),
        'h44-prices-fall': saver(None, r14=-0.1), 'h44-within': saver(None, 61, 98_325.37, 30_000, r14=0.025),
        'h44-sells': saver(None, salary=160_000, r14=0.025, r36=140_000, r25=800_000, r51=200_000),
        **{name: python_baseline_model.inputs(baseline.read(name)) for name in ('audit-claim-employed62', 'x-fl-joint-hsa-limit-aca', 'texas-example')},
    }


class SavedPlan(unittest.TestCase):
    """The Python reader of a saved workbook."""

    def test_a_year_whose_catch_up_must_be_roth_is_read(self) -> None:
        """A saved engine run without that catch-up is read, by an entry, by the plan's own wages and by the estimate for a blank."""
        column = h41.SAVED_COLUMN
        saver = {8: 1972, 10: 65, h41.REQUEST: 60_000}
        # At 55 in 2027. Wages of 160,000 before stop the first catch-up only: 120,000 a year is below every threshold.
        entered = {**saver, h41.SALARY: 120_000, PRIMARY_PRIOR: 160_000}
        for entries, saved in ((entered, [25_500, 34_500, 35_000]), ({**saver, h41.SALARY: 200_000}, [25_500, 26_000, 26_500])):
            with self.subTest(entries=entries):
                found, read = h41.read_back(entries)
                self.assertEqual([year.projection[column] for year in read.years], [found.ledger(h41.SAVED, year) for year in c1.years(found)])
                self.assertEqual([year.projection[column] for year in read.years[:3]], saved)
        with self.assertRaisesRegex(ScenarioError, f'^Projection!{column}6: saved calculation differs'):
            h41.read_back(entered, {'Projection': {f'{column}6': 33_500}})


class InCalc(written_rows.LedgerInCalc):
    """The rule in the VBA engine, the check of its sheet reader and the formulas of the notice, in LibreOffice."""

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every ledger value of each case is Python's by hex, with the unused rows filled in and the new field written."""
        number = written_rows.NAMES.index(THRESHOLD) + 1
        for name, held in cases().items():
            joint = c1.JOINT_ENTRIES if held.values[137] == 'Joint' else {}
            entries = {row: value for row, value in {**c1.STAGED_ENTRIES, **joint}.items() if row not in ASKED}
            with self.subTest(name=name):
                found = self.compare(name, h5b.changed(held, entries), (None,))
                self.assertIn(number, {key[3] for key in found})

    def test_the_sheet_reader_names_the_cell(self) -> None:
        """The workbook's reader stops on a figure or on wages that cannot be used, in Python's words, and takes the example with a blank."""
        probes = [reader.Probe(f'{cell}-{figure}', 'Tax_Tables', {cell: figure}, f'Tax_Tables!{cell} {said}', f'Tax_Tables!{cell} {said}')
                  for cell, figure, said in UNUSABLE if not isinstance(figure, str)]
        probes += [reader.Probe(f'text-{cell}', 'Tax_Tables', {cell: '155000'}, '', f'Expected a number at Tax_Tables!{cell}') for cell in (FIGURE, STEP)]
        probes += [reader.Probe(f'first-of-{number}', 'Tax_Tables', dict(figures), said, said) for number, (figures, said) in enumerate(FIRST_OF)]
        probes += [reader.plan(f'wages-{value}', {f'D{PRIMARY_PRIOR}': value}, '', ASKED[PRIMARY_PRIOR]) for value in ('much', -1, 1e13)]
        probes.append(reader.plan('spouse-wages', {**h41_couple(), f'D{SPOUSE_PRIOR}': -1}, '', ASKED[SPOUSE_PRIOR]))
        live.exercise(engine_candidate_workbook.candidate(), self.folder.parent / 'refused', cases=probes)

    def test_the_formulas_agree_with_python(self) -> None:
        """The cells of the build give each notice, its count and the check of both rows as Python does, and no notice for a wrong entry."""
        assert parity.SOFFICE is not None
        build, book = chain.now('formulas')['Inputs'], Workbook()
        plans = [*((changes, told(yours, theirs)) for changes, yours, theirs in TOLD), *((changes, told(None, None)) for changes in BROKEN)]
        for number, (changes, _) in enumerate(plans):
            sheet = book.create_sheet(f'Told {number}')
            for row, value in {**PAY, **changes}.items():
                sheet[f'B{row}'] = '=""' if value in (None, '') else value
            for cell in ('D157', 'E157', 'F157', 'G157', 'B157', 'C157'):
                sheet[cell] = f'={build[cell][""]}'
        checks = [(who, row, value) for who in ('Single', 'Joint') for row in ASKED
                  for value in (None, 0, 155_000, 1e12, 'much', '120000', -0.01, 1e12 + 1, '=1/0')]
        for number, (who, row, value) in enumerate(checks):
            sheet = book.create_sheet(f'Check {number}')
            sheet['B137'], sheet['B4'] = who, 1
            sheet[f'D{row}'], sheet[f'B{row}'] = '=""' if value is None else value, f'=INDEX($D{row}:$F{row},1,$B$4)'
            sheet[f'I{row}'] = f'={build[f"I{row}"][""]}'
        source, target = self.folder.parent / 'notices.xlsx', self.folder.parent / 'calculated-notices'
        book.save(source)
        target.mkdir()
        found = load_workbook(recalculate(source, target, self.folder.parent / 'notice-profile', parity.SOFFICE, 120), data_only=True)
        for number, (changes, (first, second, both, count)) in enumerate(plans):
            with self.subTest(changes=changes):
                sheet = found[f'Told {number}']
                self.assertEqual([sheet[cell].value or '' for cell in ('F157', 'G157', 'B157')], [first, second, both])
                self.assertEqual(sheet['C157'].value, count)
        for number, (who, row, value) in enumerate(checks):
            with self.subTest(who=who, row=row, value=value):
                refused = value in WRONG_WAGES + ('=1/0',) and not (who == 'Single' and row == SPOUSE_PRIOR)
                self.assertEqual(found[f'Check {number}'][f'I{row}'].value, ASKED[row] if refused else 'OK')


def h41_couple() -> dict[str, Any]:
    """Return the entries that make the example a couple with two earners, by cell of Inputs."""
    return {'D137': 'Joint', f'D{h41.EARNERS}': 2, f'D{h41.SHARE}': 0.5}


class Movement(chain.ChainTests):
    """What the unit moves: no figure of a recorded plan. It fills one field, and five plans say that they use an estimate."""

    TASK = 'cp5-h4-4'
    FACTS = frozenset(('contribution_limits',))
    FILLED = FILLED | set(h41.STATUS)
    EDITS = {
        'formulas': {
            'Annual Detail': ('B4',), 'Risk Results': ('B5',), 'Summary': ('B14',), 'Plan Inputs': ('A3', 'H38', 'H39'),
            'Inputs': tuple(f'{column}157' for column in 'BCDEFG')},
        'literals': {
            'Inputs': ('A157', 'G152', 'G153'), 'Plan Inputs': ('G38', 'G39', 'H38', 'H39'), 'Tax_Tables': ('A426',), 'Year_Policy': ('ET3',)},
        'looks': dict.fromkeys(('Annual Detail', 'Risk Results', 'Summary', 'Year_Policy'), ('sheetData',)),
        'modules': {
            'EngineFactFields': ('(end)',),
            'EngineFacts': ('(declarations)', '(order)', 'ContributionLimits', 'FirstYearPriorWages', 'OwnerSaving', 'OwnerSavings',
                            'PriorWages', 'SavingStatus'),
            'EngineKernel': ('EngineKernel_Policy',),
            'EngineLedger': ('DecisionRows', 'EngineLedger_PolicyRow'),
            'EngineSheetRead': ('ReadBaseArea',),
            'EngineWriter': ('ReportText',)},
    }
    UNUSED = tuple(name for name in h41.Movement.UNUSED if name not in ('primary_prior_sponsor_wages', 'spouse_prior_sponsor_wages'))
    # Someone of 50 or over saves in the first plan year with no wages entered. None asks for more than the limit without a catch-up.
    ESTIMATES: Mapping[str, tuple[str, ...]] = {
        'audit-claim-employed62': (h41.STATUS[0],), 'x-tx-single-late-open': (h41.STATUS[0],), 'x-fl-joint-sepp-spouse-owner': (h41.STATUS[0],),
        'x-ks-joint-save-cobra-sell': h41.STATUS, 'x-fl-joint-hsa-limit-aca': (h41.STATUS[0],)}

    def test_chain_is_the_engine_now(self) -> None:
        """(a, b) The base and every unit's moves are, by hex, what this tree gives in every population."""
        self.hold_the_engine()

    def test_only_the_named_plans_move(self) -> None:
        """(c) No plan moves. Exactly this fact and these fields do."""
        self.hold_the_named_plans()

    def test_only_these_plans_use_an_estimate(self) -> None:
        """Of the recorded plans exactly these say so, in the first plan year alone, and none has a catch-up that must be Roth."""
        told_: dict[str, tuple[str, ...]] = {}
        for population in ('households', 'added'):
            for name in chain.names(population):
                found = chain.priced(population, name)
                said = {(year, field): found.ledger(field, year) for year in c1.years(found) for field in h41.STATUS}
                self.assertFalse([place for place, text in said.items() if text.startswith(ROTH)], name)
                if estimates := [place for place, text in said.items() if text.endswith(ESTIMATED)]:
                    self.assertEqual({year for year, _ in estimates}, {found.opening + 1}, name)
                    self.assertEqual({said[place] for place in estimates}, {WITHIN_ESTIMATED}, name)
                    told_[name] = tuple(field for _, field in estimates)
        self.assertEqual(told_, self.ESTIMATES)

    def test_unused_inputs_change_no_figure(self) -> None:
        """(f) An input or law block no rule uses yet gives the same figures blank and with a value."""
        self.hold_the_unused_inputs()

    def test_only_the_named_edits(self) -> None:
        """(g) The cells and VBA procedures that change are those typed here."""
        self.hold_the_named_edits()

    def test_the_new_field_is_the_reference(self) -> None:
        """In every year of every recorded plan the threshold, the saving and its status are the reference's."""
        compared = 0
        for population in ('households', 'added'):
            for name in chain.names(population):
                found = chain.priced(population, name)
                held = found.model.plan_inputs
                if not held.conventions.real_wage_growth and name != 'texas-example':
                    self.assertEqual(h41.off(held, found), {}, name)
                for year in c1.years(found):
                    compared += 1
                    self.assertEqual(found.ledger(THRESHOLD, year), float(h41.limits(held.values, found.opening, year).roth_wage_threshold))
        self.assertGreater(compared, 2_000)

    def test_the_example_keeps_every_result(self) -> None:
        """No scenario of the example moves, in its base plan or in its market trials: only the new field is filled."""
        for name in h41.READINGS:
            with self.subTest(reading=name):
                entry = self._moved()['readings'][name]
                self.assertEqual(entry['status'], 'words')
                self.assertEqual({field.removeprefix('view.') for field in entry['fields']} - FILLED, set())


if __name__ == '__main__':
    unittest.main()
