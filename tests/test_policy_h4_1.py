"""Task cp5-h4-1: 401(k) saving before tax stops at the yearly limit of each person.

The rule, for an owner under 50 in a year: what is saved is the least of the person's pay, the person's part of the request
and the limit, 25,500 in 2027. From 2028 on the limit is an estimate that follows the price index of the year over that of
2027, in whole steps of 500, and never falls. With two earners the share of row 126 splits pay and request. What was asked for
and could be paid but is above the limit is the excess: it stays in pay, is taxed, and then pays spending or is saved.
Owners of 50 and over have a larger limit, which task cp5-h4-2 adds. Until then the older rule, with no limit, holds for them.

``Rule`` holds that in the Python engine against ``reference/contributions.py`` and the hand figures of
``reference/worked_cases.json``. ``Table`` holds the figures on ``Tax_Tables`` and what is refused, ``Written`` the ledger
fields the unit fills, ``SavedPlan`` the reader of a saved workbook, ``InCalc`` the VBA engine and ``Movement`` what the unit moves.
"""
from __future__ import annotations

import itertools
import json
import re
import unittest
from collections.abc import Mapping
from contextlib import closing
from dataclasses import replace
from fractions import Fraction
from pathlib import Path
from types import MappingProxyType
from typing import Any

from openpyxl import load_workbook

import cp4_gate as gate
import engine_candidate_workbook
import engine_fixture as fixture
import engine_parity as parity
import engine_year_opening as opening
import fund_overlay
import input_order
import law_sources
import policy_moves as chain
import python_baseline as baseline
import python_baseline_model
import reader_refusal_census_cases as reader
import reader_refusal_census_live as live
import test_policy_c1 as c1
import test_policy_h5b as h5b
import test_written_rows as written_rows
from contribution_policy import published_limits
from parity_fields import LEDGER_FIELDS, fields_digest
from policy_reference import LAW, contributions
from risk_engine import facts, ledger, scenario
from risk_engine.plan_inputs import PlanInputs, ScenarioError, _Book, load_plan_inputs

HAND = json.loads((Path(__file__).parent / 'reference' / 'worked_cases.json').read_text(encoding='utf-8'))
SAVED, TAX = 'projection.deferrals_401k', 'projection.federal_ordinary_tax'
EXCESS = ('projection.deferral_excess_primary', 'projection.deferral_excess_spouse')
STATUS = ('projection.contribution_status_primary', 'projection.contribution_status_spouse')
SALE = 'projection.taxable_withdrawal'
LIMIT, BASE_YEAR = 'year_policy.deferral_limit', 'year_policy.contribution_limits_base_year'
FILLED = frozenset((*EXCESS, *STATUS, LIMIT, BASE_YEAR))
ROOT = Path(__file__).resolve().parents[1]
NOT_SAVING, WITHIN, ABOVE = 'Not saving', 'Within limits', 'Above the limit'
# Since cp5-h4-4 a catch-up of someone with high wages in the year before must be Roth, and a blank for those wages is estimated.
ROTH, ESTIMATED = 'Catch-up must be Roth', ' (wages estimated)'
PRIOR_WAGES = (152, 153)
EARNERS, SALARY, GROWTH, INFLATION, REQUEST, SHARE = 11, 12, 13, 14, 32, 126
FIGURE, STEP = 'C413', 'B421'
CATCH_UP_AGE = 50
HALF_CENT = Fraction(1, 200)
# A limit that no request reaches: with it the plan follows the rule before this unit.
NO_LIMIT = 1e12
KERNEL_REASON = 'A contribution limit and its step on Tax_Tables must be numbers above 0.'


def earner(age: int, salary: float, request: float, inflation: float = 0, **changes: Any) -> PlanInputs:
    """Return a Texas household that works through 2030, whose primary is ``age`` in 2027 and who asks to save ``request`` a year.

    Nobody had wages from this employer in 2026, unless ``changes`` says so. A Single plan holds no entry of a spouse.
    """
    before = {row: changes.pop(f'r{row}', 0) for row in PRIOR_WAGES}
    held = c1.household(2027 - age, **{'r31': 0, 'r10': age + 10, 'r12': salary, 'r32': request, 'r36': 40_000, 'r14': inflation,
                                       'r53': age + 3, **changes})
    return h5b.changed(held, before if held.values[137] == 'Joint' else {**before, PRIOR_WAGES[1]: None})


def couple(age: int, spouse: int, salary: float, request: float, inflation: float = 0, share: float = 0.5, **changes: Any) -> PlanInputs:
    """Return such a couple with two earners. ``salary`` and ``request`` are of both together."""
    return earner(age, salary, request, inflation, **{'r9': spouse - 1, 'r11': 2, 'r126': share, 'r54': 110, **c1.JOINT, **changes})


def with_sources(held: PlanInputs, figures: Mapping[str, Any]) -> PlanInputs:
    """Return a household with some figures of the law blocks replaced."""
    return replace(held, sources=MappingProxyType({**held.sources, **figures}))


def plan(held: PlanInputs) -> chain.Priced:
    """Price a household."""
    return chain.price(c1.model(held))


def words(found: chain.Priced, year: int = 2027, person: int = 0) -> str:
    """Write a year of the only saver as the hand figures do: saved / excess."""
    assert found.ledger(EXCESS[1 - person], year) == 0
    return f'{round(found.ledger(SAVED, year), 6):g} / {round(found.ledger(EXCESS[person], year), 6):g}'


def by_owner(held: PlanInputs, year: int = 2027) -> str:
    """Write what each person saves and what of the request is above the limit, as the hand figures do."""
    fact = next(period for period in facts.plan_facts(held).years if period.year == year)
    found = plan(held)
    return ', '.join(f'{saved:g} / {found.ledger(field, year):g}' for saved, field in zip(fact.deferral_by_owner, EXCESS, strict=True))


def limits(values: Mapping[int, Any], opening_year: int, year: int) -> contributions.Limits:
    """Return the limits of a plan year by the reference, each year's from the one before it."""
    found = None
    for each in range(opening_year + 1, year + 1):
        found = contributions.limits(LAW, (1 + Fraction(values[INFLATION])) ** (each - 2027), found)
    assert found is not None
    return found


def prior_wages(values: Mapping[int, Any], opening_year: int, year: int) -> list[tuple[Fraction, bool]]:
    """Return each person's wages of the year before a plan year, and whether they are an estimate, by the reference."""
    before = year - 1 - opening_year
    alone = values[137] == 'Single' or before > 0 and int(values[8]) + before > values[54]
    share = Fraction(values[SHARE]) if not alone and values[EARNERS] == 2 else Fraction(1)
    if before:
        wages = Fraction(values[SALARY]) * (1 + Fraction(values[GROWTH])) ** before
        return [(own, False) for own in contributions.owner_split(wages, share, True)]
    typed = [values.get(row) for row in PRIOR_WAGES]
    return [contributions.first_year_prior_wages(None if own is None else Fraction(own), Fraction(values[SALARY]), part)
            for own, part in zip(typed, (share, 1 - share), strict=True)]


def saving_status(age: int, saved: Fraction, excess: Fraction, prior: tuple[Fraction, bool], now: contributions.Limits) -> str:
    """Say how a person's saving stands to the limits, in the words typed above."""
    if not saved and excess <= HALF_CENT:
        return NOT_SAVING
    wages, estimated = prior
    says = WITHIN if excess <= HALF_CENT else ROTH if age >= CATCH_UP_AGE and wages > now.roth_wage_threshold else ABOVE
    return says + (ESTIMATED if estimated and age >= CATCH_UP_AGE else '')


def reference(values: Mapping[int, Any], found: Any, year: int, interim: bool = False) -> dict[str, Any]:
    """Return a year's 401(k) saving by the independent reference, from the entries alone.

    ``interim`` gives what this unit recorded before cp5-h4-2: no limit for an owner of 50 or over.
    """
    step = year - found.opening
    age, spouse = int(values[8]) + step, int(values[9]) + step
    alone = values[137] == 'Single' or age > values[54]
    works = int(age < values[10])
    wages = Fraction(values[SALARY]) * (1 + Fraction(values[GROWTH])) ** step * works
    request = Fraction(values[REQUEST]) * (1 + Fraction(values[INFLATION])) ** step * works
    now = limits(values, found.opening, year)
    split = [contributions.owner_split(total, Fraction(values[SHARE]), not alone and values[EARNERS] == 2) for total in (wages, request)]
    saved, excess, status = Fraction(0), [], []
    for own, prior, pay, asked in zip((age, spouse), prior_wages(values, found.opening, year), *split, strict=True):
        if interim and own >= CATCH_UP_AGE:
            kept, over = min(pay, asked), Fraction(0)
        else:
            kept, over = contributions.deferral(LAW, now, own, pay, asked, prior[0])
        saved += kept
        excess.append(float(over))
        status.append(saving_status(own, kept, over, prior, now))
    return {SAVED: float(saved), **dict(zip(EXCESS, excess, strict=True)), **dict(zip(STATUS, status, strict=True)),
            LIMIT: float(now.deferral), BASE_YEAR: 2027.0}


def off(held: PlanInputs, found: chain.Priced, interim: bool = False) -> dict[tuple[int, str], tuple[Any, Any]]:
    """Name each figure of a plan that is not the reference's."""
    wrong = {}
    for year in c1.years(found):
        for field, figure in reference(held.values, found, year, interim).items():
            shown = found.ledger(field, year)
            if shown != figure if isinstance(figure, str) else shown is None or abs(shown - figure) > 1e-9 * max(1, abs(figure)):
                wrong[year, field] = shown, figure
    return wrong


class Rule(unittest.TestCase):
    """What a person saves and what stays in pay, in the Python engine."""

    def test_limit_edges(self) -> None:
        """A request under, at and over the limit, and wages below the request, which are no excess."""
        for label, salary, request in (('age_36', 98_325, 30_750), ('at_the_limit', 98_325, 25_500), ('one_over', 98_325, 25_501),
                                       ('wages_below_request', 20_000, 25_000)):
            with self.subTest(case=label):
                found = plan(earner(36, salary, request))
                self.assertEqual(words(found), HAND[f'h41.{label}'])
                self.assertEqual(found.ledger(STATUS[0], 2027), ABOVE if label in ('age_36', 'one_over') else WITHIN)
        # Pay below the limit with a request above it: no more than the pay is saved, and nothing is above the limit.
        self.assertEqual(words(plan(earner(36, 25_500, 90_000))), '25500 / 0')
        self.assertEqual(words(plan(earner(36, 25_501, 90_000))), '25500 / 1')

    def test_index_steps(self) -> None:
        """The limit rises in whole steps of 500 with prices since 2027, and never falls. The request rises with prices too."""
        for growth in ('1.02', '1.0196', '1.025', '1.1'):
            with self.subTest(growth=growth):
                expected = float(HAND[f'h41.limits_at_{growth}'].split()[0])
                held = earner(36, 200_000, 60_000)
                years = facts.plan_facts(held, (0.0, float(growth) - 1, 0.0, 0.0)).years
                self.assertEqual([year.contribution_limits.deferral for year in years], [25_500, *[expected] * 3])
                self.assertEqual([year.deferral for year in years], [25_500, *[expected] * 3])
        years = facts.plan_facts(earner(36, 200_000, 60_000), (0.0, 0.02, 0.9 / 1.02 - 1, 0.0)).years
        self.assertEqual([year.contribution_limits.deferral for year in years], [25_500, *[float(HAND['h41.limits_do_not_fall'])] * 3])
        # Prices that fall from the first year on keep the published figure.
        found = plan(earner(36, 200_000, 60_000, -0.1))
        self.assertEqual({found.ledger(LIMIT, year) for year in c1.years(found)}, {25_500})
        # A plan that opens in 2028 has the figure of its years, not that of its first year.
        held = earner(36, 200_000, 60_000, 0.05)
        later = replace(held, values=MappingProxyType({**held.values, 130: 2028, 140: 2027, 141: 2028}))
        self.assertEqual(facts.plan_facts(later).years[0].contribution_limits.deferral,
                         contributions.limits(LAW, Fraction('1.05') ** 2).deferral)

    def test_two_earners(self) -> None:
        """Each person has a limit of their own on their own share of pay and request. One earner, and a survivor, has it all."""
        self.assertEqual(by_owner(couple(40, 40, 300_000, 60_000)), HAND['h41.joint_each'])
        self.assertEqual(plan(couple(40, 40, 300_000, 60_000)).ledger(SAVED, 2027), 51_000)
        self.assertEqual(by_owner(couple(40, 40, 200_000, 50_000, share=0.875)), '25500 / 18250, 6250 / 0')
        self.assertEqual(by_owner(couple(40, 40, 200_000, 60_000, r11=1)), '25500 / 34500, 0 / 0')
        self.assertEqual(by_owner(couple(40, 40, 200_000, 60_000, share=0)), '0 / 0, 25500 / 34500')
        # The primary outlives the spouse from 2029 on, still at work.
        held = couple(40, 40, 200_000, 60_000, share=0.25, r54=41)
        self.assertEqual([by_owner(held, year) for year in (2028, 2029)], ['15000 / 0, 25500 / 19500', '25500 / 34500, 0 / 0'])
        found = plan(held)
        self.assertEqual([[found.ledger(field, year) for field in STATUS] for year in (2028, 2029)], [[WITHIN, ABOVE], [ABOVE, NOT_SAVING]])

    def test_dust_is_not_above_the_limit(self) -> None:
        """What the split of a request leaves in the last bits is no excess. A cent above the limit is one."""
        found = plan(couple(40, 40, 150_000, 37_500, share=0.68))
        self.assertTrue(0 < found.ledger(EXCESS[0], 2027) < 1e-9)
        self.assertEqual([found.ledger(field, 2027) for field in STATUS], [WITHIN, WITHIN])
        self.assertEqual(plan(earner(40, 150_000, 25_500.01)).ledger(STATUS[0], 2027), ABOVE)

    def test_excess_is_taxed_pay(self) -> None:
        """A request above the limit gives the very plan of a request at the limit: the rest is pay, taxed, spent or saved."""
        found = plan(earner(36, 98_325, 30_750))
        self.assertEqual(f'{found.ledger(TAX, 2027):.0f}', HAND['h41.age_36.federal'])
        # The recorded plans that ask for 51,250 and 30,750 in 2027: saving, tax on pay and interest, and the smallest sale that pays the year.
        # The first asks for 15,375 of HSA saving too, of which 4,500 is made since task cp5-h4-5.
        for name, figures in (('audit-age-excess', (25_500, 5_967.17, 4_632)), ('audit-edge-pay', (25_500, 6_950.68, 1_127))):
            recorded = plan(python_baseline_model.inputs(baseline.read(name)))
            self.assertEqual(tuple(round(recorded.ledger(field, 2027), 2) for field in (SAVED, TAX, SALE)), figures)
        cases = {'saves': earner(36, 98_325, 30_750), 'both': couple(40, 40, 300_000, 60_000)}
        # Spending of 95,000 needs brokerage sales in every year: the smallest sale is that of the plan with the request at the limit.
        cases['sells'] = earner(36, 98_325, 60_000, r36=95_000, r25=400_000, r51=100_000)
        for name, held in cases.items():
            with self.subTest(case=name):
                people = 2 if held.values[137] == 'Joint' else 1
                over, at = plan(held), plan(h5b.changed(held, {REQUEST: 25_500 * people}))
                self.assertEqual({place for place, value in over.view.values.items() if value != at.view.values[place]},
                                 {('Projection', year - 2021, ledger.BY_NAME[field].column) for year in c1.years(over)
                                  for field in (*EXCESS[:people], *STATUS[:people])})
        self.assertGreater(min(plan(cases['sells']).ledger(SALE, year) for year in range(2027, 2031)), 1_000)

    def test_no_cap_is_bit_for_bit(self) -> None:
        """Where no limit binds every figure is the one without a limit, by hex."""
        for name in ('texas-example', 'mo-joint', 'x-fl-joint-sepp-spouse-owner', 'x-ks-joint-save-cobra-sell', 'audit-claim-employed62'):
            held = python_baseline_model.inputs(baseline.read(name))
            with self.subTest(plan=name):
                now, free = plan(held), plan(with_sources(held, {FIGURE: NO_LIMIT}))
                self.assertEqual(now.figures, free.figures)
                self.assertEqual({now.ledger(field, year) for field in EXCESS for year in c1.years(now)}, {0})
        for salary, request, share in itertools.product((0, 0.1, 33_333.33, 98_325), (0, 0.3, 7_777.77, 25_499.99), (0.3, 0.7)):
            held = couple(40, 40, salary, request, 0.025, share)
            for period in facts.plan_facts(held).years:
                self.assertEqual(period.deferral, min(max(0, period.wages), request * period.cpi))

    def test_every_kind_of_household(self) -> None:
        """Ages under 50, pay, requests, shares, deaths and prices together: every year is the reference's."""
        above = 0
        for age, salary, request, inflation in itertools.product((30, 44), (60_000, 180_000), (20_000, 70_000), (-0.01, 0.025, 0.06)):
            for held in (earner(age, salary, request, inflation, r13=0.01), couple(age, age - 5, salary, request, inflation, 0.35),
                         couple(age, 40, salary, request, inflation, 0.8, r54=age + 1), couple(age, 60, salary, request, inflation, r11=1)):
                with self.subTest(age=age, salary=salary, request=request, inflation=inflation, household=held.values[137]):
                    found = plan(held)
                    self.assertEqual(off(held, found), {})
                    above += sum(found.ledger(field, 2027) > 0 for field in EXCESS)
        self.assertGreater(above, 40)


# Figures no limit can be worked out from, and what is said after the name of the cell.
MISSING, NOT_POSITIVE = 'needs a number.', 'needs a number above 0.'
UNUSABLE: tuple[tuple[str, Any, str], ...] = tuple(
    (cell, value, said) for cell in (FIGURE, STEP) for value, said in ((None, MISSING), ('25500', MISSING), (0, NOT_POSITIVE), (-500, NOT_POSITIVE)))


# Entries of a couple with two earners that are out of their range, with what the Python reader says. Without a wrong entry the
# workbook takes the couple.
EARNING_COUPLE: Mapping[str, Any] = {'D137': 'Joint', f'D{EARNERS}': 2, f'D{SHARE}': 1}
ENTRY_PROBES = (
    reader.plan('couple', {**EARNING_COUPLE}, '', reader.VALID),
    reader.plan('earners-3', {**EARNING_COUPLE, f'D{EARNERS}': 3}, f'Inputs!B{EARNERS}: {reader.INTEGER}'),
    reader.plan('earners-0', {**EARNING_COUPLE, f'D{EARNERS}': 0}, f'Inputs!B{EARNERS}: {reader.INTEGER}'),
    reader.plan('request-below-0', {**EARNING_COUPLE, f'D{REQUEST}': -1}, f'Inputs!B{REQUEST}: expected a nonnegative amount.'),
    reader.plan('share-above-1', {**EARNING_COUPLE, f'D{SHARE}': 1.01}, f'Inputs!B{SHARE}: {reader.RANGE}'),
    reader.plan('share-below-0', {**EARNING_COUPLE, f'D{SHARE}': -0.01}, f'Inputs!B{SHARE}: {reader.RANGE}'),
)


class Table(unittest.TestCase):
    """The figures on ``Tax_Tables`` and what is said of an entry that cannot be used."""

    def test_the_figures_are_the_published_ones(self) -> None:
        """The block holds the figures that the contribution policy keeps in cents, and says how it is used."""
        block = law_sources.BLOCKS['contribution_limits']
        self.assertEqual((block.figures['B413'], block.figures[FIGURE]), tuple(published_limits(year).elective_deferral_cents / 100 for year in (2026, 2027)))
        self.assertEqual(block.status, law_sources.USED)
        note = block.notes[0]
        for said in ('2027 column', 'After 2027 the plan estimates', 'inflation'):
            self.assertIn(said, note)
        self.assertNotIn('no rule checks', note)

    def test_a_figure_that_cannot_be_used_is_refused(self) -> None:
        """A blank, a text and a figure that is not above 0 stop every plan and name the cell, with a saver or without one."""
        for held in (earner(36, 98_325, 30_750), c1.household(1960)):
            for cell, figure, said in UNUSABLE:
                with self.subTest(cell=cell, figure=figure), self.assertRaisesRegex(ValueError, f'^{re.escape(f"Tax_Tables!{cell} {said}")}$'):
                    c1.model(with_sources(held, {cell: figure}))

    def test_a_limit_out_of_range_is_refused(self) -> None:
        """A limit that prices take out of the range of a number stops the plan and names the year."""
        with self.assertRaisesRegex(ValueError, r'^The contribution limits cannot be represented in 2028\.$'):
            c1.model(with_sources(earner(36, 98_325, 30_750, -0.5), {FIGURE: 1e308, STEP: 1e-10}))

    def test_the_reference_figures_change_nothing(self) -> None:
        """No year reads the 2026 column, and it may be blank."""
        held = earner(36, 98_325, 30_750, 0.025)
        for figure in (None, 1.0):
            self.assertEqual(plan(with_sources(held, {'B413': figure})).view.values, plan(held).view.values)

    def test_the_split_of_a_couple_is_checked(self) -> None:
        """The rows that now decide on money for a working couple refuse a blank, a text and an entry out of range by their cell."""
        couple_entries = {8: 1987, 9: 1987, 10: 60, 53: 70, 54: 90, 137: 'Joint', EARNERS: 2, SALARY: 300_000, REQUEST: 60_000, SHARE: 0.5}
        self.assertEqual(h5b.said(couple_entries), '')
        for row, wrong in ((EARNERS, (None, 'two', 0, 3, 1.5, True)), (REQUEST, (None, 'much', -1, True)), (SHARE, (None, 'half', -0.01, 1.01, True))):
            for value in wrong:
                with self.subTest(row=row, value=value), self.assertRaises(ScenarioError) as refused:
                    h5b.entered({**couple_entries, row: value})
                self.assertRegex(str(refused.exception), rf'{re.escape(h5b.place(row))}\b|Inputs![BD]{row}\b')
        for probe in ENTRY_PROBES:
            with self.subTest(probe=probe.name):
                try:
                    load_plan_inputs(gate.authored(), overrides={input_order.SHEET: {'B4': 1, **probe.edits}})
                    said = ''
                except ScenarioError as refusal:
                    said = str(refusal)
                self.assertEqual(said, probe.python)

    def test_one_earner_is_the_primary(self) -> None:
        """With one earner the plan takes the primary, and the entry that is advised for a spouse who alone works gives the spouse's limit."""
        said = ('With one wage earner the plan takes that person to be you. If only your spouse works, enter 2 earners and a primary '
                'share of 0%.')
        for name in ('docs/model-methods.md', 'docs/input-reference.md', 'changes/cp5-h4-1.changed.md'):
            with self.subTest(file=name):
                self.assertEqual((ROOT / name).read_text(encoding='utf-8').count(said), 1)
        self.assertIn(said, gate.found_build()['literals'][input_order.SHEET][f'G{input_order.ROWS[EARNERS]}'])
        self.assertEqual(by_owner(couple(45, 61, 200_000, 60_000, r11=1)), '25500 / 34500, 0 / 0')
        self.assertEqual(by_owner(couple(61, 45, 200_000, 60_000, share=0)), '0 / 0, 25500 / 34500')


class Written(unittest.TestCase):
    """The six ledger fields the unit fills, in the Python view."""

    def test_the_fields_are_written(self) -> None:
        """Each working year has the excess and the status of each person. The opening row and a retired year save nothing."""
        self.assertFalse(FILLED & set(ledger.STAGED))
        found = plan(couple(40, 40, 200_000, 40_000, share=0.75, r10=42))
        self.assertEqual([[found.ledger(field, year) for field in (*EXCESS, *STATUS)] for year in range(2026, 2031)],
                         [[0, 0, NOT_SAVING, NOT_SAVING], [4_500, 0, ABOVE, WITHIN], [4_500, 0, ABOVE, WITHIN],
                          [0, 0, NOT_SAVING, NOT_SAVING], [0, 0, NOT_SAVING, NOT_SAVING]])
        self.assertEqual([(found.ledger(LIMIT, year), found.ledger(BASE_YEAR, year)) for year in range(2027, 2031)], [(25_500, 2027)] * 4)
        idle = plan(earner(36, 98_325, 0))
        self.assertEqual({(idle.ledger(EXCESS[0], year), idle.ledger(STATUS[0], year)) for year in range(2026, 2031)}, {(0, NOT_SAVING)})


# The five sheets of an annual plan that the reader of a saved workbook checks.
SAVED_SHEETS = ('Projection', 'Cash_Flow', 'Healthcare', 'Roth_Access', 'Checks')
SAVED_COLUMN = ledger.BY_NAME[SAVED].column


def as_saved(found: chain.Priced) -> dict[str, dict[str, Any]]:
    """Lay a priced plan out as the values an engine run leaves on those sheets."""
    sheets: dict[str, dict[str, Any]] = {name: {} for name in SAVED_SHEETS}
    for (sheet, row, column), value in found.view.values.items():
        if sheet in sheets:
            sheets[sheet][f'{column}{row}'] = value
    return sheets


def read_back(entries: Mapping[int, Any], changes: Mapping[str, Mapping[str, Any]] = MappingProxyType({}),
              figures: Mapping[str, Any] = MappingProxyType({})) -> tuple[chain.Priced, scenario.Scenario]:
    """Price the example with some entries, save it as the engine does and read that workbook.

    ``changes`` replaces saved cells by sheet, and ``figures`` replaces cells of ``Tax_Tables`` after the run. The saved returns
    and yields are those of the published workbook's five asset classes, so the build holds them as funds.
    """
    laid: dict[str, Any] = {'B4': 1}
    for row, value in entries.items():
        cell = gate.entry_cell(row, 1)
        assert cell is not None
        laid[cell[1]] = value
    classes = fund_overlay.with_classes({input_order.SHEET: laid})
    held = load_plan_inputs(gate.authored(), overrides=classes)
    found = plan(held)
    active = {f'B{row}': '' if value is None else value for row, value in held.values.items()} | {'B70': len(c1.years(found)) + 1}
    saved = {name: {**cells, **changes.get(name, {})} for name, cells in as_saved(found).items()}
    with (closing(load_workbook(gate.authored(), read_only=True)) as raw,
          closing(load_workbook(baseline.published_workbook(), read_only=True, data_only=True)) as cached):
        return found, scenario._read(_Book(raw, {**classes, law_sources.SHEET: figures}),
                                     _Book(cached, {'Inputs': active, **saved}), '0' * 64, native_state_runtime=True)


class SavedPlan(unittest.TestCase):
    """The Python reader of a saved workbook, which works the first cells of each year out again."""

    def test_a_capped_year_is_read(self) -> None:
        """A saved engine run with a request above the limit is read, and a saved figure that is not the plan's is refused."""
        entries = {REQUEST: 60_000}
        found, read = read_back(entries)
        self.assertEqual([year.projection[SAVED_COLUMN] for year in read.years], [found.ledger(SAVED, year) for year in c1.years(found)])
        self.assertEqual(read.years[0].projection[SAVED_COLUMN], 25_500)
        for figure in (61_500, 25_501):
            with self.subTest(figure=figure), self.assertRaisesRegex(ScenarioError, f'^Projection!{SAVED_COLUMN}6: saved calculation differs'):
                read_back(entries, {'Projection': {f'{SAVED_COLUMN}6': figure}})

    def test_an_older_layout_keeps_its_rule(self) -> None:
        """A year of a v1.7.0 workbook is held to the request, with no limit, and a year of the engine is not."""
        held = h5b.entered({REQUEST: 60_000})
        free, capped = (as_saved(plan(each)) for each in (with_sources(held, {FIGURE: NO_LIMIT}), held))
        inputs = {**held.values}

        def check(saved: Mapping[str, Mapping[str, Any]]) -> None:
            """Check the first plan year of the saved sheets as a layout with no engine."""
            rows = [{ledger_cell.rstrip('6'): value for ledger_cell, value in saved[name].items() if re.fullmatch('[A-Z]+6', ledger_cell)}
                    for name in SAVED_SHEETS]
            scenario._validate_year(6, *rows, inputs, held.one_offs, held.conventions.real_wage_growth)

        self.assertAlmostEqual(free['Projection'][f'{SAVED_COLUMN}6'], 61_500, 6)
        check(free)
        with self.assertRaisesRegex(ScenarioError, 'saved calculation differs'):
            check(capped)

    def test_a_limit_that_cannot_be_used_is_named(self) -> None:
        """A saved engine workbook whose limit is blank is refused by the cell of the limit, not as a workbook to recalculate."""
        with self.assertRaisesRegex(ScenarioError, r'^Tax_Tables!C413 needs a number\.$'):
            read_back({}, figures={FIGURE: None})


def cases() -> dict[str, PlanInputs]:
    """Return the plans both engines price: each worked case, the index, the split, a survivor, sales and the recorded plans that move."""
    return {
        'h41-over': earner(36, 98_325, 30_750), 'h41-at': earner(36, 98_325, 25_500), 'h41-one-over': earner(36, 98_325, 25_501),
        'h41-low-pay': earner(36, 20_000, 25_000), 'h41-joint': couple(40, 40, 300_000, 60_000),
        'h41-joint-share': couple(44, 39, 180_000.37, 70_000.11, 0.0196, 0.35), 'h41-one-earner': couple(40, 60, 200_000, 60_000, 0.02, r11=1),
        'h41-survivor': couple(40, 40, 200_000, 60_000, 0.1, 0.25, r54=41), 'h41-prices-fall': earner(36, 200_000, 60_000, -0.1),
        'h41-idle': earner(36, 98_325, 0, 0.025), 'h41-dust': couple(40, 40, 150_000, 37_500, share=0.68),
        'h41-cent': earner(40, 150_000, 25_500.01), 'h41-retires': earner(47, 98_325, 40_000, 0.03, r10=49),
        'h41-sells': earner(36, 98_325, 60_000, 0.025, r36=95_000, r25=400_000, r51=100_000),
        **{name: python_baseline_model.inputs(baseline.read(name)) for name in ('audit-age-excess', 'audit-edge-pay', 'texas-example')},
    }


class InCalc(written_rows.LedgerInCalc):
    """The rule in the VBA engine and the check of its sheet reader, in LibreOffice."""

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every ledger value of each case is Python's by hex, with the unused rows filled in and the six new fields written."""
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
        probes.append(reader.Probe('text', 'Tax_Tables', {FIGURE: '25500'}, '', f'Expected a number at Tax_Tables!{FIGURE}'))
        live.exercise(engine_candidate_workbook.candidate(), self.folder.parent / 'refused', cases=probes)

    def test_the_workbook_refuses_entries_out_of_range(self) -> None:
        """The workbook stops on each wrong entry of a couple's earners, request and share, and takes the same couple without it."""
        live.exercise(engine_candidate_workbook.candidate(), self.folder.parent / 'entries', cases=ENTRY_PROBES)

    def test_the_kernel_refuses_the_same_figures(self) -> None:
        """Given such a figure without the reader, the kernel stops too, in words that name no cell, and writes no ledger."""
        held = earner(36, 98_325, 30_750)
        base = opening.run_household('h41-refused', held)
        blank = 'A law cell that must be a number is not one.'
        # The last one has a limit and the step wrong. Every limit is checked before the step.
        for figures, reason in (({FIGURE: None}, blank), ({STEP: None}, blank), ({FIGURE: 0.0}, KERNEL_REASON), ({STEP: -500.0}, KERNEL_REASON),
                                ({'C415': 0.0, STEP: None}, KERNEL_REASON)):
            with self.subTest(figures=figures):
                opening.write_supplied(self.folder, replace(base, inputs=with_sources(held, figures)), (None,))
                fixture.write_manifest(self.folder, fixture.Manifest(
                    'ledger', fields_digest(LEDGER_FIELDS), {'households': 1, 'years': len(base.opened)}))
                for name in ('actual_ledger.txt', 'answered.txt'):
                    (self.folder / name).unlink(missing_ok=True)
                result = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run', {parity.FOLDER_VARIABLE: str(self.folder)},
                                          done=self.folder / 'done.txt', started=self.folder / 'started.txt', limit=600)
                self.assertEqual(result.status, 'failed', result)
                self.assertIn(reason, result.detail)
                self.assertFalse((self.folder / 'actual_ledger.txt').exists())


MOVED_PLANS = ('audit-age-excess', 'audit-edge-pay')
READINGS = ('1', '2', '3', '2 on detailed healthcare')


class Movement(chain.ChainTests):
    """What the unit moves, held to the figures typed here and to the reference."""

    TASK = 'cp5-h4-1'
    MOVED = {
        'households': dict.fromkeys(MOVED_PLANS, 2027),
        'price_paths': dict.fromkeys(MOVED_PLANS),
        'checks': dict.fromkeys(('age/excess', 'edge/pay')),
    }
    # Both people are 36 in 2027 and ask for 50,000 and 30,000 in prices of 2026, with inflation of 2.5%.
    # More taxed pay in 2027 makes the smallest sale that pays the year smaller: it was all of 20,000, and 5,290.
    CAUSES = (
        chain.Cause('households', 'audit-age-excess', 'The limit of 2027', 2027,
                    {EXCESS[0]: 25_750, EXCESS[1]: 0, LIMIT: 25_500, SALE: 14_170}),
        chain.Cause('households', 'audit-edge-pay', 'The limit of 2027', 2027,
                    {EXCESS[0]: 5_250, EXCESS[1]: 0, LIMIT: 25_500, SALE: 1_127}),
        # 1.025 ** 13 is 1.3785: 25,500 rises by 19 steps of 500. The request is 30,000 x 1.025 ** 14.
        chain.Cause('households', 'audit-edge-pay', 'The last year under 50', 2040, {EXCESS[0]: 7_389.21, LIMIT: 35_000}))
    FACTS = frozenset(('deferral', 'cash_income', 'deferral_by_owner', 'contribution_limits'))
    # More pay is taxed, so the incomes that later surcharges test move too in both plans.
    FILLED = FILLED | {h5b.TESTED, h5b.TIERS[0]}
    EDITS = {
        'literals': {'Inputs': ('G32',), 'Plan Inputs': ('G32',), 'Projection': ('CI3', 'CJ3', 'CN3', 'CO3'), 'Tax_Tables': ('A426', 'B411'), 'Year_Policy': ('EP3', 'EX3')},
        'looks': {'Projection': ('sheetData',), 'Year_Policy': ('sheetData',)},
        'modules': {
            'EngineFactFields': ('(end)',),
            'EngineFacts': ('(declarations)', '(order)', 'ContributionLimits', 'EngineFacts_Year', 'OwnerSaving', 'OwnerSavings', 'PrepareFacts',
                            'SavingStatus', 'YearCells', 'YearFacts'),
            'EngineKernel': ('EngineKernel_Policy',),
            'EngineLedger': ('DecisionRows', 'EngineLedger_PathInputs', 'EngineLedger_PolicyRow', 'OpeningRow', 'PostedAmounts', 'RowKinds'),
            'EngineLedgerFields': ('EngineLedgerFields_BlankStaged',),
            'EngineSheetRead': ('(order)', 'CheckDivisor', 'CheckPositive', 'CheckStartFigures', 'ReadBaseArea', 'ReadLiterals'),
            'EngineWriter': ('ReportText',)},
    }
    UNUSED = tuple(name for name in h5b.Movement.UNUSED if name != 'contribution_limits')

    def reference(self, plan: chain.Recorded, year: int) -> Mapping[str, float]:
        """The excess of each person and the limit of a year by the reference, with no limit yet from 50 on. The record holds no saving."""
        found = reference(plan.inputs.values, plan, year, interim=True)
        return {field: found[field] for field in (*EXCESS, LIMIT, BASE_YEAR)}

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
        """(e) In every year of both plans the excess and the limit are the reference's, and the year's cash adds up."""
        self.hold_the_reference()

    def test_unused_inputs_change_no_figure(self) -> None:
        """(f) An input or law block no rule uses yet gives the same figures blank and with a value."""
        self.hold_the_unused_inputs()

    def test_only_the_named_edits(self) -> None:
        """(g) The cells and VBA procedures that change are those typed here."""
        self.hold_the_named_edits()

    def test_the_example_keeps_every_result(self) -> None:
        """No scenario of the example moves, in its base plan or in its market trials: only the new fields are filled."""
        for name in READINGS:
            with self.subTest(reading=name):
                entry = self._moved()['readings'][name]
                self.assertEqual(entry['status'], 'words')
                self.assertEqual({field.removeprefix('view.') for field in entry['fields']} - FILLED, set())


if __name__ == '__main__':
    unittest.main()
