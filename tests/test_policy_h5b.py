"""Task cp5-h5b: the Medicare surcharge of a year is tested on the return of two years earlier, in both healthcare modes.

With yearly budgets everyone alive of 65 or more in a retired year has Medicare. Plan years 1 and 2 test the entered returns
of the year before the opening year and of the opening year, by their own income and filing status. From year 3 on the plan's
own settled year is tested: its AGI plus tax-exempt interest, never an income tried on the way. A return that is needed and
missing is refused by the cell a person sees; it is never estimated and never read as 0. An entered 0 is an income of 0.

``Rule`` holds that in the Python engine against ``reference/medicare.py`` and the hand figures of
``reference/worked_cases.json``. ``Entries`` holds what the two readers and the engine say of the past returns, ``Written``
the two ledger fields the unit fills, ``InCalc`` the VBA engine and the workbook's own check, and ``Movement`` what moves.
"""
from __future__ import annotations

import itertools
import json
import unittest
from collections.abc import Mapping, Sequence
from dataclasses import replace
from fractions import Fraction
from pathlib import Path
from tempfile import TemporaryDirectory
from types import MappingProxyType
from typing import Any

from openpyxl import Workbook, load_workbook

import cp4_gate as gate
import engine_fixture as fixture
import engine_parity as parity
import engine_year_opening as opening
import input_order
import policy_moves as chain
import python_baseline as baseline
import python_baseline_model
import saved_ledger
import test_policy_c1 as c1
import test_policy_h5a as h5a
import test_written_rows as written_rows
from parity_fields import LEDGER_FIELDS, fields_digest
from policy_reference import LAW, medicare
from risk_engine import conversion, facts, ledger
from risk_engine.market import PathSpec, path_model
from risk_engine.plan_inputs import PlanInputs, ScenarioError, load_plan_inputs
from vba_modules import ENGINE
from workbook_recalc import recalculate

HAND = json.loads((Path(__file__).parent / 'reference' / 'worked_cases.json').read_text(encoding='utf-8'))
SURCHARGE, SHOWN, TIERS = h5a.SURCHARGE, h5a.SHOWN, h5a.TIERS
TESTED, SOURCE = 'projection.surcharge_magi_used', 'projection.surcharge_lookback_status'
AGI, RMD = 'projection.federal_agi', 'projection.rmd_required'
FILLED = frozenset((TESTED, SOURCE))
MODE, HOUSEHOLD, RETIRES = 101, 137, 10
FIRST_INCOME, SECOND_INCOME, FIRST_STATUS, SECOND_STATUS, FIRST_YEAR, SECOND_YEAR = 122, 123, 138, 139, 140, 141
HISTORY_ROWS = (FIRST_STATUS, FIRST_YEAR, FIRST_INCOME, SECOND_STATUS, SECOND_YEAR, SECOND_INCOME)
JOINT = c1.JOINT
JOINT_RETURNS: Mapping[str, Any] = {'r138': 'MFJ', 'r139': 'MFJ'}


def budget(first: float = 0, second: float = 0, **changes: Any) -> PlanInputs:
    """Return a retired Single of 67 in 2027 on yearly budgets, with no prices to follow. The two incomes are of 2025 and 2026."""
    return c1.household(1960, **{'r31': 0, 'r53': 70, 'r122': first, 'r123': second, 'r138': 'Single', 'r139': 'Single', 'r140': 2025,
                                 'r141': 2026, **changes})


def changed(held: PlanInputs, values: Mapping[int, Any]) -> PlanInputs:
    """Return a household with some entries as a reader never gives them, to ask the engine itself."""
    return replace(held, values=MappingProxyType({**held.values, **values}))


def surcharges(held: PlanInputs) -> dict[int, float]:
    """Return a plan's surcharge by year, to the cent."""
    found = h5a.plan(held)
    return {year: h5a.dollars(found, year) for year in c1.years(found)}


def reference(values: Mapping[int, Any], found: Any, year: int) -> dict[str, Any]:
    """Return who is covered, the income tested and the surcharge of a year by the independent reference.

    The returns are the two entered ones and, for each settled plan year, the AGI the ledger shows plus the entered
    tax-exempt interest. With costs by person the start ages of rows 104 and 105 say who is covered.
    """
    first, step = found.opening, year - found.opening
    income, own = h5a.people(values, first, year)
    if values[MODE] == 0:
        ages = [int(values[8]) + step, *([int(values[9]) + step] if income == 'mfj' else [])]
        assert medicare.covered(LAW, ages, ages[0] >= values[RETIRES]) == sum(own)
    if not any(own):
        return {SURCHARGE: 0.0, SHOWN: 0.0, TIERS[0]: 0.0, TIERS[1]: 0.0, TESTED: 0.0, SOURCE: 'Not covered'}
    kinds = {'MFJ': 'mfj', 'Single': 'single'}
    returns: dict[int, tuple[Fraction | None, str]] = {
        first - 1 + place: (Fraction(values[FIRST_INCOME + place]), kinds[values[FIRST_STATUS + place] or 'MFJ']) for place in (0, 1)
        if step <= 2 and values[FIRST_INCOME + place] >= 0}
    if step > 2:
        exempt = Fraction(values[46]) * (1 + Fraction(values[14])) ** (step - 2)
        returns[year - 2] = Fraction(found.ledger(AGI, year - 2)) + exempt, h5a.people(values, first, year - 2)[0]
    asked, status = medicare.tested(LAW, returns, year)
    f = h5a.growth(values, year)
    tier = medicare.tier(medicare.floors(LAW, status, f), asked)
    paid = float(medicare.surcharge(LAW, status, asked, sum(own), f))
    return {SURCHARGE: paid, SHOWN: paid, TIERS[0]: float(tier * own[0]), TIERS[1]: float(tier * own[1]), TESTED: float(asked),
            SOURCE: 'Entered return' if step <= 2 else 'Plan year'}


class Rule(unittest.TestCase):
    """The return that is tested and who is covered, in the Python engine."""

    def hold(self, held: PlanInputs) -> int:
        """Every year of a plan is the reference's. Return the number of years with a surcharge."""
        found, wrong = h5a.plan(held), {}
        for year in c1.years(found):
            for field, figure in reference(held.values, found, year).items():
                shown = found.ledger(field, year)
                if shown != figure if isinstance(figure, str) else shown is None or abs(shown - figure) > 1e-9 * max(1, abs(figure)):
                    wrong[year, field] = shown, figure
        self.assertEqual(wrong, {})
        return sum(found.ledger(SURCHARGE, year) > 0 for year in c1.years(found))

    def test_the_income_of_two_years_before(self) -> None:
        """Incomes of 140,500, 90,000 and 300,000 in 2025, 2026 and 2027 set the surcharges of 2027, 2028 and 2029, in that order."""
        held = budget(140_500, 90_000, r52=300_000, r87=67, r88=67)
        found = surcharges(held)
        self.assertEqual([found[year] for year in (2027, 2028, 2029)],
                         [float(HAND[f'h5b.changing_income.{year}']) for year in (2027, 2028, 2029)])
        self.hold(held)
        couple = {'r9': 66, **JOINT, **JOINT_RETURNS}
        for income in (220_000, 230_000):
            with self.subTest(income=income):
                self.assertEqual(surcharges(budget(income, **couple))[2027], float(HAND[f'h5b.joint_two_covered.{income}']))

    def test_missing_history_refused(self) -> None:
        """A plan with someone on Medicare in year 1 or 2 stops when that return has no income or no status, in both modes."""
        cases = [(1, FIRST_INCOME, -1), (1, FIRST_INCOME, None), (1, FIRST_STATUS, None), (1, FIRST_STATUS, ''),
                 (2, SECOND_INCOME, -1), (2, SECOND_INCOME, None), (2, SECOND_STATUS, None)]
        self.assertEqual(HAND['h5b.missing'], 'refused')
        for held in (budget(140_500, 90_000), h5a.insured(140_500, 90_000)):
            for number, row, value in cases:
                with self.subTest(mode=held.values[MODE], row=row, value=value), self.assertRaisesRegex(
                        ValueError, f'^Someone has Medicare in plan year {number}[.] .*Inputs rows {FIRST_INCOME - 1 + number} and '):
                    facts.plan_facts(changed(held, {row: value}))
        # Two people on Medicare need a joint return.
        with self.assertRaisesRegex(ValueError, 'plan year 1'):
            facts.plan_facts(changed(budget(r9=66, **JOINT, **JOINT_RETURNS), {FIRST_STATUS: 'Single'}))

    def test_confirmed_zero(self) -> None:
        """An entered 0 is an income of 0: the plan has a result and no surcharge in its first two years."""
        found = h5a.plan(budget(0, 0))
        self.assertEqual([h5a.dollars(found, year) for year in (2027, 2028)], [float(HAND['h5b.confirmed_zero'])] * 2)
        self.assertEqual([(found.ledger(TESTED, year), found.ledger(SOURCE, year)) for year in (2027, 2028)], [(0, 'Entered return')] * 2)

    def test_survivor_uses_joint_return(self) -> None:
        """The spouse dies at the end of 2027, with 140,500 each year. The survivor has the joint floors in 2028 and 2029, not in 2030."""
        held = budget(140_500, 140_500, r52=140_500, r37=140_500, r87=0, r88=125, r9=66, r54=67, **JOINT, **JOINT_RETURNS)
        found = h5a.plan(held)
        self.assertEqual([found.ledger('projection.filing_status', year) for year in (2027, 2028)], ['MFJ', 'Single'])
        self.assertEqual([h5a.dollars(found, year) for year in range(2027, 2031)],
                         [float(HAND[f'h5b.survivor.{year}']) for year in range(2027, 2031)])
        self.assertEqual(found.ledger(TIERS[1], 2030), 0)
        self.hold(held)

    def test_trial_draw_never_read(self) -> None:
        """A year that searches for its draw hands on the income it settled on, with the tax-exempt interest, and no other."""
        held = budget(0, 0, r26=3_000_000, r37=190_000, r46=4_000, r89=1, r47=20_000, r50=125, r14=0.025, r53=75)
        found = h5a.plan(held)
        drawn = 0
        for year in range(2027, 2031):
            settled = found.ledger(AGI, year) + 4_000 * 1.025 ** (year - 2026)
            with self.subTest(year=year):
                self.assertGreater(found.ledger('funding_detail.passes', year), 0)
                self.assertGreater(found.ledger('funding_detail.selected_draw', year), 100_000)
                self.assertAlmostEqual(found.ledger(TESTED, year + 2), settled, delta=1e-6)
                drawn += found.ledger(TIERS[0], year + 2) > 0
        self.assertGreater(drawn, 0)
        self.hold(held)

    def test_nobody_covered(self) -> None:
        """Missing returns stop nobody who has no Medicare in the first two years. Each case of coverage has the count typed by hand."""
        cases = ({'r8': 63}, {'r8': 64}, {'r8': 65, 'r9': 63, **JOINT}, {'r8': 65, 'r9': 64, **JOINT}, {'r8': 64, 'r10': 67})
        counts = []
        for case in cases:
            entries = {'r10': case['r8'], **JOINT_RETURNS, **case} if 'r137' in case else {'r10': case['r8'], **case}
            held = budget(**{'r53': 75, 'r12': 0, **entries})
            period = facts.plan_facts(held).years[0]
            counts.append(period.legacy_irmaa_count)
            missing = {FIRST_INCOME: -1, FIRST_STATUS: None, FIRST_YEAR: None}
            with self.subTest(case=case):
                if counts[-1]:
                    self.assertRaises(ValueError, facts.plan_facts, changed(held, missing))
                else:
                    found = h5a.plan(changed(held, missing))
                    self.assertEqual((found.ledger(SURCHARGE, 2027), found.ledger(SOURCE, 2027)), (0, 'Not covered'))
        self.assertEqual(' '.join(map(str, counts)), HAND['h5b.covered'])
        # Retired and 65 in the second year only: the first return is not needed and the second is.
        held = budget(**{'r8': 63, 'r10': 63, 'r53': 70})
        both = {row: None for row in (FIRST_STATUS, SECOND_STATUS, FIRST_YEAR, SECOND_YEAR)}
        self.assertEqual(h5a.plan(changed(held, {FIRST_INCOME: -1, FIRST_STATUS: None})).ledger(SOURCE, 2028), 'Entered return')
        self.assertRaisesRegex(ValueError, 'plan year 2', facts.plan_facts, changed(held, {FIRST_INCOME: -1, SECOND_INCOME: -1, **both}))

    def test_an_rmd_sets_the_surcharge_two_years_later(self) -> None:
        """H7 with H5b: a first required withdrawal of 2027 raises the surcharge of 2029, and never that of its own year."""
        held = c1.household(1954, **{'r31': 0, 'r26': 5_000_000, 'r53': 80, 'r67': 73, 'r122': 0, 'r123': 0, 'r138': 'Single', 'r139': 'Single',
                                     'r140': 2025, 'r141': 2026})
        found = h5a.plan(held)
        self.assertAlmostEqual(found.ledger(RMD, 2027), 5_000_000 / 26.5, delta=1)
        self.assertEqual((h5a.dollars(found, 2027), h5a.dollars(found, 2028)), (0, 0))
        self.assertGreater(h5a.dollars(found, 2029), 1_000)
        self.assertAlmostEqual(found.ledger(TESTED, 2029), found.ledger(AGI, 2027), delta=1e-9)
        self.hold(held)

    def test_both_modes_test_one_return(self) -> None:
        """A couple with costs by person and one on yearly budgets test the same incomes on the same returns in the first two years."""
        returns = {'r9': 66, 'r138': 'MFJ', 'r139': 'MFJ', **JOINT}
        for first, second in ((230_000, 220_000), (220_000, 300_000), (760_000, 0)):
            with self.subTest(first=first, second=second):
                simple, detailed = (h5a.plan(held) for held in (budget(first, second, **returns), h5a.couple(first, second, 0)))
                for field in (TESTED, SOURCE, *TIERS, SURCHARGE):
                    self.assertEqual([simple.ledger(field, year) for year in (2027, 2028)],
                                     [detailed.ledger(field, year) for year in (2027, 2028)])

    def test_every_kind_of_household(self) -> None:
        """Ages, profiles, deaths and incomes together: every year is the reference's."""
        paid = 0
        for age, spouse, death, income in itertools.product((62, 64, 66), (0, 61, 66), (0, 1), (90_000, 180_000, 600_000)):
            if death and not spouse:
                continue
            rows = {'r9': spouse, 'r54': age + 2 if death else 100, **JOINT, **JOINT_RETURNS} if spouse else {}
            with self.subTest(age=age, spouse=spouse, death=death, income=income):
                paid += self.hold(budget(income, income / 2, **{'r8': age, 'r10': 63, 'r53': age + 8, 'r52': income, 'r87': 0, 'r88': 125,
                                                               'r46': 3_000, 'r14': 0.03, 'r12': 10_000, 'r36': 5_000, **rows}))
        self.assertGreater(paid, 100)

    def test_no_view_changes_the_lookback(self) -> None:
        """The conversion comparison leaves the plan as it was, and a market path tests its own settled years after the two entered ones."""
        held = budget(140_500, 90_000, r26=2_000_000, r37=120_000, r53=73)
        model = c1.model(held)
        before = chain.price(model).figures
        conversion.compare(conversion.opening_of(model))
        self.assertEqual(chain.price(model).figures, before)
        years = model.ages
        tape = tuple((0.05, 0.3 if place == 0 else -0.1, 0.0, 0.0) for place, _ in enumerate(years))
        run = path_model(held, PathSpec(1, tape, (0.02,) * len(years), years[-1], 0.0, False))
        found = run.run(tape, audit=True).years
        self.assertEqual([year.audit['Healthcare']['L'] for year in found[:2]], [1_189.20, 0])
        for year, later in zip(found, found[2:], strict=False):
            self.assertAlmostEqual(run.periods[later.age - found[0].age].surcharge.amounts[
                medicare.tier([Fraction(floor) for floor in run.periods[later.age - found[0].age].surcharge.single],
                              Fraction(year.audit['Projection']['AK']))], later.audit['Healthcare']['L'], delta=1e-9)


def place(row: int) -> str:
    """Name the cell a person fills for a row, in the first scenario."""
    return f'{input_order.SHEET}!D{input_order.ROWS[row]}'


def entered(values: Mapping[int, Any]) -> PlanInputs:
    """Read the first scenario of the build with some rows of Plan Inputs typed in."""
    laid: dict[str, Any] = {'B4': 1}
    for row, value in values.items():
        cell = gate.entry_cell(row, 1)
        assert cell is not None
        laid[cell[1]] = value
    return load_plan_inputs(gate.authored(), overrides={input_order.SHEET: laid})


def said(values: Mapping[int, Any]) -> str:
    """Return what the reader says of such a plan: the refusal, or nothing."""
    try:
        entered(values)
    except ScenarioError as refused:
        return str(refused)
    return ''


# A retired Single of 67 and a retired couple of 67 and 67 in 2027, both complete, by Inputs row. Rows 8 and 9 hold birth years.
PERSON: Mapping[int, Any] = {8: 1960, RETIRES: 60, 53: 95, 67: 73, HOUSEHOLD: 'Single', MODE: 0, FIRST_STATUS: 'Single', FIRST_YEAR: 2025,
                             FIRST_INCOME: 140_500, SECOND_STATUS: 'Single', SECOND_YEAR: 2026, SECOND_INCOME: 90_000}
PAIR: Mapping[int, Any] = {**PERSON, 9: 1960, 54: 90, 149: 1, HOUSEHOLD: 'Joint', FIRST_STATUS: 'MFJ', SECOND_STATUS: 'MFJ'}
STATUS_ASKED, JOINT_ASKED = 'Enter MFJ (married filing jointly) or Single', 'Two covered people need joint return information'
INCOME_ASKED, YEAR_ASKED = 'Enter Medicare income', 'Enter the matching tax year'
BEFORE, OPENING = 'return before the opening year', 'opening-year return'
WHICH: Mapping[int, str] = {**dict.fromkeys((FIRST_STATUS, FIRST_YEAR, FIRST_INCOME), BEFORE),
                            **dict.fromkeys((SECOND_STATUS, SECOND_YEAR, SECOND_INCOME), OPENING)}
# The visible row of each entry, typed by hand.
LINES: Mapping[int, int] = {FIRST_STATUS: 47, FIRST_YEAR: 48, FIRST_INCOME: 49, SECOND_STATUS: 50, SECOND_YEAR: 51, SECOND_INCOME: 52}
WRONG: Mapping[str, tuple[Any, ...]] = {
    STATUS_ASKED: (None, '', 'mfj', 'Joint', 1, True), INCOME_ASKED: (None, '', -1, -0.01, '140500', True), YEAR_ASKED: (None, '', 2024, 2027, '2025', True)}


def refused(row: int, asked: str) -> str:
    """Write the refusal of a past return's entry as a person reads it."""
    return f'{input_order.SHEET}!D{LINES[row]}: {asked} for the {WHICH[row]} on {input_order.SHEET} row {LINES[row]}.'


def entry_cases() -> list[tuple[dict[int, Any], str]]:
    """Return entries of the past returns and what is said of each: nothing for one that is accepted."""
    asked = {**dict.fromkeys((FIRST_STATUS, SECOND_STATUS), STATUS_ASKED), **dict.fromkeys((FIRST_INCOME, SECOND_INCOME), INCOME_ASKED),
             **dict.fromkeys((FIRST_YEAR, SECOND_YEAR), YEAR_ASKED)}
    found: list[tuple[dict[int, Any], str]] = []
    for mode in (0, 1):
        # Costs by person ask for Medicare's own entries, too: a start age of 65 with a plan and its premiums.
        detailed = {MODE: mode, **({102: 3, 104: 65, 106: 0, 108: 0} if mode else {})}
        plain = {**PERSON, **detailed}
        found.append((plain, ''))
        found.append(({**plain, FIRST_INCOME: 0, SECOND_INCOME: 0}, ''))
        found.append(({**plain, FIRST_STATUS: 'MFJ'}, ''))
        found += [({**plain, row: value}, refused(row, what)) for row, what in asked.items() for value in WRONG[what]
                  if not (row == SECOND_YEAR and value == 2027)]
        found.append(({**plain, SECOND_YEAR: 2025}, refused(SECOND_YEAR, YEAR_ASKED)))
        # The first missing entry in the order of the rows a person reads: status, then income, then year.
        found.append(({**plain, **dict.fromkeys(HISTORY_ROWS)}, refused(FIRST_STATUS, STATUS_ASKED)))
        # 64 in 2027 and 65 in 2028: only the opening year's return is needed, whatever the other rows hold.
        later = {**plain, 8: 1963, RETIRES: 60, 67: 75, FIRST_STATUS: 'no', FIRST_YEAR: None, FIRST_INCOME: -5}
        found.append((later, ''))
        found.append(({**later, SECOND_INCOME: None}, refused(SECOND_INCOME, INCOME_ASKED)))
        # Nobody has Medicare in the first two years: nothing is asked for.
        found.append(({**plain, 8: 1964, 67: 75, **dict.fromkeys(HISTORY_ROWS)}, ''))
        couple = {**PAIR, **detailed, **({103: 3, 105: 65, 107: 0, 109: 0} if mode else {})}
        found.append((couple, ''))
        found.append(({**couple, FIRST_STATUS: 'Single'}, refused(FIRST_STATUS, JOINT_ASKED)))
        found.append(({**couple, SECOND_STATUS: 'Single'}, refused(SECOND_STATUS, JOINT_ASKED)))
        found.append(({**couple, 9: 1970, FIRST_STATUS: 'Single'}, ''))
    # Still at work in both years, on yearly budgets: no Medicare, so no return.
    found.append(({**PERSON, RETIRES: 70, **dict.fromkeys(HISTORY_ROWS)}, ''))
    return found


# 66 in 2026 with a last age of 67. The plan tests the return of 2025 alone; the market run's longest lives test that of 2026, too.
SHORT: Mapping[int, Any] = {**PERSON, 53: 67, SECOND_STATUS: None, SECOND_YEAR: None, SECOND_INCOME: None}


class Entries(unittest.TestCase):
    """What is said of the past returns on Plan Inputs."""

    def test_each_entry_is_refused_by_its_cell(self) -> None:
        """A blank, a text, a wrong number, status or year stops the plan in both modes, and the visible cell is named."""
        self.assertEqual({row: input_order.ROWS[row] for row in LINES}, LINES)
        accepted = 0
        for case, reason in entry_cases():
            with self.subTest(case=case):
                self.assertEqual(said(case), reason)
                accepted += not reason
        self.assertGreaterEqual(accepted, 13)
        found = entered(PERSON).values
        self.assertEqual([found[row] for row in HISTORY_ROWS], ['Single', 2025, 140_500, 'Single', 2026, 90_000])

    def test_an_unused_return_is_not_read(self) -> None:
        """What a return holds that nobody needs changes no input."""
        young = {**PERSON, 8: 1964, 67: 75}
        self.assertEqual(entered(young), entered({**young, **dict.fromkeys(HISTORY_ROWS)}))
        self.assertEqual([entered(young).values[row] for row in HISTORY_ROWS], [None, None, -1] * 2)

    def test_an_older_workbook_names_its_own_cells(self) -> None:
        """A workbook of the v1.7.0 layout is held to the same rule by the names of its own rows."""
        record = baseline.read('ks-single')
        self.assertEqual(saved_ledger.refusal(record), 'Plan Inputs!F103: Enter MFJ (married filing jointly) or Single for the return '
                                                       'before the opening year on Plan Inputs row 103.')
        held = saved_ledger.plan_inputs(record).values
        self.assertEqual([held[row] for row in HISTORY_ROWS], ['Single', 2025, 0, 'Single', 2026, 0])

    def test_a_return_only_the_market_run_needs(self) -> None:
        """Python refuses the whole plan for it. ``InCalc`` holds the workbook, which stops the market run alone."""
        self.assertEqual(said(SHORT), refused(SECOND_STATUS, STATUS_ASKED))
        self.assertEqual(said({**PERSON, 53: 67}), '')

    def test_a_confirmed_zero_replaces_no_entry(self) -> None:
        """A recorded plan that holds any of the six cells of its past returns is not read as its twin of 0."""
        plan = baseline.read('ks-single')['entered']['overrides']
        self.assertEqual(saved_ledger.confirmed_zero(plan)[input_order.SHEET][input_order.V1_ENTRIES['F138']], 'Single')
        for row, value in ((FIRST_INCOME, 50_000), (FIRST_STATUS, 'Single'), (FIRST_YEAR, 2025), (SECOND_INCOME, 0), (SECOND_STATUS, 'MFJ'),
                           (SECOND_YEAR, 2026)):
            with self.subTest(row=row):
                held = {**plan[input_order.SHEET], input_order.V1_ENTRIES[f'F{row}']: value}
                with self.assertRaisesRegex(ValueError, f'^Inputs!F{row} already holds '):
                    saved_ledger.confirmed_zero({**plan, input_order.SHEET: held})

    def test_the_rows_say_when_they_are_needed(self) -> None:
        """The notes of the six rows and of the check name both modes."""
        literals = chain.now('literals')
        for row, line in LINES.items():
            with self.subTest(row=row):
                note = literals[input_order.SHEET][f'G{line}']['']
                self.assertIn('Needed only when someone has Medicare in the first two plan years.', note)
                self.assertIn('With yearly budgets that is anyone retired and 65 or over.', note)
        self.assertIn('in either healthcare mode', literals['Inputs']['G142'][''])


class Written(unittest.TestCase):
    """The two ledger fields the unit fills, in the Python view."""

    def test_the_fields_are_written(self) -> None:
        """Every year says which income is tested and where it is from. The opening row and a year with nobody covered hold 0."""
        self.assertFalse(FILLED & set(ledger.STAGED))
        found = h5a.plan(budget(140_500, 90_000, r52=60_000, r37=60_000, r87=0, r88=125))
        self.assertEqual([(found.ledger(TESTED, year), found.ledger(SOURCE, year)) for year in range(2026, 2031)],
                         [(0, 'Opening balances'), (140_500, 'Entered return'), (90_000, 'Entered return'), (60_000, 'Plan year'),
                          (60_000, 'Plan year')])
        young = h5a.plan(budget(r8=60, r10=60, r53=66))
        self.assertEqual([young.ledger(SOURCE, year) for year in range(2027, 2033)], ['Not covered'] * 4 + ['Plan year'] * 2)
        self.assertEqual({young.ledger(TESTED, year) for year in range(2027, 2031)}, {0})


def cases() -> dict[str, PlanInputs]:
    """Return the plans both engines price: each worked case, both modes, a survivor, a search for the draw and a required withdrawal."""
    couple = {'r9': 66, **JOINT, **JOINT_RETURNS}
    lasting = {'r87': 0, 'r88': 125}
    return {
        'h5b-changing-income': budget(140_500, 90_000, r52=300_000, r87=67, r88=67),
        'h5b-confirmed-zero': budget(0, 0),
        'h5b-joint': budget(230_000, 220_000, **couple),
        'h5b-survivor': budget(140_500, 140_500, r52=140_500, r37=140_500, r54=67, **lasting, **couple),
        'h5b-second-year-only': budget(0, 140_500, r8=63, r10=63),
        'h5b-joint-return-of-a-single': budget(140_500, 140_500, r138='MFJ'),
        'h5b-works-first': budget(0, 0, r8=64, r10=67, r12=30_000, r36=20_000, r52=150_000, **lasting),
        'h5b-draw': budget(0, 0, r26=3_000_000, r37=190_000, r46=4_000, r89=1, r47=20_000, r50=125, r14=0.025, r53=75),
        'h5b-rmd': c1.household(1954, r31=0, r26=5_000_000, r53=80, r67=73),
        'h5b-detailed': h5a.couple(230_000, 300_000),
        'h5b-survivor-sales': python_baseline_model.inputs(baseline.read('x-mo-joint-survivor-sales')),
    }


PROBE = '''
Private Sub ExerciseReturns()
    Dim rawIn As Variant
    Dim region As String
    Dim reason As String
    Dim r As Long
{cases}End Sub

Private Sub StartCase(ByRef rawIn As Variant)
    Dim r As Long
    EngineInputs_Clear
    ReDim rawIn(1 To PLAN_ROW_TOTAL, 1 To 1)
    For r = 1 To PLAN_ROW_TOTAL
        rawIn(r, 1) = 0#
    Next r
    rawIn(7, 1) = "Probe"
    rawIn(41, 1) = 0.04
    rawIn(45, 1) = 67#
    rawIn(62, 1) = 60000#
    rawIn(67, 1) = ""
    rawIn(72, 1) = ""
    rawIn(130, 1) = 2026#
    rawIn(132, 1) = ""
    rawIn(136, 1) = "TX"
End Sub

Private Sub CheckCase(ByVal number As Long, ByVal reason As String, ByVal wanted As String)
    If reason <> wanted Then Refuse "Case " & CStr(number) & ": expected " & wanted & " got " & reason
End Sub
'''


def reader_source() -> str:
    """Return the procedures of the VBA sheet reader that read the plan's entries."""
    source = next(item.path for item in ENGINE if item.name == 'EngineSheetRead').read_text(encoding='ascii')

    def section(start: str, end: str) -> str:
        """Return the source from one line up to another."""
        return source[source.index(start):source.index(end, source.index(start))]

    return (section('Private Sub LoadCell', "' Read one block") + section('Private Function ExpenseBlank', "' Keep the years sorted")
            + section('Private Function PlanEntry', "' Locate the editable") + section('Private Function ReturnUsed', "' Gather one area"))


def literal(value: Any) -> str:
    """Write an entry as the reader's cell holds it: a blank as an empty text, a number as a Double."""
    if value is None or isinstance(value, str):
        return f'"{value or ""}"'
    return str(value) if isinstance(value, bool) else f'{float(value)!r}'


def reader_probe(told: list[tuple[dict[int, Any], str]], scenario: int) -> str:
    """Write a VBA procedure that reads each case and compares what it says. Ages stand for birth years, as on Inputs."""
    lines: list[str] = []
    for number, (case, reason) in enumerate(told):
        lines.append('    StartCase rawIn')
        rows = {4: scenario, **case, **{row: 2026 - case[row] for row in (8, 9) if row in case}}
        lines += [f'    rawIn({row}, 1) = {literal(value)}' for row, value in rows.items()]
        shown = reason.replace('!D', '!' + 'DEF'[scenario - 1])
        lines += ['    Err.Clear', '    On Error Resume Next', '    ReadPlanEntries rawIn, region', '    reason = Err.Description', '    Err.Clear',
                  '    On Error GoTo 0', f'    CheckCase {number}, reason, "{shown}"']
    return PROBE.replace('{cases}', '\n'.join(lines) + '\n')


class InCalc(written_rows.LedgerInCalc):
    """The rule in the VBA engine and the check of the workbook, in LibreOffice."""

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every ledger value of each case is Python's by hex, with the unused rows filled in and both new fields written."""
        numbers = {written_rows.NAMES.index(field) + 1: field for field in FILLED}
        for name, held in cases().items():
            entries = {**c1.STAGED_ENTRIES, **(c1.JOINT_ENTRIES if held.values[HOUSEHOLD] == 'Joint' else {})}
            with self.subTest(name=name):
                found = self.compare(name, changed(held, entries), (None,))
                self.assertEqual({field for number, field in numbers.items() if number not in {key[3] for key in found}}, set())

    def test_the_engine_refuses_a_missing_return(self) -> None:
        """VBA stops, too, on a missing income or status, in Python's words. No ledger is written."""
        held = budget(140_500, 90_000)
        base = opening.run_household('h5b-refused', held)
        for row, value in ((FIRST_INCOME, -1.0), (FIRST_STATUS, None), (SECOND_INCOME, -1.0), (SECOND_STATUS, None)):
            with self.subTest(row=row):
                missing = changed(held, {row: value})
                with self.assertRaises(ValueError) as python:
                    facts.plan_facts(missing)
                opening.write_supplied(self.folder, replace(base, inputs=missing), (None,))
                fixture.write_manifest(self.folder, fixture.Manifest(
                    'ledger', fields_digest(LEDGER_FIELDS), {'households': 1, 'years': len(base.opened)}))
                for name in ('actual_ledger.txt', 'answered.txt'):
                    (self.folder / name).unlink(missing_ok=True)
                result = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run', {parity.FOLDER_VARIABLE: str(self.folder)},
                                          done=self.folder / 'done.txt', started=self.folder / 'started.txt', limit=600)
                self.assertEqual(result.status, 'failed', result)
                self.assertIn(str(python.exception), result.detail)
                self.assertFalse((self.folder / 'actual_ledger.txt').exists())

    def read_in_vba(self, told: list[tuple[dict[int, Any], str]], scenario: int) -> None:
        """Read each case with the reader of the VBA engine, and hold what it says: nothing for one that it accepts."""
        self.exercise_reader('ExerciseReturns', reader_source(), reader_probe(told, scenario))

    def test_the_sheet_reader_says_the_same(self) -> None:
        """The reader of the VBA engine refuses each entry in the words of the Python reader, and accepts what it accepts."""
        told = [(case, reason) for case, reason in entry_cases() if case[MODE] == 0]
        for scenario in (1, 3):
            with self.subTest(scenario=scenario):
                self.read_in_vba(told, scenario)

    def checked(self, cases: Sequence[Mapping[int, Any]], checks: Mapping[str, str]) -> list[dict[str, Any]]:
        """Calculate formulas of the build on a sheet of each case's own, and return what they say by name."""
        assert parity.SOFFICE is not None
        book = Workbook()
        for number, case in enumerate(cases):
            sheet = book.create_sheet(f'Case {number}')
            sheet['B4'], sheet['B130'], sheet['B54'], sheet['B9'] = 1, 2026, 90, 0
            for row, value in {**case, **{row: 2026 - case[row] for row in (8, 9) if row in case}}.items():
                if row in HISTORY_ROWS:
                    sheet[f'D{row}'], sheet[f'B{row}'] = '=""' if value is None else value, f'=INDEX($D{row}:$F{row},1,$B$4)'
                else:
                    sheet[f'B{row}'] = value
            for position, check in enumerate(checks.values(), 1):
                sheet[f'J{position}'] = f'={check}'
        with TemporaryDirectory(prefix='h5b-checks-') as scratch:
            source, target = Path(scratch) / 'checks.xlsx', Path(scratch) / 'calculated'
            book.save(source)
            target.mkdir()
            found = load_workbook(recalculate(source, target, Path(scratch) / 'profile', parity.SOFFICE, 120), data_only=True)
        return [{name: found[f'Case {number}'][f'J{position}'].value for position, name in enumerate(checks, 1)}
                for number in range(len(cases))]

    def test_a_return_only_the_market_run_needs(self) -> None:
        """The workbook calculates such a plan: its reader and its plan check accept it, and the check of the market run refuses it."""
        self.read_in_vba([(dict(SHORT), '')], 1)
        formulas = chain.now('formulas')
        plan, market = formulas['Inputs']['B142'][''], formulas['Engine_State']['AL6'][''].replace('Inputs!$', '$')
        said_of = self.checked([SHORT, {**PERSON, 53: 67}], {'plan': plan, 'market': market})
        self.assertEqual(said_of[0], {'plan': 'OK', 'market': refused(SECOND_STATUS, STATUS_ASKED).partition(': ')[2].rstrip('.')})
        self.assertEqual(said_of[1], {'plan': 'OK', 'market': 'OK'})

    def test_the_workbook_check_agrees_with_the_reader(self) -> None:
        """The check on Inputs says of each case what the reader says, and it names an error in a cell as a missing entry."""
        # LibreOffice counts a logical value as a number and Excel does not, so those cases say nothing here. Both readers
        # refuse them, which the tests above hold.
        told = [(case, reason) for case, reason in entry_cases() if not any(type(case.get(row)) is bool for row in HISTORY_ROWS)]
        self.assertLess(len(told), len(entry_cases()))
        told += [({**PERSON, row: '=NA()'}, refused(row, asked)) for row, asked in (
            (FIRST_STATUS, STATUS_ASKED), (FIRST_INCOME, INCOME_ASKED), (SECOND_YEAR, YEAR_ASKED))]
        found = self.checked([case for case, _ in told], {'plan': chain.now('formulas')['Inputs']['B142']['']})
        for shown, (case, reason) in zip(found, told, strict=True):
            with self.subTest(case=case):
                self.assertEqual(shown['plan'], reason.partition(': ')[2].rstrip('.') or 'OK')


# The plans refused from this unit on, with the visible cell of the layout each was recorded on. Every one has yearly budgets
# and someone retired and 65 or over in plan year 1, or in year 2 alone (row 106).
SURVIVOR = 'x-mo-joint-survivor-sales'
FIRST_RETURN = ('ks-single', 'ks-joint', 'audit-edge-oregon', 'audit-edge-senior', 'audit-other-oregon', 'audit-cohort-default75',
                'audit-cohort-cohort73', 'audit-control-smaller', SURVIVOR, *chain.ADDED)
SECOND_RETURN = ('x-or-single-o2-conv', 'x-or-single-loss-late-open')
REFUSED = {name: f'Plan Inputs!{"F" if name.startswith("ks-") else "D"}{line}: {STATUS_ASKED} for the {which} on Plan Inputs row {line}.'
           for names, line, which in ((FIRST_RETURN, 103, BEFORE), (SECOND_RETURN, 106, OPENING)) for name in names}


class Movement(chain.ChainTests):
    """What the unit moves, held to the figures typed above and to the reference.

    A refused plan stays in the chain as its twin with a confirmed 0. Its status is that of the household, so only the survivor
    of ``x-mo-joint-survivor-sales``, who now has the joint floors for two more years, has another result.
    """

    TASK = 'cp5-h5b'
    MOVED = {'households': {SURVIVOR: 2037}, 'price_paths': {SURVIVOR: None}}
    REFUSED = REFUSED
    # An income of 193,260 in 2035 is above floor 2 of a Single in 2037 and below floor 1 of a couple.
    CAUSES = (
        chain.Cause('households', SURVIVOR, 'The return of 2035 was a joint one', 2037, {SURCHARGE: 0, SHOWN: 0, TIERS[0]: 0, TESTED: 193_260.09}),
        chain.Cause('households', SURVIVOR, 'The return of 2037 is a Single one', 2039, {SURCHARGE: 2_989.20 * 1.025 ** 12, TIERS[0]: 2}))
    FACTS = frozenset(('irmaa_single',))
    # The two new fields, and the tier of the one plan that moves.
    FILLED = FILLED | {TIERS[0]}
    EDITS = {
        'formulas': {'Engine_State': ('AL5', 'AL6'), 'Inputs': ('B142',)},
        'literals': {'Inputs': ('G142',), 'Plan Inputs': tuple(f'G{line}' for line in LINES.values()), 'Projection': ('DF3', 'DG3')},
        'looks': {'Projection': ('sheetData',)},
        'modules': {
            'EngineFacts': ('(declarations)', '(order)', 'CheckReturn', 'OpeningPosition', 'YearFacts'),
            'EngineKernel': ('EngineKernel_Extra', 'ProjectRows'),
            'EngineLedger': ('(order)', 'HealthRow', 'OpeningRow', 'RowKinds', 'SurchargeReturn'),
            'EngineLedgerFields': ('EngineLedgerFields_BlankStaged',),
            'EngineSheetRead': ('(order)', 'EngineSheetRead_PrepareBase', 'ReadPlanEntries', 'ReturnGap', 'ReturnRefusal', 'ReturnUsed'),
            'EngineWriter': ('ReportText',),
            'EngineYear': ('(declarations)', 'EngineYear_OpenRates', 'EngineYear_Opened', 'SurchargeTier')},
    }
    UNUSED = h5a.Movement.UNUSED

    def reference(self, plan: chain.Recorded, year: int) -> Mapping[str, float]:
        """The surcharge, the tiers and the income tested in a year by the reference, on the incomes recorded before it."""
        return {field: figure for field, figure in reference(plan.inputs.values, plan, year).items() if field != SOURCE}

    def test_chain_is_the_engine_now(self) -> None:
        """(a, b) The base and every unit's moves are, by hex, what this tree gives in every population."""
        self.hold_the_engine()

    def test_only_the_named_plans_move(self) -> None:
        """(c) Exactly these plans are refused, these move, and these facts and new fields change."""
        self.hold_the_named_plans()

    def test_the_first_moved_year(self) -> None:
        """(d) Each plan moves in the year typed here, to the figures typed here."""
        self.hold_each_cause()

    def test_every_moved_year_is_the_reference(self) -> None:
        """(e) In every year of the moved plan the surcharge, tiers and tested income are the reference's, and the cash adds up."""
        self.hold_the_reference()

    def test_unused_inputs_change_no_figure(self) -> None:
        """(f) An input or law block no rule uses yet gives the same figures blank and with a value."""
        self.hold_the_unused_inputs()

    def test_only_the_named_edits(self) -> None:
        """(g) The cells and VBA procedures that change are those typed here."""
        self.hold_the_named_edits()

    def test_the_example_keeps_every_result(self) -> None:
        """No scenario of the example moves, in its base plan or in its market trials: only the two new fields are filled."""
        for name in h5a.READINGS:
            with self.subTest(reading=name):
                entry = self._moved()['readings'][name]
                self.assertEqual(entry['status'], 'words')
                self.assertEqual({field.removeprefix('view.') for field in entry['fields'] if not field.startswith('field.')} - FILLED, set())

    def test_a_refused_plan_is_compared_as_its_twin(self) -> None:
        """Each refused plan keeps all its figures in the chain: they equal those of the unit before, but for the survivor and the new fields."""
        for name in REFUSED:
            population = 'added' if name in chain.ADDED else 'households'
            entry = self._moved()[population][name]
            with self.subTest(plan=name):
                self.assertEqual(entry['status'], 'money' if name == SURVIVOR else 'words')
                self.assertGreater(len(chain.chain((*chain.before(self.TASK), self.TASK))[population][name]), 100)
        self.assertEqual(len(REFUSED), 11 + len(chain.ADDED))


if __name__ == '__main__':
    unittest.main()
