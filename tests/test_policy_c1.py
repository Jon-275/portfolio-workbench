"""Task cp5-c1: in simple healthcare the health savings account (HSA) pays only qualified care.

The rule, in a retired year of a plan on household budgets: each person's budget counts by the share of their own age
(``Inputs`` row 144 before 65, row 145 from 65), long-term care by the share of row 124, and the Medicare surcharge in full
from the year the account's owner is 65. The account pays that sum, at most the year's healthcare and at most its balance.
When a spouse who owned the account dies, it is the survivor's from the next year on, in both healthcare modes.

``Rule`` holds that in the Python engine against ``reference/hsa.py`` and the hand figures of ``reference/worked_cases.json``.
``Entries`` holds what the shares and the owner of the account accept, ``Notice`` what a plan is told when all three shares are
0%, ``Written`` the ledger fields the unit fills, ``InCalc`` the VBA engine and the checks of the workbook, and ``Movement`` this
unit's part of the policy movement chain (``policy_moves``).
"""
from __future__ import annotations

import itertools
import json
import unittest
from collections.abc import Mapping
from dataclasses import replace
from fractions import Fraction
from functools import cache
from pathlib import Path
from types import MappingProxyType
from typing import Any
from unittest.mock import patch

import audit_cases
import cp4_gate as gate
import engine_fixture as fixture
import engine_market_export as export
import engine_parity as parity
import engine_year_opening as opening
import input_order
import plan_notices
import policy_moves as chain
import precision_moves as moves
import python_baseline as baseline
import python_baseline_model
import saved_ledger
import test_written_rows as written_rows
from openpyxl import Workbook, load_workbook
from parity_fields import RECORD_FIELDS, TRIAL_FIELDS, fields_digest
from policy_reference import LAW, hsa
from risk_engine import facts, ledger
from risk_engine.annual import AnnualModel
from risk_engine.market import FIXED_STRESSES, PathSpec, path_model, plan_ages
from risk_engine.plan_inputs import PlanInputs, ScenarioError, load_plan_inputs
from test_market_path_run import scenario_audit
from workbook_recalc import recalculate

HAND = json.loads((Path(__file__).parent / 'reference' / 'worked_cases.json').read_text(encoding='utf-8'))
BEFORE, WITH_MEDICARE, CARE_SHARE, OWNER = 144, 145, 124, 121
COST, QUALIFIED = 'healthcare.gross_healthcare_cost', 'healthcare.hsa_qualified_healthcare'
BUDGET_PART, CARE_PART = 'healthcare.hsa_qualified_budget_portion', 'healthcare.hsa_qualified_ltc_portion'
SURCHARGE, STATUS = 'healthcare.medicare_income_surcharge', 'healthcare.healthcare_status'
PAID, BALANCE = 'projection.hsa_reimbursement_for_eligible_healthcare', 'projection.hsa_balance'
GAP, PROFILE = 'projection.essential_funding_shortfall', 'projection.household_profile'
NOTICE = "HSA treated as the surviving spouse's"
HSA_BALANCE, HSA_CONTRIBUTION, DETAILED, HOUSEHOLD = 31, 34, 101, 137
# What the plan status and both engines say of a share or an owner that is not accepted.
SHARE_ASKED = {row: f'Enter a percentage from 0% to 100% on Plan Inputs row {line}'
               for row, line in ((BEFORE, 45), (WITH_MEDICARE, 46), (CARE_SHARE, 129))}
OWNER_ASKED = 'Enter 1 or 2 on Plan Inputs row 36'
# The notice of a plan with yearly budgets that holds HSA money the shares never let it use.
UNUSED_HSA = ('Your HSA pays none of your healthcare budgets or long-term care, because its shares on Plan Inputs rows 45, 46 and 129 '
              'are 0%.')
JOINT: Mapping[str, Any] = {'r136': 'TX', 'r137': 'Joint'}


@cache
def _entered(entries: tuple[tuple[int, Any], ...]) -> PlanInputs:
    """Load a household from its entries on the v1.7.0 layout, which has no place for the two shares."""
    return saved_ledger.plan_inputs(chain.record_of(f'c1 {entries}', dict(entries)))


def household(birth: int = 1990, shares: tuple[Any, Any] = (0, 0), medical: float = 0, **changes: Any) -> PlanInputs:
    """Return a retired Texas household with nothing but an HSA of 50,000, without inflation, for four plan years.

    ``medical`` is the growth of medical prices (row 132), one value for all three scenarios.
    """
    entries = {'r26': 0, 'r31': 50_000, 'r37': 0, 'r52': 0, 'r53': 2030 - birth, 'r124': 0, **changes}
    held = _entered(tuple(sorted(chain.born(birth, **entries).items())))
    return replace(held, values=MappingProxyType({**held.values, 132: medical, BEFORE: shares[0], WITH_MEDICARE: shares[1]}))


def model(inputs: PlanInputs) -> chain.NativeAnnualModel:
    """Build the base-plan model of a household."""
    built = chain.NativeAnnualModel.from_facts(inputs, facts.plan_facts(inputs))
    assert isinstance(built, chain.NativeAnnualModel)
    return built


def plan(birth: int = 1990, shares: tuple[Any, Any] = (0, 0), **changes: Any) -> chain.Priced:
    """Price such a household."""
    return chain.price(model(household(birth, shares, **changes)))


def words(found: chain.Priced, year: int = 2027) -> str:
    """Write a year as the hand figures do: qualified / paid / cash gap."""
    return ' / '.join(f'{found.ledger(field, year):g}' for field in (QUALIFIED, PAID, GAP))


def years(found: chain.Priced) -> range:
    """Return the plan years after the opening year."""
    return range(found.opening + 1, found.opening + 1 + found.view.rows)


def reference(values: Mapping[int, Any], found: Any, year: int) -> dict[str, float]:
    """Return a simple year's HSA figures by the independent reference, on that year's cost, surcharge and opening balance."""
    step = year - found.opening
    age, spouse = int(values[8]) + step, int(values[9]) + step
    single = values[137] == 'Single'
    survivor = not single and age > values[54]
    if age < values[10]:
        budget = care = Fraction(0)
    else:
        index = (1 + Fraction(values[132])) ** step
        pairs = [(Fraction(values[row]), Fraction(values[share])) for row, share in ((42, BEFORE), (43, WITH_MEDICARE))]
        budget = hsa.budget_portion(LAW, [age] if single or survivor else [age, spouse], pairs[0], pairs[1],
                                    Fraction(values[57]) if survivor else None, index)
        needed = values[58] <= age < values[58] + values[60]  # the years of long-term care, by the primary's age
        care = Fraction(values[59]) * index * Fraction(values[CARE_SHARE]) if needed else Fraction(0)
    owner = age if values[OWNER] == 1 or single or survivor else spouse
    # A working year's healthcare is inside its spending, so nothing of it is qualified.
    cost = hsa.qualified(LAW, Fraction(found.ledger(COST, year)), budget, care, Fraction(found.ledger(SURCHARGE, year)),
                         owner if age >= values[10] else None)
    opening = values[31] if step == 1 else found.ledger(BALANCE, year - 1)
    return {BUDGET_PART: float(budget), CARE_PART: float(care), QUALIFIED: float(cost), PAID: float(hsa.paid(Fraction(opening), cost))}


class Rule(unittest.TestCase):
    """What is qualified and what the account pays, in the Python engine."""

    def hold(self, inputs: PlanInputs, found: chain.Priced) -> None:
        """Every year of a simple plan is the reference's, and lies between 0 and the year's healthcare."""
        shown = {(year, field): (found.ledger(field, year), figure)
                 for year in years(found) for field, figure in reference(inputs.values, found, year).items()}
        self.assertEqual({place: pair for place, pair in shown.items() if pair[0] is None or abs(pair[0] - pair[1]) > 1e-8}, {})
        for year in years(found):
            self.assertTrue(0 <= found.ledger(QUALIFIED, year) <= found.ledger(COST, year))
            self.assertLessEqual(found.ledger(PAID, year), found.ledger(QUALIFIED, year))

    def test_share_0_50_100(self) -> None:
        """Care of 50,000 at 0, 50 and 100%, as long-term care and as the yearly budget: the rest is a cash need."""
        for share in (0, 50, 100):
            with self.subTest(share=share):
                self.assertEqual(words(plan(r58=37, r59=50_000, r60=1, r124=share / 100)), HAND[f'c1.care_share_{share}'])
                self.assertEqual(words(plan(shares=(share / 100, 0), r42=50_000)), HAND[f'c1.care_share_{share}'])
        # At 0% the first shortfall is in the first year, and the account keeps its balance.
        found = plan(r58=37, r59=50_000, r60=1)
        self.assertEqual((found.figures['ledger']['first_failure_age'], found.ledger(BALANCE, 2027) >= 50_000), (37, True))

    def test_small_hsa(self) -> None:
        """An account of 10,000 pays 10,000 of a qualified 50,000."""
        self.assertEqual(words(plan(r31=10_000, r58=37, r59=50_000, r60=1, r124=1)), HAND['c1.small_account'])

    def test_budget_and_care(self) -> None:
        """Half of a budget of 20,000 and half of care of 30,000 are 25,000, and the budget part follows medical prices."""
        found = plan(shares=(0.5, 0), r42=20_000, r58=37, r59=30_000, r60=1, r124=0.5)
        self.assertEqual(f'{found.ledger(QUALIFIED, 2027):g}', HAND['c1.budget_and_care'])
        found = plan(shares=(0.5, 0), medical=0.1, r42=20_000)
        self.assertAlmostEqual(found.ledger(BUDGET_PART, 2027), float(HAND['c1.budget_at_medical_index_1.1']), delta=1e-8)

    def test_couple_by_age(self) -> None:
        """At 64 and 66 each person's half takes the budget and the share of their own age; a year later both are over 65."""
        held = household(1963, (0.25, 0.75), r9=65, r42=16_000, r43=24_000, r58=64, r59=5_000, r60=1, r124=0.4, **JOINT)
        found = chain.price(model(held))
        self.assertEqual((found.ledger(BUDGET_PART, 2027), found.ledger(CARE_PART, 2027)), (2_000 + 9_000, 2_000))
        self.assertEqual(f'{found.ledger(QUALIFIED, 2027):g}', HAND['c1.couple_64_66'])
        self.assertEqual(found.ledger(QUALIFIED, 2028), 18_000)
        self.hold(held, found)

    def test_survivor(self) -> None:
        """A survivor of 64 with a budget of 20,000 at 50% and a survivor share of 60% has 6,000 of qualified care."""
        held = household(1963, (0.5, 0.75), r9=65, r42=20_000, r43=24_000, r54=63, r57=0.6, **JOINT)
        found = chain.price(model(held))
        self.assertEqual((found.ledger(PROFILE, 2027), f'{found.ledger(QUALIFIED, 2027):g}'), ('Survivor', HAND['c1.survivor_64']))
        self.hold(held, found)

    def test_owner_64_and_65(self) -> None:
        """A spouse of 66 pays a surcharge of 1,189.20: the account pays it only when its owner is 65, whoever owns it."""
        for birth, spouse, owner, label in ((1963, 65, 1, 'surcharge_owner_64'), (1962, 65, 1, 'surcharge_owner_65'),
                                            (1961, 63, 2, 'surcharge_owner_64'), (1961, 64, 2, 'surcharge_owner_65')):
            with self.subTest(birth=birth, owner=owner), patch.object(AnnualModel, '_surcharge', return_value=1189.2):
                found = plan(birth, r9=spouse, r42=60_000, r43=60_000, r121=owner, **JOINT)
                self.assertEqual(found.ledger(QUALIFIED, 2027), float(HAND[f'c1.{label}']))
        # The same with the surcharge the engine finds from an income of 400,000, over the years the owner turns 65.
        held = household(1963, (0.5, 0.25), r9=68, r42=10_000, r43=10_000, r52=400_000, r53=70, **JOINT)
        found = chain.price(model(held))
        self.assertGreater(min(found.ledger(SURCHARGE, year) for year in (2029, 2030)), 1_000)
        self.hold(held, found)

    def test_transferred_hsa(self) -> None:
        """A spouse who owned the account dies in 2028. From 2029 it is the survivor's, in both healthcare modes, and says so."""
        detailed = {'r101': 1, 'r102': 2, 'r103': 2, 'r106': 3_000, 'r107': 3_000, 'r108': 2_000, 'r109': 2_000, 'r112': 1_000, 'r113': 1_000}
        for mode, rows in (('simple', {'r42': 6_000, 'r43': 8_000}), ('detailed', detailed)):
            # Both are 61, so an account of the primary's own differs from the spouse's in nothing but the owner.
            rows = {**rows, 'r9': 61, 'r53': 70, 'r54': 63, 'r57': 0.6, 'r31': 40_000, **JOINT}
            spouse, primary = (plan(1965, (0.5, 0.25), **rows, r121=owner) for owner in (2, 1))
            with self.subTest(mode=mode):
                self.assertEqual([spouse.ledger(PROFILE, year) for year in (2028, 2029)], ['Joint', 'Survivor'])
                for year in years(spouse):
                    for field in (QUALIFIED, PAID, BALANCE, BUDGET_PART, CARE_PART):
                        self.assertEqual(spouse.ledger(field, year), primary.ledger(field, year))
                self.assertGreater(spouse.ledger(PAID, 2029), 0)
                plain = {'simple': 'Legacy budget', 'detailed': 'OK'}[mode]
                self.assertEqual([spouse.ledger(STATUS, year) for year in (2027, 2028, 2029, 2030)], [plain, plain, NOTICE, NOTICE])
                self.assertEqual({primary.ledger(STATUS, year) for year in years(primary)}, {plain})
                # Without a balance there is nothing to hand over, and no notice.
                empty = plan(1965, (0.5, 0.25), **{**rows, 'r31': 0}, r121=2)
                self.assertEqual({empty.ledger(STATUS, year) for year in years(empty)}, {plain})
        # The survivor's age decides on the surcharge: 66 in 2027, while the spouse who died was 60.
        with patch.object(AnnualModel, '_surcharge', return_value=1189.2):
            found = plan(1961, r9=59, r43=60_000, r54=65, r121=2, **JOINT)
        self.assertEqual(found.ledger(QUALIFIED, 2027), float(HAND['c1.transferred_to_survivor_66']))

    def test_reserve_never_qualified(self) -> None:
        """A medical reserve adds a cost and nothing qualified: 60,000 of care of which 50,000 is planned, half of it qualified."""
        held = household(shares=(0.5, 0), r42=50_000)
        built = model(held)
        built.hold_medical_reserve(60_000, {year.age: (year.medical_index, 0.0) for year in facts.plan_facts(held).years})
        self.assertEqual(words(chain.price(built)), HAND['c1.reserve_is_not_qualified'])
        # The two stresses with a reserve, on their own prices, against the same path without one.
        held = household(1963, (0.5, 0.25), r9=65, r42=4_000, r43=6_000, r58=64, r59=5_000, r60=2, r124=0.4, medical=0.02, r14=0.02, **JOINT)
        found = [stress for stress in FIXED_STRESSES if stress.medical_floor]
        self.assertEqual([stress.code for stress in found], [2206, 2207])
        for stress in found:
            ages = plan_ages(held, 70)
            tapes = tuple((0.0,) * 4 for _ in ages), (0.02,) * len(ages)
            with_reserve, without = (path_model(held, PathSpec(stress.code, *tapes, 70, floor, False)).run(tapes[0], audit=True).years
                                     for floor in (stress.medical_floor, 0.0))
            for year, plain in zip(with_reserve, without, strict=True):
                with self.subTest(stress=stress.code, year=year.year):
                    self.assertGreater(year.audit['Healthcare']['P'], plain.audit['Healthcare']['P'] + 1_000)
                    self.assertEqual(year.audit['Healthcare']['Q'], plain.audit['Healthcare']['Q'])

    def test_detailed_unchanged(self) -> None:
        """With costs by person the two shares of the budget change nothing, and long-term care counts as before."""
        rows = {'r101': 1, 'r102': 3, 'r106': 3_000, 'r112': 1_000, 'r58': 38, 'r59': 5_000, 'r60': 1, 'r124': 0.4}
        none, full = plan(**rows), plan(shares=(1, 1), **rows)
        self.assertEqual(none.figures, full.figures)
        self.assertEqual([none.ledger(QUALIFIED, year) for year in (2027, 2028, 2029)], [4_000, 6_000, 4_000])
        self.assertEqual([none.ledger(CARE_PART, year) for year in (2027, 2028, 2029)], [0, 2_000, 0])
        self.assertEqual({none.ledger(BUDGET_PART, year) for year in years(none)}, {0})

    def test_every_kind_of_household(self) -> None:
        """Shares, ages, profiles and owners together: every year is the reference's, and more share never gives less."""
        compared = 0
        for age, profile, owner in itertools.product((55, 64, 65, 70), ('Single', 'Joint', 'Survivor'), (1, 2)):
            if profile == 'Single' and owner == 2:
                continue  # Inputs refuses it: nobody else can own the account.
            rows = {} if profile == 'Single' else {'r9': age + 3, **JOINT, **({'r54': age - 1} if profile == 'Survivor' else {})}
            earlier: dict[int, float] = {}
            for share in (0, 0.5, 1):
                held = household(2027 - age, (share, share), 0.04, r10=age + 1, r12=30_000, r36=20_000, r42=6_000, r43=9_000, r57=0.6, r58=age,
                                 r59=5_000, r60=3, r124=share, r52=250_000, r87=0, r88=125, r121=owner, r53=age + 5, **rows)
                found = chain.price(model(held))
                with self.subTest(age=age, profile=profile, owner=owner, share=share):
                    self.hold(held, found)
                    self.assertEqual(found.ledger(QUALIFIED, 2027), 0)  # the last working year
                    now = {year: found.ledger(QUALIFIED, year) for year in years(found)}
                    self.assertTrue(all(now[year] >= earlier.get(year, 0) for year in now))
                    earlier = now
                    compared += len(now)
        self.assertEqual(compared, 20 * 3 * 6)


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


def place(row: int) -> str:
    """Name the cell a person fills for a row, in the first scenario."""
    return f'{input_order.SHEET}!D{input_order.ROWS[row]}'


class Entries(unittest.TestCase):
    """What the shares and the owner of the account accept on Plan Inputs."""

    def test_a_blank_share_is_refused(self) -> None:
        """In both healthcare modes a blank, a text and a share outside 0 to 100% stop the plan and name the cell; 0 and 100% are accepted."""
        for (row, asked), mode in itertools.product(SHARE_ASKED.items(), (0, 1)):
            for value in (None, '', -0.01, -1, 1.01, 1.5, 40, 'half', True):
                with self.subTest(row=row, mode=mode, value=value):
                    self.assertEqual(said({row: value, DETAILED: mode}), f'{place(row)}: {asked}.')
            for value in (0, 0.35, 1):
                self.assertEqual(entered({row: value, DETAILED: mode}).values[row], value)
        # The engine itself never takes a blank for 0%.
        held = household(1963, (0.5, 0.5), r42=1_000, r43=1_000, r53=66, r58=64, r59=5_000, r60=1)
        for row in SHARE_ASKED:
            with self.subTest(row=row), self.assertRaisesRegex(ValueError, f'Inputs row {row} '):
                facts.plan_facts(replace(held, values=MappingProxyType({**held.values, row: None})))

    def test_the_owner_of_a_couple(self) -> None:
        """In both modes a couple's owner is 1 or 2. A blank is accepted only where the account never holds money, and reads as 1."""
        for mode in (0, 1):
            plain = {HOUSEHOLD: 'Joint', DETAILED: mode}
            for money, value in itertools.product(({}, {HSA_BALANCE: 5_000}, {HSA_CONTRIBUTION: 100}), (3, 0, 1.5, 'you', True)):
                with self.subTest(mode=mode, money=money, value=value):
                    self.assertEqual(said({**plain, **money, OWNER: value}), f'{place(OWNER)}: {OWNER_ASKED}.')
            for blank in (None, ''):
                for money in ({HSA_BALANCE: 5_000}, {HSA_CONTRIBUTION: 100}):
                    with self.subTest(mode=mode, money=money, blank=blank):
                        self.assertEqual(said({**plain, **money, OWNER: blank}), f'{place(OWNER)}: {OWNER_ASKED}.')
                self.assertEqual(entered({**plain, OWNER: blank}), entered({**plain, OWNER: 1}))
            for value in (1, 2):
                self.assertEqual(entered({**plain, HSA_BALANCE: 5_000, OWNER: value}).values[OWNER], value)

    def test_a_single_plan_keeps_its_own_check_of_the_owner(self) -> None:
        """A Single plan accepts 1 only, with the message it always had."""
        self.assertEqual(said({OWNER: 2}), 'Inputs!B121: a Single plan requires the primary account owner.')
        self.assertEqual(said({OWNER: None}), 'Inputs!B121: a Single plan requires the primary account owner.')

    def test_the_build_holds_a_share_of_care(self) -> None:
        """Every scenario of a new workbook holds a number in each share, and the v1.7.0 example held 0% for care."""
        literals = chain.now('literals')[input_order.SHEET]
        for row, column in itertools.product(SHARE_ASKED, 'DEF'):
            self.assertEqual(literals[f'{column}{input_order.ROWS[row]}'][''], '0')
        self.assertEqual(load_plan_inputs(baseline.WORKBOOK).values[CARE_SHARE], 0)

    def test_an_older_workbook_is_held_to_the_same_checks(self) -> None:
        """A workbook of the v1.7.0 layout with a wrong share of care is refused by the name of its own cell."""
        cell = input_order.LAYOUTS['ordered-inputs-native-v1'][f'D{CARE_SHARE}']
        for value in (None, -1, 40):
            with self.subTest(value=value), self.assertRaisesRegex(
                    ScenarioError, f'^Plan Inputs!{cell}: Enter a percentage from 0% to 100%[.]$'):
                load_plan_inputs(baseline.WORKBOOK, overrides={input_order.SHEET: {cell: value}})

    def test_every_page_names_the_row(self) -> None:
        """The plan status takes in both checks before those of rows 143 to 153, and Planning Metrics shows it too."""
        build = chain.now('formulas')
        self.assertTrue(build['Inputs']['B154'][''].startswith('IF(I121<>"OK",I121,IF(I124<>"OK",I124,IF(I143<>"OK",I143,'))
        self.assertIn(OWNER_ASKED, build['Inputs']['I121'][''])
        self.assertIn(SHARE_ASKED[CARE_SHARE], build['Inputs']['I124'][''])
        self.assertIn('IF(Inputs!$B$133<>"OK",Inputs!$B$133,Inputs!$B$154)', build['Planning Metrics']['B25'][''])

    def test_the_rows_say_what_they_do(self) -> None:
        """The two rows are in use and say what 0% means; the rows no rule uses yet still say so."""
        literals = chain.now('literals')[input_order.SHEET]
        for row, status in ((143, None), (BEFORE, None), (WITH_MEDICARE, None), (148, '"Not used yet"')):
            with self.subTest(row=row):
                self.assertEqual(literals.get(f'H{input_order.ROWS[row]}', {}).get(''), status)
        for row, what in ((BEFORE, 'this budget'), (WITH_MEDICARE, 'this budget'), (CARE_SHARE, 'this care')):
            self.assertIn(f'0% means the HSA pays none of {what}.', literals[f'G{input_order.ROWS[row]}'][''])
        self.assertIn('both', literals[f'G{input_order.ROWS[OWNER]}'][''])
        self.assertEqual([gate.example('1').inputs.values[row] for row in (BEFORE, WITH_MEDICARE)], [0, 0])


# Plans, and whether each is told that its HSA pays nothing: the mode, the balance, the contribution and the shares of rows 144, 145
# and 124.
TOLD: tuple[tuple[int, float, float, tuple[float, float, float], bool], ...] = (
    (0, 50_000, 0, (0, 0, 0), True), (0, 0, 3_000, (0, 0, 0), True), (0, 50_000, 3_000, (0, 0, 0), True),
    (0, 0, 0, (0, 0, 0), False), (1, 50_000, 3_000, (0, 0, 0), False), (0, 50_000, 0, (0.01, 0, 0), False),
    (0, 50_000, 0, (0, 0.5, 0), False), (0, 50_000, 0, (0, 0, 1), False),
)


class Notice(unittest.TestCase):
    """What a plan with HSA money and three shares of 0% is told."""

    def test_the_words(self) -> None:
        """The notice shows with yearly budgets, HSA money and three shares of 0%, and in no other plan."""
        for detailed, balance, contribution, shares, told in TOLD:
            with self.subTest(detailed=detailed, balance=balance, contribution=contribution, shares=shares):
                self.assertEqual(plan_notices.hsa_text(plan_notices.Hsa(detailed, balance, contribution, shares)), UNUSED_HSA if told else '')

    def test_where_it_is_shown(self) -> None:
        """It stands beside the first share and on the three report pages, and adds nothing to the count of estimates."""
        build = chain.now('formulas')
        self.assertEqual(build['Plan Inputs'][f'H{input_order.ROWS[BEFORE]}'][''], 'Inputs!B158')
        # Row 160 of Inputs joins the notices for the pages. One notice alone has no space beside it.
        self.assertEqual(build['Inputs']['F160'][''], 'TRIM(B155&" "&B156&" "&B157&" "&B158)')
        every = 'Inputs!$B$160'
        self.assertEqual(build['Summary']['B14'][''], every)
        for sheet, cell in (('Annual Detail', 'B4'), ('Risk Results', 'B5')):
            self.assertIn(f'IF({every}="",""," "&{every})', build[sheet][cell][''])
        self.assertEqual(build['Inputs']['C160'][''], 'SUM(C155,C156,C157,C158)')
        self.assertIn('IF(Inputs!C160=0,"Ready to review"', build['Plan Inputs']['A3'][''])
        self.assertNotIn('C158', {**build['Inputs'], **chain.now('literals')['Inputs']})


class Written(unittest.TestCase):
    """The two ledger fields the unit fills, in the Python view."""

    def test_the_fields_are_written(self) -> None:
        """Both parts stand in every year, 0 in a working year, and with the surcharge they make up the qualified cost."""
        self.assertFalse({BUDGET_PART, CARE_PART} & set(ledger.STAGED))
        found = plan(1963, (0.5, 0.25), r10=65, r42=6_000, r43=8_000, r58=64, r59=5_000, r60=3, r124=0.4, r31=9_000)
        self.assertEqual([(found.ledger(BUDGET_PART, year), found.ledger(CARE_PART, year)) for year in (2026, 2027, 2028, 2029, 2030)],
                         [(0, 0), (0, 0), (2_000, 2_000), (2_000, 2_000), (2_000, 0)])


# Valid entries, none of them a default, for the rows that no rule used before this unit.
STAGED_ENTRIES: Mapping[int, Any] = {143: 2, 148: 2, 150: 11, 152: 91_000}
JOINT_ENTRIES: Mapping[int, Any] = {146: 21_000, 147: 64, 149: 1, 151: 4, 153: 47_000}


class InCalc(written_rows.LedgerInCalc):
    """The rule in the VBA engine, in LibreOffice."""

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every ledger value of each case is Python's by hex, with the unused rows filled in and both new fields written."""
        care: Mapping[str, Any] = {'r58': 64, 'r59': 5_000, 'r60': 2, 'r124': 0.4}
        couple: Mapping[str, Any] = {'r42': 16_000, 'r43': 24_000, 'r57': 0.6, 'medical': 0.04, 'r53': 70, **care, **JOINT}
        detailed = {'r101': 1, 'r102': 2, 'r103': 2, 'r106': 3_000, 'r107': 3_000, 'r108': 2_000, 'r109': 2_000, 'r112': 1_000, 'r113': 1_000}
        cases: dict[str, PlanInputs] = {
            **{f'c1-care-{share}': household(r58=37, r59=50_000, r60=1, r124=share / 100) for share in (0, 50, 100)},
            'c1-small-account': household(r31=10_000, r58=37, r59=50_000, r60=1, r124=1),
            'c1-couple-64-66': household(1963, (0.25, 0.75), r9=65, r52=400_000, **couple),
            'c1-spouse-owns': household(1961, (0.25, 0.75), r9=61, r52=400_000, r121=2, **couple),
            'c1-survivor': household(1963, (0.5, 0.75), r9=65, r54=63, **couple),
            'c1-spouse-owner-dies': household(1963, (0.5, 0.75), r9=60, r54=64, r121=2, r52=400_000, **couple),
            'c1-spouse-owner-dies-detailed': household(1965, r9=61, r54=63, r121=2, **{**couple, **detailed}),
            'c1-works-first': household(1963, (0.5, 0.25), r10=65, r12=30_000, r36=20_000, r42=6_000, r43=8_000, **care),
            'c1-control-nonqualified': python_baseline_model.inputs(baseline.read('audit-control-nonqualified')),
        }
        for name, held in cases.items():
            entries = {**STAGED_ENTRIES, **(JOINT_ENTRIES if held.values[137] == 'Joint' else {})}
            with self.subTest(name=name):
                found = self.compare(name, replace(held, values=MappingProxyType({**held.values, **entries})), (None,))
                for field in (BUDGET_PART, CARE_PART):
                    self.assertIn(written_rows.NAMES.index(field) + 1, {key[3] for key in found}, field)
                if 'owner-dies' in name:
                    code = written_rows.LABELS['Healthcare', 'T'][NOTICE]
                    self.assertIn(code, {value for key, value in found.items() if key[3] == written_rows.NAMES.index(STATUS) + 1})


    def test_market_paths_and_reserves_equal_python(self) -> None:
        """With nonzero shares a drawn market path, its flexible leg and both stresses with a medical reserve are Python's by hex.

        The VBA engine draws each path and prices it on its own. The record holds every trial column and 40 amounts of each year.
        """
        held = household(1963, (0.5, 0.25), r9=65, r42=4_000, r43=6_000, r52=60_000, r53=70, r58=64, r59=5_000, r60=2, r124=0.4,
                         medical=0.02, r14=0.02, **JOINT)
        held = export.run_inputs(held, pairs=1, seed=137, vary=True)
        qualified = written_rows.AUDIT.index('HSA-eligible healthcare') + 1
        parity.install_profile(self.profile, parity.loader_sources())
        for start, codes in ((1, (1, 1001)), (34, (2206, 2207))):
            with self.subTest(codes=codes):
                lengths, audit, trial = scenario_audit(held, codes)
                self.assertTrue(any(audit[1, 0, year, qualified] > 0 for year in range(1, lengths[0] + 1)))
                opening.write_supplied(self.folder, replace(opening.run_household('c1-market', held), name='record'), (None,))
                (self.folder / 'returns.txt').unlink()
                fixture.write_manifest(self.folder, fixture.Manifest('record', fields_digest(RECORD_FIELDS), {'paths': 2, 'start': start}))
                (self.folder / 'codes.txt').write_text(''.join(f'{code}\n' for code in codes), encoding='ascii')
                result = parity.run_macro(self.profile, 'Standard.ParityMarket.ParityMarket_Run', {parity.FOLDER_VARIABLE: str(self.folder)},
                                          done=self.folder / 'done.txt', started=self.folder / 'started.txt', limit=600)
                self.assertEqual((result.status, result.detail), ('done', ''))
                for file, names, wanted in (('trial.txt', TRIAL_FIELDS, trial), ('path_audit.txt', written_rows.AUDIT, audit)):
                    actual, repeats = fixture.read_ledger(self.folder / file, names)
                    self.assertFalse(repeats)
                    report = parity.compare_values(wanted, actual, names)
                    self.assertTrue(report.exact, report.summary() + str(report.first))
                    self.assertEqual(report.compared, len(wanted))
                    print(f'{file} of {codes}: {report.compared} values matched.', flush=True)

    def test_the_workbook_checks_agree_with_the_reader(self) -> None:
        """The status cells of the build refuse exactly the plans the Python reader refuses, in the same words. The notice agrees too."""
        assert parity.SOFFICE is not None
        blanks = (None, 1, 2, 3, 0, 1.5, 'you')
        money: tuple[Mapping[int, Any], ...] = ({}, {HSA_BALANCE: 5_000}, {HSA_CONTRIBUTION: 100})
        cases: list[dict[int, Any]] = [
            *({HOUSEHOLD: who, DETAILED: mode, CARE_SHARE: share} for who, mode, share in
              itertools.product(('Single', 'Joint'), (0, 1), (0, 0.35, 1, None, -1, 1.5, 40, 'half'))),
            *({HOUSEHOLD: 'Joint', DETAILED: mode, OWNER: owner, **held} for mode, owner, held in itertools.product((0, 1), blanks, money))]
        build = chain.now('formulas')['Inputs']
        book, plain = Workbook(), entered({HOUSEHOLD: 'Joint'}).values
        for number, case in enumerate(cases):
            sheet = book.create_sheet(f'Case {number}')
            sheet['B4'], sheet['B137'] = 1, case[HOUSEHOLD]
            for row in (HSA_BALANCE, HSA_CONTRIBUTION):
                sheet[f'B{row}'] = case.get(row, 0)
            for row in (*range(DETAILED, CARE_SHARE + 1), input_order.SPOUSE_MARKETPLACE_START_ROW):
                value = case.get(row, plain[row])
                sheet[f'D{row}'], sheet[f'B{row}'] = '=""' if value is None else value, f'=INDEX($D{row}:$F{row},1,$B$4)'
            for staged in input_order.STAGED:
                sheet[f'I{staged.row}'] = 'OK'
            for cell in ('I121', 'I124', 'B125', 'B154'):
                sheet[cell] = f'={build[cell][""]}'
        for number, (detailed, balance, contribution, shares, _) in enumerate(TOLD):
            sheet = book.create_sheet(f'Told {number}')
            for row, value in ((DETAILED, detailed), (HSA_BALANCE, balance), (HSA_CONTRIBUTION, contribution),
                               *zip((BEFORE, WITH_MEDICARE, CARE_SHARE), shares, strict=True)):
                sheet[f'B{row}'] = value
            sheet['B158'] = f'={build["B158"][""]}'
        source, target = self.folder.parent / 'checks.xlsx', self.folder.parent / 'calculated-checks'
        book.save(source)
        target.mkdir()
        found = load_workbook(recalculate(source, target, self.folder.parent / 'checks-profile', parity.SOFFICE, 120), data_only=True)
        refused = 0
        for number, case in enumerate(cases):
            with self.subTest(case=case):
                sheet, reason = found[f'Case {number}'], said(case)
                self.assertEqual((sheet['B125'].value, sheet['B154'].value), ('OK', reason.partition(': ')[2].rstrip('.') or 'OK'))
                refused += bool(reason)
        self.assertEqual(refused, 2 * 2 * 5 + 2 * (4 * 3 + 2))
        for number, (*_, told) in enumerate(TOLD):
            with self.subTest(told=TOLD[number]):
                self.assertEqual(found[f'Told {number}']['B158'].value or '', UNUSED_HSA if told else '')


# The recorded plans that hold money in the account while retired, with each figure the rule set in the first year it moved.
# At 0% the account pays nothing, so the bill is met from other money, or is a cash gap where there is none.
PAYS_LESS: Mapping[str, tuple[int, Mapping[str, float]]] = {
    # An account of 50,000 and care of 50,000 with nothing else: the audit's own case of this finding.
    'audit-control-nonqualified': (2027, {QUALIFIED: 0, PAID: 0, GAP: 50_000, BALANCE: 52_936.08}),
    # These two saved for 24 years. A budget of 22,247.33 is paid from the other accounts, and the HSA goes on growing.
    'audit-age-excess': (2051, {QUALIFIED: 0, PAID: 0, GAP: 0, BALANCE: 1_156_570.25}),
    'audit-other-health': (2051, {QUALIFIED: 0, PAID: 0, GAP: 0, BALANCE: 771_046.83}),
}
# The plans with household budgets and an empty account. Only the amount shown as qualified falls, from the first retired
# year: to 0, or to the Medicare surcharge where the owner is 65 by then.
SHOWN_ONLY: Mapping[int, tuple[str, ...]] = {
    2027: ('audit-age-all', 'audit-edge-liquidate', 'x-ca-single-high-conv', 'x-ca-single-loss-carry', 'x-mo-joint-survivor-sales',
           'x-or-joint-o2-conv', 'x-or-joint-retry', 'x-or-single-o2-conv', 'x-tx-single-retry', 'x-tx-single-zero-basis-exempt'),
    2031: ('x-or-single-loss-late-open',),
    2032: ('audit-claim-employed62',),
    2036: ('audit-age-45', 'audit-age-early', 'audit-claim-claim45'),
    2040: ('x-tx-single-late-open',),
    2051: ('audit-age-base', 'audit-age-cpi', 'audit-age-rmd', 'audit-edge-pay', 'ca-joint', 'ca-single', 'fl-joint', 'fl-single',
           'mo-joint', 'mo-single', 'texas-example', 'tx-joint', 'tx-single'),
    2056: ('audit-age-65', 'audit-other-large'),
    2058: ('audit-age-67',),
}
SURCHARGED: Mapping[str, float] = {'audit-claim-employed62': 1_148.40, 'audit-age-65': 2_408.85, 'audit-age-67': 6_357.40}
HOUSEHOLDS: Mapping[str, int] = {**{name: year for name, (year, _) in PAYS_LESS.items()},
                                 **{name: year for year, names in SHOWN_ONLY.items() for name in names}}


class Movement(chain.ChainTests):
    """What the unit moves, held to the figures typed above and to the reference."""

    TASK = 'cp5-c1'
    MOVED = {
        'households': HOUSEHOLDS,
        'price_paths': {name: None for name in HOUSEHOLDS},
        'readings': {'1': 2051, '2': 2056, '3': 2051},
        'checks': {'age/excess': None, 'control/nonqualified': None},
    }
    CAUSES = (*(chain.Cause('households', name, 'The account pays only qualified care', year, figures)
                for name, (year, figures) in PAYS_LESS.items()),
              *(chain.Cause('households', name, 'Only the amount shown as qualified falls', year,
                            {QUALIFIED: SURCHARGED.get(name, 0), PAID: 0, BALANCE: 0, BUDGET_PART: 0, CARE_PART: 0})
                for year, names in SHOWN_ONLY.items() for name in names))
    FACTS = frozenset({'qualified_medical', 'surcharge_qualifies'})
    FILLED = frozenset({BUDGET_PART, CARE_PART})
    EDITS = {
        'formulas': {'Annual Detail': ('B4',), 'Income_Targeting': ('B31',), 'Inputs': ('B125', 'B154', 'B158', 'I121', 'I124'),
                     'Plan Inputs': ('A3', 'H45'), 'Planning Metrics': ('B25',), 'Risk Results': ('B5',), 'Summary': ('B14',)},
        'literals': {'Healthcare': ('AG3', 'AH3'), 'Inputs': ('A154', 'A158', 'G121', 'G124', 'G144', 'G145'),
                     'Plan Inputs': ('G129', 'G36', 'G45', 'G46', 'H45', 'H46')},
        'looks': {'Annual Detail': ('sheetData',), 'Healthcare': ('conditionalFormatting', 'sheetData'),
                  'Risk Results': ('sheetData',), 'Summary': ('sheetData',)},
        'modules': {
            'EngineFacts': ('(declarations)', 'Budget', 'EngineFacts_Saved', 'HealthCells', 'PersonBudget', 'PrepareFacts', 'YearFacts'),
            'EngineLedger': ('EngineLedger_PathInputs', 'HealthRow', 'PostedAmounts', 'QualifiedPremiums'),
            'EngineLedgerFields': ('EngineLedgerFields_BlankStaged',),
            'EngineSheetRead': ('EngineSheetRead_PrepareBase', 'ReadPlanEntries'),
            'EngineWriter': ('ReportText',)},
    }
    UNUSED = ('hsa_coverage', 'spouse_benefit_amount', 'spouse_claim_age', 'primary_benefit_basis', 'spouse_benefit_basis',
              'primary_birth_month', 'spouse_birth_month', 'primary_prior_sponsor_wages', 'spouse_prior_sponsor_wages',
              'contribution_limits', 'medicare_surcharge', 'social_security_claim_factors', 'earnings_test_exempt', 'senior_deduction')

    def reference(self, plan: chain.Recorded, year: int) -> Mapping[str, float]:
        """The four HSA figures of a year by the reference, on the costs, surcharge and balance recorded for it."""
        return reference(plan.inputs.values, plan, year)

    def test_chain_is_the_engine_now(self) -> None:
        """(a, b) The base and every unit's moves are, by hex, what this tree gives in every population."""
        self.hold_the_engine()

    def test_only_the_named_plans_move(self) -> None:
        """(c) Exactly these plans, facts and new fields move. In all but three plans the qualified amount is all that moves."""
        self.hold_the_named_plans()
        shown = f'ledger.years.audit.Healthcare.{ledger.BY_NAME[QUALIFIED].v170_column}'
        new = {f'field.{BUDGET_PART}', f'field.{CARE_PART}'}
        more = {name for population in ('households', 'older_plans', 'added') for name, entry in self._moved()[population].items()
                if set(entry['fields']) - new - {shown}}
        self.assertEqual(more, set(PAYS_LESS))

    def test_the_first_moved_year(self) -> None:
        """(d) Each plan moves in the year typed here, to the figures typed here."""
        self.hold_each_cause()

    def test_every_moved_year_is_the_reference(self) -> None:
        """(e) In every year of every moved plan the four HSA figures are the reference's, and the year's cash adds up."""
        self.hold_the_reference()

    def test_unused_inputs_change_no_figure(self) -> None:
        """(f) An input or law block no rule uses yet gives the same figures blank and with a value."""
        self.hold_the_unused_inputs()

    def test_only_the_named_edits(self) -> None:
        """(g) The cells and VBA procedures that change are those typed here."""
        self.hold_the_named_edits()

    def test_an_empty_account_moves_no_path(self) -> None:
        """On its six price paths a plan with an empty account keeps every amount but the one shown as qualified.

        The chain holds a path's amounts as one digest, so it cannot say this. Every other amount, the first shortfall age
        and the ending balance are those the same plan has with the shares at 100%, the rule before this unit.
        """
        compared = 0
        for name in sorted(set(HOUSEHOLDS) - set(PAYS_LESS)):
            now = chain.household_inputs(name)
            found, before = (moves.market_figures('price_paths', name, inputs)[0]
                             for inputs in (now, replace(now, values=saved_ledger.as_v170(now.values))))
            with self.subTest(name=name):
                changed = {place.split(':', 1)[-1] for place in found.keys() | before.keys() if found.get(place) != before.get(place)}
                self.assertEqual(changed, {'Healthcare:Q'})
            compared += len(found)
        self.assertGreater(compared, 100_000)

    def test_the_audit_checks(self) -> None:
        """The four checks of the audit's case have their right values, and the July 2026 record stays as it was."""
        case = next(case for case in audit_cases.load(audit_cases.RECORD)['cases'] if case['id'] == 'control/nonqualified')
        fixed = {check['cell']: check['correct'] for check in case['checks'] if check['status'] == 'fixed'}
        self.assertEqual(fixed, {'Summary!B8': 'First shortfall at age 36 (2027).', 'Projection!P6': 0, 'Projection!Z6': 50_000,
                                 'Healthcare!Q6': 0})
        found = {cell: steps[''] for cell, steps in chain.now('checks')[case['id']].items() if cell in fixed}
        self.assertEqual({cell: float.fromhex(value) if isinstance(value, str) else value for cell, value in found.items()},
                         {**fixed, 'Summary!B8': 36})
        self.assertEqual({check['cell']: check['v170'] for check in case['checks'] if check['cell'] in fixed},
                         {'Summary!B8': 'First shortfall at age 65 (2056).', 'Projection!P6': 50_000, 'Projection!Z6': 0,
                          'Healthcare!Q6': 50_000})


if __name__ == '__main__':
    unittest.main()
