"""Task cp5-h5a: the Medicare income surcharge (IRMAA) follows the 2027 table, its boundaries and a forecast of its floors.

The rule, in both healthcare modes and on fixed and variable prices: the tier of a year is the number of floors 1 to 4 that
the income is above, and one more when it reaches floor 5. Each covered person pays the Part B and Part D amounts of the
tier. The figures are those of 2027 times ``f``, the price index of the year over that of 2027, whatever the opening year.
Floors 1 to 4 never go below the minimum of the law and floor 5 never falls; floors are whole thousands, a half up.

``Rule`` holds that in the Python engine against ``reference/medicare.py`` and the hand figures of
``reference/worked_cases.json``. ``Table`` holds the figures on ``Tax_Tables``, ``Written`` the ledger fields the unit
fills and ``InCalc`` the VBA engine.
"""
from __future__ import annotations

import json
import unittest
from collections.abc import Mapping, Sequence
from dataclasses import replace
from fractions import Fraction
from pathlib import Path
from types import MappingProxyType
from typing import Any

from openpyxl import load_workbook

import cp4_gate as gate
import law_sources
import policy_moves as chain
import python_baseline as baseline
import python_baseline_model
import test_policy_c1 as c1
import test_written_rows as written_rows
from policy_reference import LAW, medicare
from risk_engine import facts, ledger
from risk_engine.annual import AnnualModel
from risk_engine.plan_inputs import PlanInputs

HAND = json.loads((Path(__file__).parent / 'reference' / 'worked_cases.json').read_text(encoding='utf-8'))
SURCHARGE, SHOWN = 'healthcare.medicare_income_surcharge', 'projection.irmaa_surcharge'
EACH, INCOME, LOOKBACK_STATUS = (f'healthcare.irmaa_{name}' for name in ('per_beneficiary', 'lookback_magi', 'lookback_filing_status'))
TIERS = ('projection.surcharge_tier_primary', 'projection.surcharge_tier_spouse')
SINGLE, JOINT = (tuple(f'year_policy.surcharge_floor_{status}_{place}' for place in range(1, 6)) for status in ('single', 'joint'))
AMOUNTS = tuple(f'year_policy.surcharge_amount_{place}' for place in range(1, 6))
BASE_YEAR = 'year_policy.surcharge_base_year'
FILLED = frozenset((*TIERS, *SINGLE, *JOINT, *AMOUNTS, BASE_YEAR))
CENT = 0.005
# A price index of 2028 that puts floor 1 exactly halfway between 112,000 and 113,000, and one that does so once it is in cents.
TIE, NEAR_TIE = 500 / 112_000, 499.996 / 112_000


def insured(first: float, second: float = 0, inflation: float = 0.025, **changes: Any) -> PlanInputs:
    """Return a retired Single of 67 in 2027 with Medicare and costs by person.

    ``first`` is the income of the 2025 return, which 2027 tests, and ``second`` that of 2026, which 2028 tests.
    """
    return c1.household(1960, **{'r26': 0, 'r31': 0, 'r101': 1, 'r102': 3, 'r106': 3_000, 'r108': 2_600, 'r122': first, 'r123': second,
                                 'r138': 'Single', 'r139': 'Single', 'r140': 2025, 'r141': 2026, 'r14': inflation, 'r53': 70, **changes})


def couple(first: float, second: float = 0, inflation: float = 0.025, **changes: Any) -> PlanInputs:
    """Return such a couple of 67 and 67, both with Medicare and with joint returns."""
    return insured(first, second, inflation, **{'r9': 66, 'r103': 3, 'r107': 3_000, 'r109': 2_600, 'r138': 'MFJ', 'r139': 'MFJ',
                                                **c1.JOINT, **changes})


def opened_later(inputs: PlanInputs) -> PlanInputs:
    """Return such a plan two years later: it opens in 2028, and its past returns are those of 2027 and 2028."""
    return replace(inputs, values=MappingProxyType({**inputs.values, 130: 2028, 140: 2027, 141: 2028}))


def plan(inputs: PlanInputs) -> chain.Priced:
    """Price a household."""
    return chain.price(c1.model(inputs))


def dollars(found: chain.Priced, year: int, field: str = SURCHARGE) -> float:
    """Return a ledger amount of a year to the cent."""
    return round(float(found.ledger(field, year)), 2)


def words(found: chain.Priced, year: int, fields: Sequence[str]) -> str:
    """Write a year's fields as the hand figures do."""
    return ' '.join(f'{round(found.ledger(field, year), 6):.10g}' for field in fields)


def growth(values: Mapping[int, Any], year: int) -> Fraction:
    """Return the price index of a year over that of 2027 at the entered inflation rate."""
    return (1 + Fraction(values[14])) ** (year - 2027)


def people(values: Mapping[int, Any], opening: int, year: int) -> tuple[str, tuple[bool, bool]]:
    """Return the household's filing status in a year and who of the two is covered, from the entries alone."""
    step = year - opening
    age, spouse = int(values[8]) + step, int(values[9]) + step
    both = values[137] != 'Single' and age <= values[54]
    starts = (values[104], values[105]) if values[101] == 1 else (65, 65)
    first, second = (age >= values[10] and start < 126 and own >= start for own, start in zip((age, spouse), starts, strict=True))
    return 'mfj' if both else 'single', (first, second and both)


def tested(values: Mapping[int, Any], found: Any, year: int) -> tuple[Fraction, str]:
    """Return the income and the status a year's surcharge tests: with costs by person those of the return two years back.

    With yearly budgets the engine still uses the year's own status, and an income of 0 in the first two years. That is
    interim: task cp5-h5b brings the past returns to that mode.
    """
    step = year - found.opening
    detailed = values[101] == 1
    if step <= 2:
        entered = {'MFJ': 'mfj', 'Single': 'single'}.get(values[137 + step], '')
        return (Fraction(values[121 + step]), entered) if detailed else (Fraction(0), people(values, found.opening, year)[0])
    exempt = Fraction(values[46]) * (1 + Fraction(values[14])) ** (step - 2)
    income = Fraction(found.ledger('projection.federal_agi', year - 2)) + exempt
    return income, people(values, found.opening, year - 2 if detailed else year)[0]


def reference(values: Mapping[int, Any], found: Any, year: int) -> dict[str, float]:
    """Return the surcharge, the tiers and the table of a year by the independent reference, on that plan's past income."""
    f = growth(values, year)
    income, status = tested(values, found, year)
    covered = people(values, found.opening, year)[1]
    floors = {name: medicare.floors(LAW, name, f) for name in ('single', 'mfj')}
    amounts = medicare.yearly_amounts(LAW, f)
    tier = medicare.tier(floors[status], income) if any(covered) else 0
    shown = {SURCHARGE: amounts[tier] * sum(covered), **{field: tier * own for field, own in zip(TIERS, covered, strict=True)},
             **dict(zip(SINGLE, floors['single'], strict=True)), **dict(zip(JOINT, floors['mfj'], strict=True)),
             **dict(zip(AMOUNTS, amounts[1:], strict=True)), BASE_YEAR: 2027}
    return {field: float(figure) for field, figure in shown.items()}


def on_path(inputs: PlanInputs, inflation: Sequence[float]) -> AnnualModel:
    """Build the model of a household on a path of inflation rates, one a plan year."""
    return AnnualModel.from_facts(inputs, facts.plan_facts(inputs, inflation))


class Rule(unittest.TestCase):
    """The tier, the floors and the amounts, in the Python engine."""

    def hold(self, inputs: PlanInputs, found: chain.Priced) -> int:
        """Every year of a plan is the reference's. Return the number of years with a surcharge."""
        shown = {(year, field): (found.ledger(field, year), figure)
                 for year in c1.years(found) for field, figure in reference(inputs.values, found, year).items()}
        self.assertEqual({place: pair for place, pair in shown.items()
                          if pair[0] is None or abs(pair[0] - pair[1]) > 1e-9 * max(1, abs(pair[1]))}, {})
        return sum(found.ledger(SURCHARGE, year) > 0 for year in c1.years(found))

    def test_tier_edges_2027(self) -> None:
        """The published floors and amounts of 2027. Income equal to floor 1 is below it, and income equal to floor 5 has reached it."""
        for text in ('112000', '112000.01', '140500', '141000', '499999.99', '500000'):
            with self.subTest(income=text):
                self.assertEqual(dollars(plan(insured(float(text))), 2027), float(HAND[f'h5a.single_2027.{text}']))
        found = plan(insured(140_500))
        self.assertEqual((words(found, 2027, SINGLE), words(found, 2027, JOINT)),
                         (HAND['h5a.floors_2027.single'], HAND['h5a.floors_2027.mfj']))
        self.assertEqual(words(found, 2027, AMOUNTS), HAND['h5a.yearly_2027'])
        self.assertEqual([dollars(plan(couple(income)), 2027) for income in (230_000, 220_000)], [2_378.40, 0])
        # Every floor of both returns: at it, a cent above and a cent below.
        for household, status in ((insured, 'single'), (couple, 'mfj')):
            for place, floor in enumerate(medicare.floors(LAW, status), 1):
                for income in (float(floor) - 0.01, float(floor), float(floor) + 0.01):
                    with self.subTest(status=status, floor=place, income=income):
                        held = household(income)
                        found = plan(held)
                        self.hold(held, found)
                        self.assertEqual(found.ledger(TIERS[0], 2027), place if income > floor or income == floor and place == 5 else place - 1)

    def test_forecast_2028(self) -> None:
        """At 2.5% the floors of 2028 are 115,000 to 513,000 for a Single, a couple's are multiples of them, and amounts keep their cents."""
        for text in ('115000', '115000.01', '512999.99', '513000'):
            with self.subTest(income=text):
                self.assertEqual(dollars(plan(insured(0, float(text))), 2028), float(HAND[f'h5a.single_2028.{text}']))
        held = couple(0, 230_000.01)
        found = plan(held)
        self.assertEqual((words(found, 2028, SINGLE), words(found, 2028, JOINT)),
                         (HAND['h5a.floors_2028.single'], HAND['h5a.floors_2028.mfj']))
        self.assertEqual(dollars(found, 2028), 2_437.86)  # 1,218.93 for each of two
        self.hold(held, found)

    def test_half_ties(self) -> None:
        """A floor halfway between two thousands goes up, and it is taken to the cent before it is taken to the thousand."""
        for rate, name in ((TIE, 'tie_goes_up'), (NEAR_TIE, 'cents_before_thousands')):
            with self.subTest(name=name):
                found = plan(insured(0, 113_000, rate))
                self.assertEqual((words(found, 2028, SINGLE[:1]), dollars(found, 2028)), (HAND[f'h5a.{name}'], 0))
                self.assertGreater(dollars(plan(insured(0, 113_000.01, rate)), 2028), 1_000)

    def test_statutory_minimum(self) -> None:
        """When prices halve, floors 1 to 4 stop at the minimum of the law, floor 5 stays and the amounts halve."""
        for held in (insured(0, 85_000, -0.5), insured(0, 85_000.01, -0.5), insured(0, 499_999.99, -0.5), couple(0, 750_000, -0.5)):
            found = plan(held)
            self.assertEqual(words(found, 2028, SINGLE), HAND['h5a.floors_at_half_the_prices'])
            self.assertEqual(found.ledger(JOINT[4], 2028), 750_000)
            self.assertAlmostEqual(found.ledger(AMOUNTS[0], 2028), 1_189.20 / 2, delta=1e-9)
            self.hold(held, found)

    def test_variable_prices(self) -> None:
        """A path of inflation has its own floors and amounts from 2028 on, by the same rule. In 2027 they are the published ones."""
        held = insured(140_500, 140_500)
        rates = (0.07, 0.01, -0.03, 0.09)
        model = on_path(held, rates)
        f = Fraction(1)
        for place, period in enumerate(model.periods):
            f *= 1 + Fraction(rates[place]) if place else 1
            with self.subTest(year=period.sheet.year):
                self.assertEqual(period.surcharge.single, tuple(map(float, medicare.floors(LAW, 'single', f))))
                self.assertEqual(period.surcharge.joint, tuple(map(float, medicare.floors(LAW, 'mfj', f))))
                for amount, figure in zip(period.surcharge.amounts, medicare.yearly_amounts(LAW, f), strict=True):
                    self.assertAlmostEqual(amount, float(figure), delta=1e-9)
        paid = [year.audit['Healthcare']['L'] for year in model.run(model.baseline_returns, audit=True).years]
        self.assertEqual([round(amount, 2) for amount in paid], [1_189.20, round(1_189.20 * 1.01, 2), 0, 0])
        # A path that repeats the entered rate is the base plan, bit for bit.
        self.assertEqual([period.surcharge for period in on_path(held, (0.025,) * 4).periods],
                         [period.surcharge for period in c1.model(held).periods])

    def test_late_opening_plan(self) -> None:
        """A plan that opens in 2028 has the floors of 2027 raised by two years of inflation in 2029, on fixed and variable prices."""
        held = opened_later(insured(118_000, 118_000.01))
        found = plan(held)
        self.assertEqual((found.ledger(BASE_YEAR, 2029), words(found, 2029, SINGLE)), (2027, '118000 148000 186000 223000 525000'))
        self.assertEqual((found.ledger(SURCHARGE, 2029), found.ledger(SURCHARGE, 2030)), (0, 0))
        self.hold(held, found)
        self.assertGreater(dollars(plan(opened_later(insured(118_000.01))), 2029), 1_200)
        # On a path the years before the opening keep the entered rate, and the path starts in 2029.
        rates = (0.07, 0.01, -0.03, 0.09)
        f = Fraction(1.025)
        for period, rate in zip(on_path(held, rates).periods, rates, strict=True):
            f *= 1 + Fraction(rate)
            self.assertEqual(period.surcharge.single, tuple(map(float, medicare.floors(LAW, 'single', f))))

    def test_both_healthcare_modes_use_one_rule(self) -> None:
        """With yearly budgets the year's own income sets the tier two years later. Interim: the first two years test an income of 0."""
        compared = 0
        for income in (0, 100_000, 125_000, 160_000, 260_000, 600_000):
            for birth, changes in ((1960, {}), (1960, {'r9': 63, **c1.JOINT}), (1960, {'r9': 68, 'r54': 69, **c1.JOINT}), (1964, {'r10': 64})):
                with self.subTest(income=income, birth=birth, changes=changes):
                    held = c1.household(birth, **{'r14': 0.03, 'r52': income, 'r46': 4_000, 'r87': 0, 'r88': 125, 'r53': 75, **changes})
                    found = plan(held)
                    compared += self.hold(held, found)
                    self.assertEqual([found.ledger(SURCHARGE, year) for year in (2027, 2028)], [0, 0])
        self.assertGreater(compared, 60)

    def test_the_hsa_pays_the_surcharge_from_65(self) -> None:
        """The surcharge is qualified from the year the account's owner is 65, and the medical reserve never is."""
        for birth, spouse, qualified in ((1963, 65, 0), (1962, 60, 1_189.20), (1962, 65, 2_378.40)):
            with self.subTest(birth=birth, spouse=spouse):
                held = couple(230_000, **{'r8': 2026 - birth, 'r9': spouse, 'r10': 2026 - birth, 'r53': 2030 - birth, 'r31': 50_000,
                                          'r106': 0, 'r107': 0, 'r108': 0, 'r109': 0})
                self.assertEqual(dollars(plan(held), 2027, c1.QUALIFIED), qualified)
        held = insured(140_500, r31=50_000)
        years = {year.age: (year.medical_index, 0.0) for year in facts.plan_facts(held).years}
        plain, reserved = c1.model(held), c1.model(held)
        reserved.hold_medical_reserve(20_000, years)
        plain_year, year = (chain.price(model) for model in (plain, reserved))
        self.assertAlmostEqual(year.ledger(c1.COST, 2027), 20_000 * years[67][0], delta=1e-8)  # The surcharge is inside the reserve.
        self.assertEqual((year.ledger(SURCHARGE, 2027), year.ledger(c1.QUALIFIED, 2027)),
                         (plain_year.ledger(SURCHARGE, 2027), plain_year.ledger(c1.QUALIFIED, 2027)))


class Table(unittest.TestCase):
    """The figures on ``Tax_Tables``."""

    def test_the_2026_figures(self) -> None:
        """No plan year uses the 2026 column. Its yearly amounts are the reference's, so tier 4 of Part B is 446.30 in both tables."""
        held = law_sources.FIGURES
        yearly = [round((float(held[f'B{row}']) + float(held[f'B{row + 5}'])) * 12, 6) for row in range(451, 456)]
        self.assertEqual(' '.join(f'{amount:.10g}' for amount in yearly), HAND['h5a.yearly_2026'])
        sheet = load_workbook(gate.authored())['Tax_Tables']
        self.assertEqual((sheet['C93'].value, sheet['B454'].value), (446.3, 446.3))
        self.assertEqual([round((sheet[f'C{row}'].value + sheet[f'D{row}'].value) * 12, 2) for row in range(90, 95)],
                         [float(word) for word in HAND['h5a.yearly_2026'].split()])

    def test_the_notes_name_the_table_in_use(self) -> None:
        """The block is used by the plan, and neither table says any more that the older one is."""
        block = law_sources.BLOCKS['medicare_surcharge']
        self.assertEqual(block.status, 'Used by the plan')
        sheet = load_workbook(gate.authored())['Tax_Tables']
        texts = ' '.join(str(sheet[f'{column}{row}'].value) for column in 'ABCDEFGH' for row in (*range(87, 96), *range(181, 188),
                                                                                                 *range(block.first, block.last + 1)))
        self.assertNotIn('Until a later version uses this table', texts)
        self.assertNotIn('446.40', texts)
        for row in (87, 181):
            self.assertIn('not used by the plan', str(sheet[f'A{row}'].value))

    def test_a_missing_figure_is_refused(self) -> None:
        """A blank figure of the 2027 table, of the minimum floors or of the rounding stops the plan and names the cell."""
        held = insured(0)
        for cell in ('C441', 'C445', 'C451', 'C460', 'B461', 'B464', 'B465'):
            with self.subTest(cell=cell), self.assertRaisesRegex(ValueError, f'Tax_Tables!{cell}'):
                c1.model(replace(held, sources=MappingProxyType({**held.sources, cell: None})))
        for step in (0, -1_000):
            with self.subTest(step=step), self.assertRaisesRegex(ValueError, 'Tax_Tables!B465'):
                c1.model(replace(held, sources=MappingProxyType({**held.sources, 'B465': step})))


class Written(unittest.TestCase):
    """The 18 ledger fields the unit fills, in the Python view."""

    def test_the_fields_are_written(self) -> None:
        """Every year has its table and each person a tier: 0 for one who is not covered, and in the opening row."""
        self.assertFalse(FILLED & set(ledger.STAGED))
        found = plan(couple(230_000, 300_000, r9=62))
        self.assertEqual([tuple(found.ledger(field, year) for field in TIERS) for year in range(2026, 2031)],
                         [(0, 0), (1, 0), (2, 0), (0, 0), (0, 0)])
        for year in c1.years(found):
            self.assertEqual([field for field in FILLED if found.ledger(field, year) is None], [])
            self.assertEqual(found.ledger(BASE_YEAR, year), 2027)

    def test_the_shown_amounts_agree(self) -> None:
        """The surcharge on Projection and Healthcare is the amount of the tier for each covered person."""
        found = plan(couple(300_000, 760_000))
        for year in c1.years(found):
            tier = found.ledger(TIERS[0], year)
            each = found.ledger(AMOUNTS[int(tier) - 1], year) if tier else 0
            self.assertEqual((found.ledger(EACH, year), found.ledger(SURCHARGE, year), found.ledger(SHOWN, year)), (each, 2 * each, 2 * each))
        self.assertEqual([found.ledger(TIERS[1], year) for year in (2027, 2028)], [2, 4])


def cases() -> dict[str, PlanInputs]:
    """Return the plans both engines price: each floor, the forecast, the ties, falling prices, a late opening and both modes."""
    found = {f'h5a-2027-{place}-{side}': household(float(floor) + step, float(floor) * 1.025)
             for household, side_of in ((insured, 'single'), (couple, 'mfj'))
             for place, floor in enumerate(medicare.floors(LAW, side_of), 1) for side, step in ((f'{side_of}-at', 0), (f'{side_of}-over', 0.01))
             if place in (1, 5)}
    simple: Mapping[str, Any] = {'r14': 0.03, 'r52': 260_000, 'r46': 4_000, 'r87': 0, 'r88': 125, 'r53': 75, 'r31': 50_000}
    return {
        **found,
        **{f'h5a-2028-{text}': insured(0, float(text)) for text in ('115000', '115000.01', '512999.99', '513000')},
        'h5a-tie': insured(0, 113_000, TIE), 'h5a-near-tie': insured(0, 113_000, NEAR_TIE),
        'h5a-half-prices': insured(0, 85_000.01, -0.5), 'h5a-half-prices-couple': couple(0, 750_000, -0.5),
        'h5a-late-opening': opened_later(insured(118_000.01, 118_000.01)),
        'h5a-one-covered': couple(300_000, 300_000, r9=62),
        'h5a-simple': c1.household(1960, **simple),
        'h5a-simple-couple': c1.household(1960, **simple, r9=63, r54=70, **c1.JOINT),
        'h5a-simple-works-first': c1.household(1964, **{**simple, 'r10': 66, 'r12': 30_000, 'r36': 20_000}),
        'h5a-control-medicare': python_baseline_model.inputs(baseline.read('audit-control-medicare')),
        'h5a-survivor-health': python_baseline_model.inputs(baseline.read('x-ks-joint-survivor-health')),
    }


class InCalc(written_rows.LedgerInCalc):
    """The rule in the VBA engine, in LibreOffice."""

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every ledger value of each case is Python's by hex, with the unused rows filled in and the 18 new fields written."""
        numbers = {written_rows.NAMES.index(field) + 1: field for field in FILLED}
        for name, held in cases().items():
            entries = {**c1.STAGED_ENTRIES, **(c1.JOINT_ENTRIES if held.values[137] == 'Joint' else {})}
            with self.subTest(name=name):
                found = self.compare(name, replace(held, values=MappingProxyType({**held.values, **entries})), (None,))
                self.assertEqual({field for number, field in numbers.items() if number not in {key[3] for key in found}}, set())


if __name__ == '__main__':
    unittest.main()
