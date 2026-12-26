"""Hold two release laws to the Python engine on the engine build (cutover unit K9-3).

Each was a script the release workflow ran in Calc on the v1.7.0 formula workbook. The script's
entries are laid over the fresh engine build's own, the Python engine prices them, and each
figure is compared with the script's expectation as the script compared it: the survivor figures
exactly, the Marketplace figures within 0.0000001. Nothing is recalculated. The test reads an
engine build: name one in ``RISK_FRESH_WORKBOOK``, or the fixture builds one with LibreOffice.

Only a figure read from the engine's output and compared with the script's expectation is
counted, and ``cutover.dispositions.HELD`` states each count. What the scripts read from a cell
that only the formula model has is named in the two rows of ``cutover.dispositions.RETIRED``.

- ``SurvivorShare`` (``tests/survivor_floor_acceptance.py``): a survivor pays the entered
  survivor share of the household's healthcare costs and of the medical cash reserve, and
  receives the entered share of the combined Social Security benefit.
- ``MarketplaceGuideline`` (``tests/aca_inflation_acceptance.py``): the Marketplace income
  guideline of a coverage year follows the path's prices to the end of the year before, so that
  year's own inflation cannot move it, and the premium credit is decided against that guideline.

A path's figures are read from the path's own periods and audited years. The engine writes no
opening row for a market path, so the base plan's opening row is held instead: its year, its
price index and its four Marketplace zeros.
"""

from __future__ import annotations

from dataclasses import replace
from pathlib import Path
from typing import Any
import unittest

from aca_inflation_acceptance import CASES, RATES
import base_population
from cutover.dispositions import HELD
from fixtures import COMMON
import fresh_risk_fixture
import input_order
from risk_engine import facts, market
from risk_engine.annual import AnnualModel, YearResult
from risk_engine.plan_inputs import PlanInputs, load_plan_inputs
from shared_state_baseline import zero_returns
import xlsx_acceptance

# aca_inflation_acceptance compared numbers within this; survivor_floor_acceptance compared exactly.
MARKETPLACE_TOLERANCE = 0.0000001
# survivor_floor_acceptance: the combined Social Security benefit and the survivor's share of healthcare costs.
SURVIVOR_CASES = ((20000, .75), (0, .60))
SURVIVOR_BENEFIT_SHARE = .60
MEDICAL_COST, MEDICAL_RESERVE, RESERVE_STRESS = 4000, 18000, 2206
# aca_inflation_acceptance: at 300% to 400% of the guideline the 2027 contribution rate is 10.22%; above 400% no credit.
CONTRIBUTION_RATE = .1022
ENTERED_INFLATION = .025
LAW_YEAR = 2026


def plan(book: Path, inputs: dict[str, Any], settings: dict[str, Any]) -> PlanInputs:
    """Read the engine build with a script's entries laid over its own, as the script selected them."""
    entered = {**COMMON['Inputs'], **xlsx_acceptance.joint_fixture_selection(book), **inputs}
    routed = input_order.route_entries({'Inputs': entered, 'Risk_Settings': settings}, ordered=True, held=input_order.EXAMPLE_ENTRIES)
    return load_plan_inputs(book, overrides=routed)


def path(inputs: PlanInputs, code: int) -> market.PathSpec:
    """One path of the plan's market run, by its code."""
    found, = (spec for spec in market.path_specs(inputs, facts.assumptions(inputs), pairs=inputs.risk.pairs)
              if spec.code == code)
    return found


def audited(inputs: PlanInputs, spec: market.PathSpec) -> tuple[AnnualModel, tuple[YearResult, ...]]:
    """Price the plan on a path and return its model and its audited years."""
    model = market.path_model(inputs, spec)
    return model, tuple(model.run(spec.returns, audit=True).years)


class EngineBuild(unittest.TestCase):
    """The fresh engine build, and a count of the script figures a test holds."""

    book: Path
    delta: float | None = None

    @classmethod
    def setUpClass(cls) -> None:
        """Read the fresh engine build."""
        cls.book = fresh_risk_fixture.fresh_risk_workbook()

    def setUp(self) -> None:
        """Start the count of held figures."""
        self.held = 0

    def hold(self, label: str, actual: object, expected: object) -> None:
        """Hold one figure of the engine's output to its script's expectation, as the script compared it."""
        if self.delta is None or isinstance(expected, str):
            self.assertEqual(actual, expected, label)
        else:
            self.assertIn(type(actual), (int, float), label)
            self.assertAlmostEqual(actual, expected, delta=self.delta, msg=label)
        self.held += 1


class SurvivorShare(EngineBuild):
    """The survivor's share of healthcare costs and of Social Security are separate entries."""

    def test_survivor_pays_the_entered_share_of_medical_costs_and_reserve(self) -> None:
        """Both script cases at ages 67 and 68, on the medical reserve stress, each figure exactly."""
        for combined, share in SURVIVOR_CASES:
            with self.subTest(combined=combined, share=share):
                inputs = plan(self.book, {
                    'D8': 66, 'D9': 66, 'D10': 67, 'D53': 68, 'D54': 66, 'D43': MEDICAL_COST, 'D44': combined, 'D45': 67,
                    'D55': SURVIVOR_BENEFIT_SHARE, 'D57': share, 'D101': 0, 'B132': 0,
                    **zero_returns('D', joint=True, opening=2026)}, {'B29': 1})
                benefit = SURVIVOR_BENEFIT_SHARE * combined
                self.hold('Survivor share of Social Security', inputs.values[55], SURVIVOR_BENEFIT_SHARE)
                self.hold('Survivor healthcare share', inputs.values[57], share)
                spec = path(inputs, RESERVE_STRESS)
                self.assertEqual((spec.inflation, spec.end_age, spec.medical_floor, spec.flexible),
                                 ((0.0, 0.0), 68, MEDICAL_RESERVE, False))
                model, years = audited(inputs, spec)
                self.assertEqual([year.age for year in years], [67, 68])
                for period, year in zip(model.periods, years, strict=True):
                    gross = year.audit['Healthcare']['P']
                    self.assertTrue(period.survivor)
                    self.hold('Survivor filing', period.filing_status, 'Single')
                    self.hold('Social Security received', period.social_security, benefit)
                    self.hold('Medical cost before reserve', period.medical, MEDICAL_COST * share)
                    self.hold('Gross medical costs', gross, MEDICAL_RESERVE * share)
                    # The engine adds the reserve inside the year and writes gross medical costs only, so the
                    # reserve is the difference of the two figures above: checked, and not counted.
                    self.assertEqual(gross - period.medical, (MEDICAL_RESERVE - MEDICAL_COST) * share)
        self.assertEqual(self.held, 2 * (2 + 2 * 4))
        self.assertEqual(self.held, HELD['survivor'])


class MarketplaceGuideline(EngineBuild):
    """A coverage year's Marketplace guideline follows the path's prices to the end of the year before."""

    delta = MARKETPLACE_TOLERANCE

    def test_guideline_follows_each_path_s_prior_year_prices(self) -> None:
        """The four script cases over three coverage years of unequal inflation, each figure within 0.0000001."""
        for opening, death, filing, guidelines, base_guidelines in CASES:
            with self.subTest(opening=opening, death=death):
                inputs = plan(self.book, {
                    'B130': opening, 'B132': ENTERED_INFLATION, 'D14': ENTERED_INFLATION, 'D37': 100000, 'D52': 85000,
                    'D53': 57, 'D54': death, 'D101': 1, 'D102': 1, 'D103': 0, 'D106': 25000, 'D116': 1, 'D117': 0,
                    'D119': 24000}, {'B29': 1, 'B32': 1})
                # The script replaced the first path's three inflation rates and kept everything else of the path.
                spec = replace(path(inputs, 1), inflation=RATES)
                model, years = audited(inputs, spec)
                base = base_population.price(inputs)[0].cells
                for column in 'MNOR':
                    self.hold(f'Base opening row {column}', base['Healthcare', 5, column], 0)
                self.hold('Opening balance year', base['Healthcare', 5, 'A'], opening)
                # Changing a coverage year's own inflation must leave that year's guideline unchanged.
                for index, rates in enumerate(((-.02, RATES[1], RATES[2]), (RATES[0], .08, RATES[2]))):
                    shocked = market.path_model(inputs, market.PathSpec(0, (), rates, 57, 0.0, False))
                    self.hold('Same-year shock', shocked.periods[index].aca[2], guidelines[index])
                # The row before each coverage year, as year, tax price index and price level: the base plan's
                # opening row, then the path's own years. The script read them from the trial's rows.
                before = [tuple(base['Projection', 5, column] for column in 'BHG'),
                          *((year.year, period.tax_index, period.cpi)
                            for period, year in zip(model.periods, years, strict=True))]
                # The script's expectation: the entered rate to the opening year, then the path's own rates.
                prior_prices = (1 + ENTERED_INFLATION) ** (opening - LAW_YEAR)
                for index, (period, year) in enumerate(zip(model.periods, years, strict=True)):
                    premium, benchmark, guideline = period.aca
                    care = year.audit['Healthcare']
                    magi = care['AC']
                    prior_year, prior_index, prior_level = before[index]
                    self.hold('Coverage year', year.year, opening + 1 + index)
                    self.hold('Year of the guideline price index', prior_year, opening + index)
                    self.hold('Prior year price index', prior_index, prior_prices)
                    prior_prices *= 1 + RATES[index]
                    self.hold('Path filing', period.filing_status, filing[index])
                    self.hold('Annual inflation', period.cpi / prior_level - 1, RATES[index])
                    self.hold('Base guideline', base['Healthcare', 6 + index, 'O'], base_guidelines[index])
                    self.hold('Path guideline', guideline, guidelines[index])
                    self.assertGreater(min(premium, benchmark), 0)
                    self.assertGreaterEqual(magi, 3 * guidelines[index],
                                            'the fixture needs income in or above the 300% band')
                    # The script's own rule, on its own guideline: the engine's guideline decides nothing here.
                    credit = (min(premium, max(0, benchmark - CONTRIBUTION_RATE * magi))
                              if magi <= 4 * guidelines[index] else 0)
                    self.hold('Marketplace credit', care['R'], credit)
                    self.hold('Credit funding spending', year.audit['Cash_Flow']['AC'], credit)
                    self.hold('Credit by the year\'s tax rule', period.year_tax.premium_credit(magi, *period.aca), credit)
                    if (opening, death, year.year) == (2026, 999, 2028):
                        self.hold('Credit lost under the former current-year index', care['R'], 16002.085)
                        self.assertGreater(magi, 4 * 21640 * .95, 'the fixture must tell the two sides of 400% apart')
        self.assertEqual(self.held, 4 * (5 + 2 + 3 * 10) + 1)
        self.assertEqual(self.held, HELD['marketplace'])


if __name__ == '__main__':
    unittest.main()
