"""A longevity path must use its own two covered years even when the base ends sooner."""
from __future__ import annotations

from pathlib import Path
from unittest import TestCase
from unittest.mock import patch

import input_order
import python_baseline_model
from python_baseline import published_workbook
from risk_engine import scenario
from risk_engine.ledger import HEALTHCARE_MEDICARE_INCOME_SURCHARGE as SURCHARGE
from risk_engine.facts import assumptions, plan_facts
from risk_engine.market import path_specs, priced_model
from risk_engine.plan_inputs import PlanInputs
from risk_engine.scenario import Cell, ScenarioError
from state_filing import MAX_STRESS_END_AGE


def household(end: int, **more: Cell) -> PlanInputs:
    """The active Single plan with known 2025 and 2026 returns, one year before Medicare."""
    edits = {'D8': 64, 'D53': end, 'D101': 1, 'D104': 65, 'D25': 1000000, 'D51': 1000000,
             'D138': 'Single', 'D122': 0, 'D140': 2025, 'D139': 'Single', 'D123': 500000, 'D141': 2026}
    return python_baseline_model.entered({'Plan Inputs': input_order.fixture_entries(edits | more, input_order.V1_VERSION)})


class LongevityHistory(TestCase):
    """Regression coverage for both dated returns, their consumers and the coverage sentinel."""

    def test_age_66_surcharge_is_independent_of_base_length(self) -> None:
        """A constant longevity case must have the same surcharges, tax and funding in every year."""
        import market_history as proof
        short, long = household(65), household(66)
        self.assertEqual([len(plan_facts(i).years) for i in (short, long)], [1, 2])
        for code, age in ((2203, 100), (2204, 105)):
            results = []
            for plan in (long, short):
                spec = next(s for s in path_specs(plan, assumptions(plan), pairs=1) if s.code == code)
                self.assertEqual(spec.end_age, age)
                model = priced_model(plan, spec)
                path = model.run(spec.returns, audit=True)
                self.assertEqual(path.years[1].audit[SURCHARGE.sheet][SURCHARGE.column], proof.TIER_4_IN_2028)
                self.assertTrue(model.periods[1].irmaa_single)
                results.append(path)
            self.assertEqual(*results)

    def test_unused_in_base_still_binds_the_input_identity(self) -> None:
        """A stress-only change matters to the digest, without lengthening or repricing the first year."""
        high = household(65)
        low = household(65, D123=0)
        self.assertNotEqual(high.digest, low.digest)
        self.assertEqual(plan_facts(high).years, plan_facts(low).years)
        for last in (64, 65, 66):
            inputs = household(last, D122=100000)
            self.assertEqual(tuple(inputs.values[r] for r in (122, 138, 140, 123, 139, 141)),
                             (100000, 'Single', 2025, 500000, 'Single', 2026))

    def test_required_and_unused_dates(self) -> None:
        """Require only covered returns. The 126 marker never creates a Medicare beneficiary."""
        with self.assertRaisesRegex(ScenarioError, '^Plan Inputs!D107: '):
            household(65, D141=None)
        for plan in (household(65, D104=126), household(65, D10=67),
                     household(105, D8=104, D104=106)):
            self.assertEqual(tuple(plan.values[r] for r in (123, 139, 141)), (-1, None, None))
        # With yearly budgets the same retired person of 65 needs the same return.
        self.assertEqual(tuple(household(65, D101=0).values[r] for r in (123, 139, 141)), (500000, 'Single', 2026))

    def test_cached_route_keeps_the_validated_history(self) -> None:
        """The native saved-scenario reader must pass its validated inputs to pricing and the digest."""
        with (patch.object(scenario, '_read_irmaa_history', wraps=scenario._read_irmaa_history) as history,
              patch.object(scenario, '_digest', wraps=scenario._digest) as digest):
            scenario.load_state_runtime_scenario(published_workbook())
        self.assertEqual(history.call_args.kwargs['end_age'], MAX_STRESS_END_AGE)
        self.assertIs(history.call_args.args[2], digest.call_args.args[0])

    def test_horizon_source(self) -> None:
        """The VBA reader must use the same longest longevity stress as both path implementations."""
        source = Path(__file__).resolve().parents[1] / 'tools' / 'vba' / 'engine'
        reader = (source / 'EngineSheetRead.bas').read_text('ascii')
        self.assertIn(f'Const HISTORY_END_AGE As Long = {MAX_STRESS_END_AGE}', reader.split('Private Sub ReadPlanEntries', 1)[1])
        self.assertIn('If ReturnUsed(held, k, historyAge) > 0 Then', reader)
        self.assertIn(f'Const LONGER_LIFE As Long = {MAX_STRESS_END_AGE}', (source / 'EnginePaths.bas').read_text('ascii'))

    def test_displayed_base_rows_require_medicare_cost(self) -> None:
        """Compare only funded, complete one- and two-year plans after a withheld display."""
        import market_history as proof

        for age, years in ((65, 1), (66, 2)):
            inputs = python_baseline_model.entered({'Plan Inputs': proof.edits(age, version=input_order.V1_VERSION)['Plan Inputs']})
            self.assertEqual(inputs.values[108], 3000)
            self.assertEqual(len(plan_facts(inputs).years), years)
            self.assertEqual(proof.display(inputs), {
                ('Report_Data', 'Q2'): float(years + 1), ('Healthcare', 'T6'): 'OK',
                **({('Healthcare', 'T7'): 'OK'} if years == 2 else {})})
        self.assertEqual(proof.STATUS_CELLS, ('T6', 'T7'))
        self.assertEqual(proof.commands()[:3], [
            'call CalculatePlan', f'capture withheld ?Engine_State!B2 ?Report_Data!Q2 {proof.STATUS.sheet}!T6:T7',
            f'plan 4 {input_order.ROWS[108]} n {proof.fixture.encode(3000.)}'])

    def test_disposable_driver_checks_both_horizons(self) -> None:
        """A saved context or code cannot substitute for an actual path read or its exact results."""
        import market_history as proof

        outcomes = [f'call {action} -> done|' for _ in range(2)
                    for action in ('CalculatePlan', 'CalculateMarket', 'ViewPath')]
        outcomes.insert(0, 'call CalculatePlan -> done|')
        outcomes.extend(['call CalculatePlan -> done|', 'call CalculateMarket -> failed|Check the market assumptions.'])
        proof.outcomes(outcomes)
        for missing in range(len(outcomes)):
            with self.assertRaises(ValueError):
                proof.outcomes(outcomes[:missing] + outcomes[missing + 1:])
        self.assertEqual(proof.commands().count('call ViewPath'), 2)
        self.assertIn(f'plan 4 {input_order.ROWS[141]} b', proof.commands())
        grid = proof.reference(household(65))
        proof.compare(grid, proof.reference(household(66)))
        with self.assertRaises(ValueError):
            proof.compare(grid, {**grid, ('Path_Ledger', 'A7'): 66.})
