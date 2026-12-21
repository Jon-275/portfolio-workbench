"""Compact CA forecasts must reproduce the existing dense pieces without creating large tuples."""
from dataclasses import replace
from math import inf, nextafter
import unittest

from risk_engine import schedule as sch, state_schedules as states
from test_risk_tax_funding import joint_2027


class Credit(unittest.TestCase):
    def setUp(self) -> None:
        self.state = replace(joint_2027().state, credit=125., credit_step=2500., credit_count=2,
                             credit_threshold=100000., credit_reduction=6.)

    def test_dense_and_indexed_are_identical_on_each_side(self) -> None:
        dense = states.california_schedules(self.state)[1]
        compact = sch.ForecastCredit(21, 100000., 2500., 125., 6., 2)
        for knot in dense.knots:
            for value in (nextafter(knot, -inf), knot, nextafter(knot, inf), knot + 1000.):
                self.assertEqual(dense.value_at(value).hex(), compact.value_at(value).hex())
                for side in (1, -1):
                    for gradient in (0., -1., 1., -0.):
                        for curvature in (0., .05, -.05):
                            a, b = sch.Trace(side), sch.Trace(side)
                            x = (value, gradient, curvature)
                            self.assertEqual(tuple(map(float.hex, sch.lookup(a, dense, x))),
                                             tuple(map(float.hex, sch.lookup(b, compact, x))))
                            self.assertEqual(a.changes, b.changes)

    def test_wire_boundary_and_constant_size(self) -> None:
        from engine_quote_fixture import _schedule_rows, rule_code

        # Do not construct a large schedule on a version without the descriptor.
        descriptor = sch.ForecastCredit
        for n in (1, 21, 4096):
            with self.subTest(n=n), self.assertRaisesRegex(ValueError, 'dense'):
                _schedule_rows(descriptor(n, 100000., 2500., float(6 * n), 6., 2))
        ordinary = states.california_schedules(replace(self.state, credit=4096. * 6.))[1]
        self.assertIsInstance(ordinary, sch.Schedule)
        self.assertEqual(len(ordinary.knots), 4096)
        for n in (4097, 11727, 6059525, 434177432, 2**32 + 5):
            state = replace(self.state, credit=float(6 * n - 4))
            compact = states.california_schedules(state)[1]
            self.assertIsInstance(compact, descriptor)
            self.assertEqual(_schedule_rows(compact), [float(rule_code('CaliforniaExemptionSteps')), -1.,
                                                       float(n), 100000., 2500., state.credit, 6., 2.])
            for j in (0, n // 2, n - 1):
                knot = 100000.5 + j * 2500.
                self.assertEqual(compact.knot(j), knot)
                self.assertEqual(compact.value_at(nextafter(knot, -inf)), 2 * (state.credit - 6 * j))
                self.assertEqual(compact.value_at(knot), 2 * max(0., state.credit - 6 * (j + 1)))
                tr = sch.Trace()
                sch.lookup(tr, compact, (knot - 1., 1., 0.))
                self.assertEqual(tr.changes, [sch.Change(1., 'CaliforniaExemptionSteps', True, 'right')])

    def test_equal_knots_keep_the_order_and_the_partial_last_step(self) -> None:
        state = replace(self.state, credit_threshold=float(2**64), credit_step=1., credit=13.)
        dense = states.california_schedules(state)[1]
        compact = sch.ForecastCredit(3, state.credit_threshold, 1., 13., 6., 2)
        for direction in (-1, 1):
            a, b = sch.Trace(direction), sch.Trace(direction)
            point = (state.credit_threshold - direction * 4096., 1., 0.)
            self.assertEqual(sch.lookup(a, dense, point), sch.lookup(b, compact, point))
            self.assertEqual(len(a.changes), 3)
            self.assertEqual(a.changes, b.changes)

    def test_malformed_or_unrepresentable_descriptor(self) -> None:
        for args in [(2, 1., 2500., 13., 6., 1), (1, .5, 1., 5., 6., 1), (1, 1., 0., 5., 6., 1),
                     (1, 1., 1., inf, 6., 1), (2**54, 1., 1., float(2**54), 1., 1)]:
            with self.subTest(args=args), self.assertRaises(ValueError):
                sch.ForecastCredit(*args)

    def test_one_year_forecast_with_large_policy_index(self) -> None:
        """Keep one ordinary annual posting even on both sides of the old VBA index guard."""
        import engine_policy_fixture as policy
        import python_baseline as baseline
        from risk_engine.annual import AnnualModel
        from risk_engine.facts import plan_facts
        from risk_engine.plan_inputs import load_plan_inputs
        from risk_engine.policy_view import state_policy

        descriptor = sch.ForecastCredit
        for year, steps in ((2525, 6059525), (2697, 423587739), (2698, 434177432)):
            changes = dict(baseline.read('ca-single')['entered']['overrides']['Plan Inputs'])
            changes.update(B8=year, F14=36, F15=36)
            plan = load_plan_inputs(baseline.WORKBOOK, overrides={'Plan Inputs': changes})
            model = AnnualModel.from_facts(plan, plan_facts(plan))
            tax = model.periods[0].year_tax
            credit = states.california_schedules(tax.state)[1]
            self.assertIsInstance(credit, descriptor)
            self.assertEqual(credit.count, steps)
            self.assertEqual(state_policy(tax)['schedule_count'], 2)
            fixed, tables = policy.state_values(tax)
            self.assertEqual((len(fixed), len(tables), len(tables[1])), (79, 2, 8))
            self.assertEqual(tables[1][1:3], [-1., float(steps)])
            self.assertEqual(len(model.run(model.baseline_returns, audit=True).years), 1)

    def test_overflowing_descriptor_arithmetic_fails_before_any_quote(self) -> None:
        for args in [(4097, 1., 1., 1e308, 1e308 / 4096.5, 2),
                     (2, 1., 1., 1.5e308, 1.e308, 1),
                     (2, 1., 1., 2., 1., inf)]:
            with self.subTest(args=args), self.assertRaises(ValueError):
                sch.ForecastCredit(*args)

    def test_coincident_group_is_bounded_only_for_a_real_crossing(self) -> None:
        """Match the kernel change buffer. Avoid expanding an unreachable duplicate run."""
        first = float(2**80)
        compact = sch.ForecastCredit(10000, first, 1., 10000., 1., 1)
        tr = sch.Trace()
        self.assertEqual(sch.lookup(tr, compact, (first, 0., 0.)), (0., 0., 0.))
        self.assertEqual(tr.changes, [])
        with self.assertRaisesRegex(ValueError, 'more changes'):
            sch.lookup(tr, compact, (nextafter(first, -inf), 1., 0.))
        self.assertEqual(tr.changes, [])

    def test_dense_and_constant_descriptors_share_numerical_guards(self) -> None:
        for fields in (dict(credit_threshold=1.e308, credit_step=1.e308, credit=2., credit_reduction=1.),
                       dict(credit=1.5e308, credit_reduction=1.e308, credit_count=1),
                       dict(credit=1.e308, credit_reduction=0.), dict(credit=-inf),
                       dict(credit_step=inf), dict(credit_reduction=inf), dict(credit_count=inf)):
            with self.subTest(fields=fields), self.assertRaisesRegex(ValueError, 'unrepresentable'):
                states.california_schedules(replace(self.state, **fields))
        for fields in (dict(credit=0.), dict(credit=-5.), dict(credit_reduction=0.)):
            state = replace(self.state, **fields)
            steps = states.california_schedules(state)[1]
            self.assertEqual(steps.knots, ())
            self.assertEqual(steps.value_at(0.), max(0., state.credit) * state.credit_count)

    def test_unrepresentable_zero_draw_fails_before_annual_posting(self) -> None:
        import python_baseline as baseline
        from risk_engine.annual import AnnualModel
        from risk_engine.facts import plan_facts
        from risk_engine.plan_inputs import load_plan_inputs

        inputs = dict(baseline.read('ca-single')['entered']['overrides']['Plan Inputs'])
        inputs.update(B8=3385, F14=37, F15=36)
        plan = load_plan_inputs(baseline.WORKBOOK, overrides={'Plan Inputs': inputs})
        model = AnnualModel.from_facts(plan, plan_facts(plan))
        with self.assertRaisesRegex(ValueError, 'unrepresentable'):
            model.run(model.baseline_returns, audit=True)

    def test_exhaustive_oracle_refuses_oversize_inventory_before_materializing(self) -> None:
        import jump_inventory
        for credit in (6. * 4097, inf):
            with self.subTest(credit=credit), self.assertRaisesRegex(ValueError, 'exhaustive'):
                jump_inventory._california(replace(self.state, credit=credit))
