"""Positive finite rate factors alone do not guarantee representable calendar indexes."""

from dataclasses import replace
from math import nextafter
from pathlib import Path
from sys import float_info
from unittest import TestCase

from pyopenvba.exceptions import VBARuntimeError
from pyopenvba.interpreter import Interpreter, VBAArray

import engine_parity
from risk_engine import facts, market
from risk_engine.plan_inputs import PlanInputs
from test_risk_facts import inputs_of

TINY = -1.0 + 2.0**-14
MIN_RATE = nextafter(-1.0, 0.0)


def plan(base: float = .025, medical: float = .025, year: int = 2026, years: int = 60) -> PlanInputs:
    """Use the ordinary Texas opening, changing only the requested calendar assumptions."""
    example = inputs_of('texas-example')
    return replace(example, values={**example.values, 14: base, 132: medical, 130: year, 53: 35 + years})


class CalendarIndexes(TestCase):
    """Drive the paired calendars with the same entered and supplied prices."""

    @classmethod
    def setUpClass(cls) -> None:
        """Interpret the source modules locally, without a spreadsheet application."""
        cls.vm = Interpreter()
        for name, source in engine_parity.kernel_sources().items():
            if name in ('EngineTypes', 'EngineFactFields', 'EnginePlan', 'EngineFacts'):
                cls.vm.add_module(source, name=name)
        # No policy or annual state exists in this calendar-only interpreter.
        cls.vm.add_module('Public Sub EnginePolicy_Reset()\nEnd Sub\n'
                          'Public Sub EnginePolicy_LawCells()\nEnd Sub', name='EnginePolicy')
        cls.vm.initialise()

    def load(self, inputs: PlanInputs, path: tuple[float, ...]) -> VBAArray:
        """Provide the calendar rows of the selected plan and a supplied price tape."""
        state = self.vm.module('EnginePlan').variables
        state['mloaded'].set(True)
        for row in (8, 9, 10, 14, 44, 45, 53, 54, 55, 130, 132, 146, 147, 148, 149):
            state['mplankind'].get().set([row], 1)
            state['mplannumber'].get().set([row], float(inputs.values[row]))
        state['mrule'].get().set([1], inputs.conventions.real_wage_growth)
        prices = self.vm.make_array([(1, max(1, len(path)))], 'Double', self.vm.module('EngineFacts'))
        for i, rate in enumerate(path, 1):
            prices.set([i], rate)
        return prices

    def calendar(self, inputs: PlanInputs, path: tuple[float, ...] = ()) -> None:
        """Read the actual private VBA calendar for successful paths, before pricing other facts."""
        prices = self.load(inputs, path)
        self.vm.run('EngineFacts_Reset')
        self.vm.run('Calendar', [False, bool(path), float(inputs.values[8]) + len(path), prices], module='EngineFacts')

    def refused(self, inputs: PlanInputs, field: str, year: int, path: tuple[float, ...] = ()) -> None:
        """Identify the same first failing index and year, with no accessible annual facts."""
        with self.assertRaisesRegex(ValueError, f'{field}.*{year}'):
            facts.plan_facts(inputs, path or None, end_age=35 + len(path) if path else None)
        prices = self.load(inputs, path)
        self.vm.module('EngineFacts').variables['mprepared'].set(True)
        with self.assertRaisesRegex(VBARuntimeError, field):
            if path:
                self.vm.run('EngineFacts_PricePath', [35 + len(path), prices])
            else:
                self.vm.run('EngineFacts_Build', [False])
        self.assertEqual(self.vm.run('EngineFacts_IndexFailureYear'), year)
        self.assertFalse(self.vm.run('EngineFacts_Ready'))
        with self.assertRaisesRegex(VBARuntimeError, 'Rebuild projection inputs'):
            self.vm.run('EngineFacts_YearTotal')
        with self.assertRaisesRegex(VBARuntimeError, 'Rebuild projection inputs'):
            self.vm.run('EngineFacts_Year', [1, 1])

    def test_subnormal_boundary_and_recovery(self) -> None:
        """The 73rd product of 2^-14 is the smallest normal value. Product 74 is subnormal."""
        adjacent = plan(-.999999, years=51)
        self.calendar(adjacent)
        last = facts._calendar(adjacent, None, None)[-1]
        self.assertEqual(last.year, 2077)
        self.assertGreater(last.cpi, float_info.min)
        self.assertEqual(self.vm.module('EngineFacts').variables['mcpi'].get().get([51]), last.cpi)
        self.refused(plan(-.999999), 'CPI', 2078)
        self.refused(plan(TINY, TINY, years=74), 'CPI', 2100)
        good = plan(TINY, TINY, years=73)
        self.assertEqual(facts._calendar(good, None, None)[-1].cpi, float_info.min)
        self.calendar(good)
        self.assertEqual(self.vm.module('EngineFacts').variables['mcpi'].get().get([73]), float_info.min)
        self.assertEqual(self.vm.run('EngineFacts_IndexFailureYear'), 0)

    def test_dated_opening_and_tax_index(self) -> None:
        """Opening failure can precede any posting. A later tax failure need not coincide with CPI failure."""
        self.refused(plan(MIN_RATE, year=2100, years=0), 'opening tax index', 2100)
        self.refused(plan(TINY, year=2100, years=0), 'opening tax index', 2100)
        self.refused(plan(TINY, year=2099, years=1), 'tax index', 2100)
        self.refused(plan(TINY, TINY, year=2099, years=1), 'tax index', 2100, (-.5, .5))
        self.refused(plan(1.e6, year=9874, years=0), 'opening tax index', 9874)

    def test_relative_medical_and_separate_wages(self) -> None:
        """Check the re-added medical factor, independent medical compounding and optional wage index."""
        self.refused(plan(medical=-1., years=1), 'medical price factor', 2027)
        self.refused(plan(medical=float('inf'), years=1), 'medical price factor', 2027, (.04,))
        self.refused(plan(1.e6, years=1), 'medical', 2027, (MIN_RATE,))
        self.refused(plan(medical=TINY, years=74), 'medical', 2100)
        self.refused(plan(1.e6), 'CPI', 2078)
        source = plan(TINY, TINY, years=74)
        wage = replace(source, conventions=replace(source.conventions, real_wage_growth=True))
        self.refused(wage, 'wage index', 2100, (0.,) * 74)

    def test_varying_longevity_and_malformed_retry(self) -> None:
        """A valid one-year plan does not justify publishing an unpriceable extended market path."""
        source = plan(years=1)
        self.assertEqual(len(facts.plan_facts(source).years), 1)
        path = (0.,) + (-.999999,) * 52
        self.refused(source, 'CPI', 2079, path)
        with self.assertRaisesRegex(ValueError, 'CPI.*2079'):
            market.priced_model(source, market.PathSpec(0, (), path, 88, 0., False))
        prices = self.load(source, (-1.,))
        with self.assertRaisesRegex(VBARuntimeError, 'Each inflation rate'):
            self.vm.run('EngineFacts_PricePath', [36, prices])
        self.assertEqual(self.vm.run('EngineFacts_IndexFailureYear'), 0)

    def test_year_is_read_before_retirement(self) -> None:
        """Check the four propagation sites, including both market paths that retire internally."""
        for module, marker, reset in (
            ('EngineSheetRead', 'EngineSheetRead_PrepareBase = EngineFacts_YearTotal()', 'EnginePlan_Reset'),
            ('EngineMarket', 'RetirePath:', 'EngineFacts_Reset'),
            ('EngineMarket', 'RetireView:', 'EngineFacts_Reset'),
            ('EngineKernel', 'AuditDone:', 'EngineFacts_Reset'),
        ):
            source = (Path(__file__).resolve().parents[1] / f'tools/vba/engine/{module}.bas').read_text('ascii')
            handling = source.split(marker, 1)[1].split(reset, 1)[0]
            self.assertIn('EngineFacts_IndexFailureYear()', handling, marker)

    def test_full_horizon_keeps_exact_products(self) -> None:
        """No ordinary projection is shortened and each multiplication retains its order."""
        source = plan()
        source = replace(source, values={**source.values, 8: 0, 53: 125})
        path = tuple(.021 if i % 2 else .034 for i in range(125))
        rows = facts._calendar(source, path, None)
        self.assertEqual(len(rows), 126)
        self.calendar(source, path)
        state = self.vm.module('EngineFacts').variables
        expected = 1.
        for step, rate in enumerate(path, 1):
            expected *= 1 + rate
            self.assertEqual(rows[step].cpi.hex(), expected.hex())
            self.assertEqual(state['mcpi'].get().get([step]), expected)
