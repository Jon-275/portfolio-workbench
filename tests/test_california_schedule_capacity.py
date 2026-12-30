"""Regression for the CA 2205 stress. Drive the real schedule writer, reader, evaluator and seal."""
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any
import unittest

import engine_parity as parity


POLICY = """
Public Sub CapacityRows(ByVal n As Long, ByRef target() As Double)
    Dim j As Long
    ReDim mValue(1 To 1, 1 To SPV_TOTAL)
    mValue(1, SPV_CA_CREDIT_THRESHOLD) = 100000
    mValue(1, SPV_CA_CREDIT_STEP) = 2500
    mValue(1, SPV_CA_CREDIT_REDUCTION) = 6
    mValue(1, SPV_CA_CREDIT) = 6# * n
    mValue(1, SPV_CA_CREDIT_COUNT) = 2
    CaliforniaRows 1, 2
    ReDim target(1 To mRowTotal)
    For j = 1 To mRowTotal
        target(j) = EngineStatePolicy_Row(j)
    Next j
End Sub
"""
QUOTE = """
Public Sub CapacityLoad(ByRef vector() As Double)
    Dim n As Long
    n = UBound(vector)
    If ReadSchedule(vector, n, 1) <> n + 1 Then Err.Raise 20820, "CA", "Trailing values"
End Sub
"""
DRIVER = '''
Option Explicit

Private Sub LargeForecast(ByVal n As Long)
    Dim rows() As Double
    Dim vector(1 To QF_TOTAL + 22) As Double
    Dim j As Long
    Dim at As Double
    CapacityRows n, rows
    If UBound(rows) <> 8 Then Err.Raise 20820, "CA", "Expanded forecast"
    vector(QF_STATE_KIND) = STATE_CALIFORNIA
    vector(QF_CA_CREDIT_THRESHOLD) = 100000
    vector(QF_CA_CREDIT_STEP) = 2500
    vector(QF_CA_CREDIT_REDUCTION) = 6
    vector(QF_CA_CREDIT) = 6# * n
    vector(QF_CA_CREDIT_COUNT) = 2
    vector(QF_TOTAL + 1) = 1
    vector(QF_TOTAL + 5) = 1
    vector(QF_TOTAL + 9) = 2
    vector(QF_TOTAL + 10) = RULE_CALIFORNIA_CHART
    For j = 1 To 8
        vector(QF_TOTAL + 14 + j) = rows(j)
    Next j
    EngineQuote_Load vector, QF_TOTAL + 22
    If SchKnotCount(2) <> n Then Err.Raise 20820, "CA", "Wrong logical count"
    at = 100000.5 + (n - 1) * 2500#
    If SchValueAt(2, at - 0.5) <> 12 Or SchValueAt(2, at) <> 0 Then Err.Raise 20820, "CA", "Wrong last step"
    EngineSchedule_Reset 1
    j = Lookup(2, LNew(at - 1, 1, 0))
    If LV(j) <> 12 Or EngineSchedule_ChangeTotal() <> 1 Then Err.Raise 20820, "CA", "Missing crossing"
    If EngineSchedule_ChangeDistance(1) <> 1 Or Not EngineQuote_Pure() Then Err.Raise 20820, "CA", "Changed forecast"
End Sub

Public Sub CapacityRun()
    Dim target() As Double
    Dim n As Variant
    Dim f As Integer
    Dim folder As String
    Dim k As Long
    Dim at As Double
    Dim why As String
    On Error GoTo Failed
    folder = Environ("ENGINE_PARITY_DIR") & "/"
    f = FreeFile
    Open folder & "points.txt" For Output As #f
    LargeForecast 4097
    LargeForecast 6059525
    LargeForecast 456157665
    For Each n In Array(510, 511, 1001, 2049, 0, 9)
        EngineSchedule_ClearSchedules
        CapacityRows 2, target
        CapacityLoad target
        CapacityRows CLng(n), target
        CapacityLoad target
        If SchKnotCount(1) <> 2 Or SchValueAt(1, 0) <> 24 Then Err.Raise 20820, "CA", "Changed prior schedule"
        EngineSchedule_Seal
        Print #f, CStr(SchKnotCount(2)) & " " & CStr(UBound(target))
        For k = 1 To n
            at = 100000.5 + (k - 1) * 2500
            If SchKnotAt(2, k) <> at Then Err.Raise 20820, "CA", "Wrong breakpoint"
            Print #f, CStr(SchValueAt(2, at - 0.5)) & " " & CStr(SchValueAt(2, at))
        Next k
        If Not EngineSchedule_Unchanged() Then Err.Raise 20820, "CA", "Changed during evaluation"
    Next n
    Close #f
    Open folder & "done.txt" For Output As #f
    Print #f, "done"
    Close #f
    Exit Sub
Failed:
    why = Error$
    Close #f
    Open folder & "error.txt" For Output As #f
    Print #f, why
    Close #f
    Open folder & "done.txt" For Output As #f
    Print #f, "failed"
    Close #f
End Sub
'''


class ScheduleCapacity(unittest.TestCase):
    def test_writer_reader_and_ownership_across_previous_limits(self) -> None:
        sources = parity.loader_sources()
        sources['EngineStatePolicy'] += POLICY
        sources['EngineQuote'] += QUOTE
        sources['CapacityCheck'] = DRIVER
        with TemporaryDirectory(prefix='schedule-') as out:
            root = Path(out).resolve()
            profile = root / 'profile'
            setup = parity.create_profile(profile)
            # Without LibreOffice the test is skipped by name, and fails when Calc is required.
            verdict, reason = parity.settle(setup, required=parity.calc_required())
            if verdict == 'skip':
                self.skipTest(reason)
            self.assertEqual(verdict, 'run', reason)
            parity.install_profile(profile, sources)
            outcome = parity.run_macro(profile, 'Standard.CapacityCheck.CapacityRun',
                                       {parity.FOLDER_VARIABLE: str(root)}, done=root / 'done.txt', limit=180)
            self.assertEqual(outcome.status, 'done', outcome)
            points = iter((root / 'points.txt').read_text('ascii').splitlines())
            for count in (510, 511, 1001, 2049, 0, 9):
                self.assertEqual(next(points), f'{count} {4 * count + 5}')
                for k in range(count):
                    self.assertEqual(next(points), f'{12 * (count - k)} {12 * (count - k - 1)}')
            self.assertIsNone(next(points, None))


class CompactCalifornia(unittest.TestCase):
    """Exercise the VBA writer, full quote loader and traced lookup offline.

    The real quote vector has two state schedules. Only the second can be compact.
    A rejected vector invalidates the preceding load. A fresh dense load must clear
    the descriptor and a subsequent valid compact load must restore its own values.
    """

    def setUp(self) -> None:
        """Load the reviewed modules into the in-process interpreter, with no spreadsheet host."""
        from math import prod
        from unittest.mock import patch
        from pyopenvba.interpreter import Interpreter, VBAArray

        create = VBAArray.__init__

        def bounded(array: VBAArray, bounds: list[tuple[int, int]], **kwargs: Any) -> None:
            """Stop a reverted writer before even the interpreter attempts the first oversized array."""
            self.assertLessEqual(prod(hi - lo + 1 for lo, hi in bounds), 5 * 4096 + 6)
            create(array, bounds, **kwargs)

        self.enterContext(patch.object(VBAArray, '__init__', bounded))
        self.vm = Interpreter()
        for name, source in parity.kernel_sources().items():
            if name in ('EngineSchedule', 'EngineStatePolicy', 'EngineQuote', 'EngineState', 'EngineLegal',
                        'EngineMath', 'EngineFunding'):
                self.vm.add_module(source, name=name)
        self.vm.initialise()
        self.call = self.vm.run

    def rows(self, credit: float, first: float = 100000., step: float = 2500.,
             reduction: float = 6., people: float = 2.) -> list[float]:
        """Read the actual policy output. Block a reverted dense writer before a large allocation."""
        module = self.vm.module('EngineStatePolicy')
        values = self.vm.make_array([(1, 1), (1, 79)], 'Double', module)
        for at, amount in enumerate((credit, people, first, reduction, step), 52):
            values.set([1, at], amount)
        values.set([1, 21], 1.)
        values.set([1, 79], 2.)
        module.variables['mvalue'].set(values)
        module.variables['myeartotal'].set(1)
        length = self.call('EngineStatePolicy_Schedule', [1, 2])
        rows = module.variables['mrows'].get()
        return [rows.get([i]) for i in range(1, length + 1)]

    @staticmethod
    def vector(n: float = 4097., first: float = 100000., step: float = 2500.,
               reduction: float = 6., people: float = 2., partial: float = 0.) -> list[float]:
        """Build independent QF places, two one-band federal charts and both CA schedules."""
        from risk_engine.schedule import BIG, T0, JUMP, NEAR

        credit = n * reduction - partial
        fixed = [1.] + [0.] * 115
        fixed[83:88] = credit, people, first, reduction, step
        fixed[105:109] = BIG, T0, JUMP, NEAR
        return (fixed + [1., 0., 0., 0.] * 2 + [2., 39., 0., 0., 0., 0.] +
                [42., -1., n, first, step, credit, reduction, people])

    def load(self, values: list[float]) -> None:
        """Invoke the actual parser and seal through EngineQuote_Load."""
        vector = self.vm.make_array([(1, len(values))], 'Double', self.vm.module('EngineQuote'))
        for i, value in enumerate(values, 1):
            vector.set([i], value)
        self.call('EngineQuote_Load', [vector, len(values)])

    def test_a_negative_zero_in_a_dense_vector_is_not_kept(self) -> None:
        """The reader keeps the amounts it computes. A -0 equals 0, so the check passes it, and it must stop there."""
        rows = self.rows(12.)
        self.assertEqual(rows[:2], [42., 2.])
        # Two knots, three heights of which the last is 0, three slopes, two owners and the mark of no anchors.
        self.assertEqual((len(rows), rows[6], rows[7:10]), (13, 0., [0.] * 3))
        rows[6:10] = [-0.] * 4
        self.load(self.vector(2.)[:-8] + rows)
        module = self.vm.module('EngineSchedule')
        first = module.variables['mschpiecefirst'].get().get([2])
        for name, expected in (('mpiecea', (24., 12., 0.)), ('mpieceb', (0., 0., 0.))):
            with self.subTest(name=name):
                pieces = module.variables[name].get()
                self.assertEqual([float(pieces.get([first + k])).hex() for k in range(3)], [value.hex() for value in expected])

    def test_writer_threshold_and_large_logical_indices(self) -> None:
        """Only storage switches at 4,096. A logical index is never narrowed to a Long."""
        self.assertEqual(len(self.rows(0.)), 5)
        self.assertEqual(self.rows(24., reduction=0.), [42., 0., 48., 0., 0.])
        self.assertEqual(len(self.rows(6. * 4096)), 4 * 4096 + 5)
        for n in (4097, 11727, 6059525, 456157665, 2**32 + 19, 2**53):
            with self.subTest(n=n):
                vector = self.vector(float(n))
                self.assertEqual(self.rows(vector[-3]), vector[-8:])
                self.load(vector)
                self.assertEqual(self.call('SchKnotCount', [2]), n)
                self.assertEqual(self.call('SchValueAt', [2, 0.]), 12. * n)
                for i in (0, n // 2, n - 1):
                    knot = (100000. + i * 2500.) + .5
                    self.assertEqual(self.call('SchKnotAt', [2, float(i + 1)]), knot)
                    if n < 2**53:
                        self.assertEqual(self.call('SchValueAt', [2, knot]), 12. * (n - i - 1))
                self.assertTrue(self.call('EngineQuote_Pure'))
                self.assertLess(self.vm.module('EngineSchedule').variables['mpiecetotal'].get(), 100)

    def test_loader_rejects_inconsistent_descriptor_and_drops_previous_load(self) -> None:
        """Reject wrong length, rule, version, state, counts, flags, mismatched scalars and numeric overflow."""
        from pyopenvba.exceptions import VBARuntimeError

        vector = self.vector()
        self.load(vector)
        bad = [vector[:-1], vector + [0.], self.vector(4096.), self.vector(2.**53 + 2.),
               self.vector(first=1.5), self.vector(step=2.5), self.vector(step=1.e308),
               self.vector(5000., reduction=-1.), self.vector(5000., people=1.e308)]
        for i in (0, 83, 84, 85, 86, 87, 89, 90, 124, 125, *range(-8, 0)):
            changed = vector.copy()
            changed[i] += 1.
            bad.append(changed)
        for wrong in bad:
            with self.subTest(tail=wrong[-8:]):
                with self.assertRaises(VBARuntimeError):
                    self.load(wrong)
                self.assertFalse(self.call('EngineQuote_Pure'))
        self.load(vector)
        self.assertTrue(self.call('EngineQuote_Pure'))
        self.assertEqual(self.call('SchValueAt', [2, 100000.5]), 49152.)

    def test_large_forecast_cannot_be_disguised_as_a_dense_or_missing_schedule(self) -> None:
        """The QF inputs require the descriptor even if the caller strips the version marker."""
        from pyopenvba.exceptions import VBARuntimeError

        valid = self.vector()
        chart_only = valid[:-8]
        chart_only[124] = 1.
        for wrong in (valid[:-8] + [42., 0., 100., 0., 0.], valid[:-8] + self.rows(18.),
                      chart_only, valid[:124] + [0.]):
            self.load(valid)
            with self.subTest(tail=wrong[-8:]), self.assertRaises(VBARuntimeError):
                self.load(wrong)
            self.assertFalse(self.call('EngineQuote_Pure'))
        for flag in (89, 90):
            # V1 and a table needing review legitimately carry the chart only.
            chart_only[flag] = 1.
            self.load(chart_only)
            self.assertTrue(self.call('EngineQuote_Pure'))
            chart_only[flag] = 0.
        self.load(valid)
        self.assertEqual(self.call('SchValueAt', [2, 0.]), 49164.)

    @staticmethod
    def forecast_facts() -> Any:
        """Use a one-year plan with enough income to expose a substituted initial exemption."""
        from dataclasses import replace
        import python_baseline as baseline
        from risk_engine.annual import AnnualModel
        from risk_engine.facts import plan_facts
        from risk_engine.funding import quote_facts
        import python_baseline_model

        inputs = baseline.read('ca-single')['entered']['overrides']['Plan Inputs']
        plan = python_baseline_model.entered({
            'Plan Inputs': {**inputs, 'B8': 2026, 'F14': 36, 'F15': 36}})
        model = AnnualModel.from_facts(plan, plan_facts(plan))
        _, period, income, cash, _ = model.asked_in(2027, model.baseline_returns)
        return quote_facts(period.year_tax, replace(income, ordinary_income=100000.), cash)

    def test_dense_forecast_rejects_same_count_replacements(self) -> None:
        """The 2027 California quote must reject substitutions before sealing any local price."""
        from pyopenvba.exceptions import VBARuntimeError
        from engine_quote_fixture import flatten

        vector = list(map(float, flatten(self.forecast_facts())))
        n = 27
        header = len(vector) - (4 * n + 5)
        knots = header + 2
        pieces = knots + n
        slopes = pieces + n + 1
        owners = slopes + n + 1
        self.assertEqual(vector[header:knots], [42., n])
        self.assertEqual(vector[pieces], 162.)
        self.load(vector)
        self.assertEqual(self.call('EngineQuote_Local', [0., False, 1]), 0)
        before = self.call('EngineQuote_LocalPiece', [1])
        self.assertEqual(self.call('EngineQuote_SelfCheck', [0., False, 1]), 0)
        for index in (pieces, pieces + n, knots, knots + n - 1, slopes, slopes + n,
                      owners, owners + n - 1, -1):
            changed = vector.copy()
            changed[index] += 99999. if index == pieces else -1.
            with self.subTest(index=index):
                with self.assertRaises(VBARuntimeError):
                    self.load(changed)
                self.assertFalse(self.call('EngineQuote_Pure'))
        with self.assertRaises(VBARuntimeError):
            self.load(vector[:-1] + [1.] + [0.] * (n + 1))
        self.load(vector)
        self.assertTrue(self.call('EngineQuote_Pure'))
        self.assertEqual(self.call('EngineQuote_Local', [0., False, 1]), 0)
        self.assertEqual(self.call('EngineQuote_LocalPiece', [1]).hex(), before.hex())

    def test_nonforecast_price_statuses(self) -> None:
        """Continuous, off-dollar and dated credits keep their existing plain and local statuses."""
        from dataclasses import replace
        from engine_quote_fixture import flatten
        from risk_engine.california_exemption import CaliforniaExemptionPolicy
        from state_policy import CALIFORNIA_POLICY_V1

        facts = self.forecast_facts()
        tax = facts.tax
        dated = CaliforniaExemptionPolicy(2026, 'Single', 1, senior=1, dependents=2)
        for other, plain, local in (
            (replace(tax, state=replace(tax.state, policy=CALIFORNIA_POLICY_V1)), 0, 0),
            (replace(tax, state=replace(tax.state, credit_threshold=12345.6)), 0, 13),
            (replace(tax, state=replace(tax.state, exemption=dated), tax_year=2026, filing_status='Single'), 17, 17),
        ):
            with self.subTest(plain=plain, local=local):
                self.load(list(map(float, flatten(replace(facts, tax=other)))))
                self.assertTrue(self.call('EngineQuote_Pure'))
                self.assertEqual(self.call('EngineQuote_Plain', [0., False]), plain)
                self.assertEqual(self.call('EngineQuote_Local', [0., False, 1]), local)

    def test_dense_constant_partial_and_coincident_steps(self) -> None:
        """Accept the writer's exact constants, last partial reduction and duplicate boundaries."""
        for credit, reduction in ((0., 6.), (24., 0.), (17., 6.)):
            with self.subTest(credit=credit, reduction=reduction):
                first = 2.**64
                vector = self.vector(first=first, step=1.)[:-8]
                vector[83], vector[86] = credit, reduction
                self.load(vector + self.rows(credit, first, 1., reduction))
                self.assertEqual(self.call('SchValueAt', [2, 0.]), 2. * credit)
                self.assertEqual(self.call('SchValueAt', [2, first]), 0. if reduction else 2. * credit)

    def test_seal_and_reload(self) -> None:
        """Changing any descriptor field is detectable and dense reuse retains no stale fields."""
        vector = self.vector()
        for field in range(1, 7):
            self.load(vector)
            descriptor = self.vm.module('EngineSchedule').variables['mca'].get()
            descriptor.set([2, field], descriptor.get([2, field]) + 1.)
            self.assertFalse(self.call('EngineQuote_Pure'))
        dense = vector[:-8] + self.rows(18.)
        dense[83] = 18.
        self.load(dense)
        self.assertEqual(self.call('SchKnotCount', [2]), 3)
        self.assertEqual(self.call('SchValueAt', [2, 100000.5]), 24.)
        self.assertTrue(self.call('EngineQuote_Pure'))
        self.load(vector)
        self.assertEqual(self.call('SchValueAt', [2, 100000.5]), 49152.)

    def test_dense_equivalence_for_values_sides_and_all_crossings(self) -> None:
        """Use an independent dense oracle across ordinary and repeated right-owned boundaries."""
        from math import inf, nextafter
        from risk_engine.schedule import Change, Schedule, Trace, lookup

        for first, interval in ((100000., 2500.), (2.**53, 1.), (2.**64, 2500.)):
            n = 4097
            vector = self.vector(n, first, interval, partial=4.)
            self.load(vector)
            knots = tuple((first + i * interval) + .5 for i in range(n))
            pieces = tuple((2. * max(0., vector[-3] - 6. * i), 0.) for i in range(n + 1))
            dense = Schedule('CaliforniaExemptionSteps', 'federal_agi', knots, pieces, ('right',) * n)
            for knot in (knots[0], knots[n // 2], knots[-1]):
                for point in (nextafter(knot, -inf), knot, nextafter(knot, inf)):
                    self.assertEqual(self.call('SchValueAt', [2, point]), dense.value_at(point))
            for side, x in ((1, (knots[0], 0., 0.)), (-1, (knots[0], 1., 0.)),
                            (1, (first - 8192., 1., 0.)), (-1, (knots[3] + 8192., 1., 0.)),
                            (1, (knots[1] - 1., 8., -1.)), (1, (knots[-1] - 8192., 1., 0.))):
                trace = Trace(side)
                expected = lookup(trace, dense, x)
                self.call('EngineSchedule_Reset', [side])
                slot = self.call('Lookup', [2, self.call('LNew', x)])
                self.assertEqual(tuple(self.call(f, [slot]).hex() for f in ('LV', 'LS', 'LQ')),
                                 tuple(value.hex() for value in expected))
                changes = []
                for j in range(1, self.call('EngineSchedule_ChangeTotal') + 1):
                    self.assertEqual(self.call('EngineSchedule_ChangeRule', [j]), 42)
                    self.assertEqual(self.call('EngineSchedule_ChangeOwner', [j]), 2)
                    changes.append(Change(self.call('EngineSchedule_ChangeDistance', [j]), dense.rule,
                                          self.call('EngineSchedule_ChangeJump', [j]), 'right'))
                self.assertEqual(changes, trace.changes)
            self.assertTrue(self.call('EngineQuote_Pure'))

    def test_flat_jumps_and_signed_zero(self) -> None:
        """Crossings with a small or zero change still contribute one trace item."""
        from risk_engine.schedule import JUMP

        for people in (0., JUMP, 1.):
            self.load(self.vector(n=4097., first=0., step=1., reduction=1., people=people))
            self.call('EngineSchedule_Reset', [1])
            slot = self.call('Lookup', [2, self.call('LNew', [4097., -1., -0.])])
            self.assertEqual(self.call('LS', [slot]).hex(), (-0.).hex())
            self.assertEqual(self.call('LQ', [slot]).hex(), (-0.).hex())
            self.assertEqual(self.call('EngineSchedule_ChangeTotal'), 1)
            self.assertEqual(self.call('EngineSchedule_ChangeJump', [1]), people > JUMP)

    def test_extreme_groups_and_independent_point_formula(self) -> None:
        """Stationary duplicates are cheap. Never coalesce overflow or redefine plain point ownership."""
        from math import nextafter, inf
        from pyopenvba.exceptions import VBARuntimeError

        first = 2.**70
        self.load(self.vector(first=first, step=1.))
        self.call('EngineSchedule_Reset', [1])
        low = nextafter(first, -inf)
        slot = self.call('Lookup', [2, self.call('LNew', [low, 0., 0.])])
        self.assertEqual(self.call('LV', [slot]), 49164.)
        self.assertEqual(self.call('EngineSchedule_ChangeTotal'), 0)
        with self.assertRaisesRegex(VBARuntimeError, 'more changes'):
            self.call('Lookup', [2, self.call('LNew', [low, 1., 0.])])
        self.assertEqual(self.call('EngineSchedule_ChangeTotal'), 0)
        self.load(self.vector(first=2.**52))
        self.assertEqual(self.call('FormulaCredit', [2.**52], module='EngineState'), 49164.)
        self.assertEqual(self.call('SchValueAt', [2, 2.**52]), 49152.)
        self.assertTrue(self.call('EngineQuote_Pure'))

    def test_representation_errors_before_row_allocation(self) -> None:
        """A bad count, quotient, endpoint or credit product cannot enter a load or a publication."""
        from math import inf
        from pyopenvba.exceptions import VBARuntimeError

        self.assertEqual(len(self.rows(6. * 4097)), 8)
        with self.assertRaisesRegex(VBARuntimeError, 'cannot be represented'):
            self.rows(2.**53 + 2., reduction=1.)
        with self.assertRaisesRegex(VBARuntimeError, 'No such number'):
            self.call('EngineStatePolicy_Row', [1])
        self.assertEqual(self.rows(12., reduction=0.), [42., 0., 24., 0., 0.])
        finite = (0., 1., 2., 1., 1.)
        nonfinite = [finite[:i] + (inf,) + finite[i + 1:] for i in range(5)]
        for args in ((0., 1., 2.**53 + 2., 1., 1.), (0., 1., 1.e308, .01, 1.),
                     (0., 1.e308, 5000., 1., 1.), (1.e308, 1.e308, 2., 1., 1.),
                     (0., 1., 1.e308, 1.e308, 2.), (0., 1., 1.7e308, 1.e308, 1.),
                     *nonfinite):
            with self.subTest(args=args), self.assertRaisesRegex(VBARuntimeError, 'cannot be represented'):
                self.call('EngineSchedule_CaCount', args)
        self.assertEqual(self.call('EngineSchedule_CaCount', [0., 1., 7., 6., 0.]), 2.)
