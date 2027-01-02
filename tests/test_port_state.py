"""Raw VBA replacement boundaries, independent of the packaged workbook.

A failed replacement must revoke the previous state before the next read, while a
bad index must leave a good result intact. Only a fresh valid load can recover.
"""

from __future__ import annotations

import math
from pathlib import Path
import re
from tempfile import TemporaryDirectory
import unittest

from pyopenvba.exceptions import VBARuntimeError
from pyopenvba.interpreter import Interpreter, VBAArray

import engine_parity as parity
from risk_engine.missouri_tax import _primary_income_percent


def vector(items: list[float], first: int = 1) -> VBAArray:
    """Create a bounded transport vector, also allowing deliberate wrong bases."""
    return VBAArray([(first, first + len(items) - 1)], element_type='Double', items=items)


def question(order: float) -> list[float]:
    """Two single-band charts and a split that distinguishes both draw orders."""
    fixed = [0.] * 117
    fixed[65:70] = [20., 10., 0., 0., 7.]
    fixed[73] = order
    return fixed + [1., 0., 0., 0.] * 2 + [0.]


class PortState(unittest.TestCase):
    """Exercise the numerical kernel without a spreadsheet host."""

    @classmethod
    def setUpClass(cls) -> None:
        cls.sources = parity.kernel_sources()
        cls.vm = Interpreter()
        for name, text in cls.sources.items():
            # The interpreter resolves module array dimensions via public constants.
            # Only expose those dimension constants. No arithmetic is rewritten.
            for size in set(re.findall(r'\bTo ([A-Z_0-9]+)\b', text)):
                text = text.replace('Private Const ' + size + ' As', 'Public Const ' + size + ' As')
            if name == 'EngineFacts':
                text += '''
Public Sub SetProbeHorizon(ByVal years As Long)
    mPrepared = True
    mYearTotal = years
End Sub
'''
            if name == 'EngineYear':
                text += '''
Public Sub SetOpeningProbe(ByRef v() As Double)
    Dim i As Long
    mVectorTotal = UBound(v)
    ReDim mVector(1 To mVectorTotal)
    For i = 1 To mVectorTotal
        mVector(i) = v(i)
    Next i
    ' An open year always holds its opening amounts and its layers of Roth access. These are 0.
    ReDim mOpened(1 To YO_TOTAL)
    ReDim mAccess(1 To ACCESS_LAYER_COUNT)
    mYear = 1
    mRateYear = 1
End Sub
'''
            cls.vm.add_module(text, name=name)

    def test_signs_and_explicit_divisors(self) -> None:
        """No sign product or implicit Integer divisor even where the value fits."""
        for a, b in ((-1., 2.), (-1., 201.), (1., -1.), (0., 0.), (-1., -199.),
                     (1., 199.), (1., math.nextafter(199., math.inf))):
            for pair in ((a, b), (b, a)):
                self.assertEqual(self.vm.run('EngineDecimal_OwnerPercent', pair), _primary_income_percent(pair))
        self.assertNotIn('sumSign * combinedSign', self.sources['EngineDecimal'])
        for module in ('EngineDecimal', 'EngineQuote', 'EngineYear', 'EngineLegal'):
            code = '\n'.join(line.split("'")[0] for line in self.sources[module].splitlines())
            self.assertNotRegex(code, r'(?i)(?:\\|\bMod)\s*\d')

    def test_state_replacement(self) -> None:
        """No state, earlier history or checked selection survives a bad replacement."""
        run = self.vm.run
        run('SetProbeHorizon', [125])
        good = [8.] + [0.] * 28 + [1., 31., 32.]
        for count, first, width in ((-1., 1, 32), (0.5, 1, 32), (126., 1, 32),
                                    (2.**30, 1, 32), (2147483647., 1, 32),
                                    (1., 0, 32), (0., 1, 30), (2., 1, 34)):
            with self.subTest(count=count, first=first, width=width):
                run('EngineYear_SetState', [vector(good), 32])
                self.assertEqual(run('EngineYear_History', [2]), 32.)
                bad = [99., *good[1:29], count, 0., 0.]
                with self.assertRaisesRegex(VBARuntimeError, '20733'):
                    run('EngineYear_SetState', [vector(bad, first), width])
                for method in ('State', 'History', 'Opened', 'Vector', 'Access', 'BeginPost', 'Open'):
                    with self.assertRaisesRegex(VBARuntimeError, '20733'):
                        run('EngineYear_' + method, [1])
                for method in ('VectorTotal', 'Select'):
                    with self.assertRaisesRegex(VBARuntimeError, '20733'):
                        run('EngineYear_' + method)
                with self.assertRaisesRegex(VBARuntimeError, '20810'):
                    run('EngineKernel_Posted')
        for years in (0, 125):
            run('SetProbeHorizon', [years])
            history = list(map(float, range(1, 2 * years + 1)))
            top = [9.] + [0.] * 28 + [float(years), *history]
            run('EngineYear_SetState', [vector(top), len(top)])
            self.assertEqual(run('EngineYear_State', [1]), 9.)
            with self.assertRaisesRegex(VBARuntimeError, '20733'):
                run('EngineYear_VectorTotal')

            self.assertEqual([run('EngineYear_History', [j + 1]) for j in range(len(history))], history)

    def select_opening(self) -> None:
        """Seed only the opening and call the ordinary annual selector and solver."""
        run = self.vm.run
        run('EngineLegal_SetConstants', [1.e-9])
        v = question(1.)
        v[62] = 5.  # Required spending. Both orders pay, from distinct accounts.
        run('SetOpeningProbe', [vector(v)])
        self.assertEqual(run('EngineYear_Select'), 0)
        self.assertEqual([run('EngineQuote_Out', [i]) for i in (7, 8)], [5., 0.])

    def test_constants_and_close_width(self) -> None:
        """Bad offsets and missing closing amounts must fail before the first unsafe read."""
        run = self.vm.run
        run('SetProbeHorizon', [2])
        run('EngineYear_SetState', [vector([8.] + [0.] * 29), 30])
        with self.subTest(first=2147483647), self.assertRaisesRegex(VBARuntimeError, '20733'):
            run('EngineYear_SetConstants', [vector([1.] * 7), 2147483647])
        with self.assertRaisesRegex(VBARuntimeError, '20733'):
            run('EngineYear_State', [1])
        run('EngineYear_SetConstants', [vector([1.] * 7), 1])
        start = vector([8.] + [0.] * 29)
        for width, deposits in ((29, 2), (30, 1), (31, 2), (30, 3)):
            with self.subTest(width=width, deposits=deposits):
                run('EngineYear_SetState', [start, 30])
                self.select_opening()
                run('EngineYear_BeginPost', [1])
                with self.assertRaisesRegex(VBARuntimeError, '20733'):
                    run('EngineYear_Commit', [1, vector([33.] * width), vector([9.] * deposits)])
                with self.assertRaisesRegex(VBARuntimeError, '20733'):
                    run('EngineYear_State', [1])
        run('EngineYear_SetState', [start, 30])
        self.select_opening()
        run('EngineYear_BeginPost', [1])
        run('EngineYear_Commit', [1, vector([33.] * 30), vector([7., 8.])])
        self.assertEqual(run('EngineYear_State', [1]), 33.)
        self.assertEqual(run('EngineYear_History', [2]), 8.)

    def test_raw_order_and_extent(self) -> None:
        """Fractional orders must never become 1 or 2. Funding owns the policy on integral codes."""
        run = self.vm.run
        for x, first, n in ((1.5, 1, 126), (2.5, 1, 126), (math.nextafter(1., 0.), 1, 126),
                            (2.**31, 1, 126), (1., 0, 126), (2., 1, 127)):
            with self.subTest(x=x, first=first, n=n):
                run('EngineQuote_Load', [vector(question(1.)), 126])
                self.assertEqual(run('EngineQuote_Allocation', [2]), 0.)
                with self.assertRaisesRegex(VBARuntimeError, '20721'):
                    run('EngineQuote_Load', [vector(question(x), first), n])
                self.assertFalse(run('EngineQuote_Pure'))
                for method, args in (('Plain', [0., False]), ('Local', [0., False, 1]),
                                     ('Allocation', [2]), ('Out', [1]), ('Fact', [74])):
                    with self.assertRaisesRegex(VBARuntimeError, '20721'):
                        run('EngineQuote_' + method, args)
                run('EngineQuote_Load', [vector(question(2.)), 126])
                self.assertEqual(run('EngineQuote_Allocation', [2]), 7.)
        for items, base in ((question(1.)[:10], 1), (question(2.), 0)):
            self.assertEqual(run('EngineFunding_Check', [vector(items, base)]), 20729)
        invalid = vector(question(3.))
        self.assertEqual(run('EngineFunding_Check', [invalid]), 20729)
        self.assertEqual(run('EngineFunding_Passes'), 0)
        # The order mutant intentionally bypasses the policy check in one transport.
        run('EngineQuote_Load', [invalid, 126])
        self.assertEqual(run('EngineQuote_Fact', [74]), 3.)

    def test_rejected_quote_revokes_posting(self) -> None:
        """A stale prior selection cannot authorize posting after a failed quote replacement."""
        run = self.vm.run
        run('SetProbeHorizon', [2])
        run('EngineYear_SetState', [vector([8.] + [0.] * 29), 30])
        self.select_opening()
        run('EngineFunding_Posted', [1])
        with self.assertRaisesRegex(VBARuntimeError, '20721'):
            run('EngineQuote_Load', [vector(question(1.5)), 126])
        with self.assertRaisesRegex(VBARuntimeError, '20733'):
            run('EngineYear_BeginPost', [1])
        with self.assertRaisesRegex(VBARuntimeError, '20730'):
            run('EngineFunding_Posted', [1])

    def test_independent_recovery_cannot_post(self) -> None:
        """A standalone solve cannot authorize an old annual selection or finish its post."""
        run = self.vm.run
        run('SetProbeHorizon', [2])
        for reject_first, started, exact in ((True, False, True), (False, False, False), (True, True, True)):
            with self.subTest(reject_first=reject_first, started=started, exact=exact):
                run('EngineYear_SetState', [vector([8.] + [0.] * 29), 30])
                self.select_opening()
                if started:
                    run('EngineYear_BeginPost', [1])
                if reject_first:
                    with self.assertRaisesRegex(VBARuntimeError, '20721'):
                        run('EngineQuote_Load', [vector(question(1.5)), 126])
                q = question(2.)
                q[62] = 5.
                self.assertEqual(run('EngineFunding_Check', [vector(q)]), 0)
                run('EngineQuote_Load', [vector(q), 126])
                self.assertEqual(run('EngineFunding_Solve', [exact, vector([0.] * 4), 4]), 0)
                self.assertEqual(run('EngineFunding_Posted', [1]), 5.)
                self.assertEqual([run('EngineQuote_Out', [i]) for i in (7, 8)], [0., 5.])
                self.assertEqual(run('EngineYear_Vector', [74]), 1.)
                with self.assertRaisesRegex(VBARuntimeError, '20733'):
                    if started:
                        run('EngineYear_Commit', [1, vector([33.] * 30), vector([9., 10.])])
                    else:
                        run('EngineYear_BeginPost', [1])
                self.assertEqual(run('EngineYear_State', [1]), 8.)
                self.assertEqual(run('EngineYear_Select'), 0)
                self.assertEqual([run('EngineQuote_Out', [i]) for i in (7, 8)], [5., 0.])
                run('EngineYear_BeginPost', [1])
                run('EngineYear_Commit', [1, vector([33.] * 30), vector([7., 8.])])
                self.assertEqual(run('EngineYear_History', [2]), 8.)

    def test_quote_replacement_cannot_change_a_pending_conversion(self) -> None:
        """The same draw with a different conversion must never change a selected close."""
        run = self.vm.run
        run('SetProbeHorizon', [2])
        run('EngineLegal_SetConstants', [1.e-9])
        facts = question(1.)
        facts[62], facts[70], facts[72], facts[74] = 5., 10., 2., 1.
        for method, args in (('Plain', [5., False]), ('Local', [5., False, 1]), ('Local', [5., False, 0])):
            for during in (False, True):
                with self.subTest(method=method, args=args, during=during):
                    run('EngineYear_SetState', [vector([20., 0., 10.] + [0.] * 27), 30])
                    run('SetOpeningProbe', [vector(facts)])
                    self.assertEqual(run('EngineYear_Select'), 0)
                    self.assertEqual(run('EngineFunding_Posted', [1]), 5.)
                    self.assertEqual(run('EngineQuote_Out', [10]), 2.)
                    if during:
                        run('EngineYear_BeginPost', [1])
                    status = run('EngineQuote_' + method, args)
                    if method == 'Plain':
                        self.assertEqual(status, 0)
                        self.assertEqual(run('EngineQuote_Out', [10]), 0.)
                    self.assertFalse(run('EngineFunding_AnnualSelected'))
                    self.assertTrue(run('EngineFunding_Convert'))
                    self.assertEqual(run('EngineQuote_Plain', [5., True]), 0)
                    with self.assertRaisesRegex(VBARuntimeError, '20730'):
                        run('EngineFunding_RepriceAnnual')
                    with self.assertRaisesRegex(VBARuntimeError, '20733'):
                        if during:
                            run('EngineYear_Commit', [1, vector([0.] * 30), vector([0., 0.])])
                        else:
                            run('EngineYear_BeginPost', [1])
                    self.assertEqual(run('EngineYear_Select'), 0)
                    self.assertEqual(run('EngineFunding_RepriceAnnual'), 0)
                    self.assertEqual(run('EngineQuote_Out', [10]), 2.)
                    run('EngineYear_BeginPost', [1])
                    run('EngineYear_Commit', [1, vector([15., 0., 8., 0., 2.] + [0.] * 25), vector([2., 0.])])
                    self.assertEqual(run('EngineYear_History', [1]), 2.)

        # A changed California schedule must not turn a pre-approved reprice into a different tax.
        facts[0] = facts[87] = facts[89] = facts[125] = 1.
        facts.extend([39., 0., 0., 0., 0.])
        for reseal in (False, True):
            with self.subTest(reseal=reseal):
                run('EngineYear_SetState', [vector([20., 0., 10.] + [0.] * 27), 30])
                run('SetOpeningProbe', [vector(facts)])
                self.assertEqual(run('EngineYear_Select'), 0)
                self.assertTrue(run('EngineQuote_Pure'))
                run('SchPiece', [1, 0, 1., 0.])
                self.assertFalse(run('EngineQuote_Pure'))
                if reseal:
                    run('EngineSchedule_Seal')
                    self.assertTrue(run('EngineQuote_Pure'))
                with self.assertRaisesRegex(VBARuntimeError, '20730'):
                    run('EngineFunding_RepriceAnnual')
                with self.assertRaisesRegex(VBARuntimeError, '20733'):
                    run('EngineYear_BeginPost', [1])

        # Kansas with a single flat band. A sign-only rewrite compares equal numerically.
        facts = question(1.)
        facts[62], facts[70], facts[72], facts[74] = 5., 10., 2., 1.
        facts[0], facts[51], facts[125] = 2., 1., 1.
        facts.extend([45., 0., 0., 0., 0.])
        for method, args in (('SchPiece', [1, 0, -0., -0.]),
                             ('SchChart', [1, 1, vector([0.]), vector([-0.]), vector([-0.])]),
                             ('SchFill', [1, 0, vector([-0.]), 1, 1, 1, 1, 1]),
                             ('SchKnot', [1, 1, 1., 1]),
                             ('EngineSchedule_Seal', []), ('EngineSchedule_ClearSchedules', []),
                             ('SchBegin', [1, 1, False]), ('EngineSchedule_SetConstants', [1., 1., 1., 1.])):
            with self.subTest(writer=method):
                run('EngineYear_SetState', [vector([20., 0., 10.] + [0.] * 27), 30])
                chart = facts[:-5] + [45., 1., 1., 0., 0., 0., 0., 1., 0.] if method == 'SchKnot' else facts
                run('SetOpeningProbe', [vector(chart)])
                self.assertEqual(run('EngineYear_Select'), 0)
                self.assertTrue(run('EngineFunding_AnnualSelected'))
                run(method, args)
                self.assertFalse(run('EngineFunding_AnnualSelected'))
                with self.assertRaisesRegex(VBARuntimeError, '20730'):
                    run('EngineFunding_RepriceAnnual')
                with self.assertRaisesRegex(VBARuntimeError, '20733'):
                    run('EngineYear_BeginPost', [1])

    def test_short_layer_span(self) -> None:
        """Reject an impossible span before allocation. Real harnesses may pass scratch capacity."""
        run = self.vm.run
        run('EngineLegal_SetConstants', [1.e-9])
        run('EngineQuote_Load', [vector(question(1.)), 126])
        for first, layers in ((1, -1), (1, 2), (0, 1), (2, 1)):
            with self.subTest(first=first, layers=layers):
                limits = vector([0.], first)
                self.assertEqual(run('EngineFunding_Begin', [False, limits, layers]), 20729)
                self.assertEqual(run('EngineFunding_End'), 3)
                self.assertFalse(run('EngineFunding_PassDue'))
                with self.assertRaisesRegex(VBARuntimeError, '20725'):
                    run('EngineLegal_Exhaustion', [0.] * 7 + [limits, layers, vector([0.])])
        for n in (0, 1):
            self.assertEqual(run('EngineFunding_Begin', [False, vector([0., 0.]), n]), 0)
            self.assertTrue(run('EngineFunding_PassDue'))

    def test_prepared_driver(self) -> None:
        """The live probe may change only the disposable harness, never any kernel source."""
        modules = probe_sources()
        original = parity.loader_sources()
        self.assertEqual([name for name, text in original.items() if text != modules[name]], ['ParityFunding'])
        self.assertEqual(modules['ParityFunding'].count('    PortProbe folderName'), 1)
        Interpreter().add_module(modules['ParityFunding'], name='ParityFunding')

    def test_long_guards_precede_size_arithmetic(self) -> None:
        """CI arithmetic can widen instead of raising. Pin the preconditions before the expressions."""
        for mod, proc, guard, expr in (
                ('Kernel', 'Close', 'Then Err.Raise', 'YS_TOTAL + 2 * k'),
                ('Year', 'SetState', 'EngineFacts_YearTotal()', 'YS_TOTAL + 2 * n'),
                ('Schedule', 'SchBegin', '2147483647 - mPieceTotal', 'mPieceTotal + knotCount + 1'),
                ('Funding', 'Begin', 'UBound(limits)', 'layers + 1'),
                ('Legal', 'Exhaustion', 'UBound(limits)', 'EngineMath_Accumulate')):
            with self.subTest(mod=mod, proc=proc):
                body = self.sources['Engine' + mod].split(' ' + ('SchBegin' if mod == 'Schedule' else
                    'Engine' + mod + '_' + proc) + '(', 1)[1].split('\nEnd ', 1)[0]
                self.assertIn(guard, body)
                self.assertLess(body.index(guard), body.index(expr))


# Install only into the disposable profile. Exercise the physical array bounds and
# error numbers on the same host, then run the normal household replay unchanged.
_PROBE = '''
Private Function PortError(ByVal action As Long, ByRef v() As Double, ByVal n As Long) As Long
    Dim observed As Double
    Dim points() As Double
    On Error GoTo Trapped
    Select Case action
        Case 1
            EngineYear_SetState v, n
        Case 2
            observed = EngineYear_State(YS_TAXABLE)
        Case 3
            observed = EngineYear_History(1)
        Case 4
            observed = EngineKernel_Posted()
        Case 5
            observed = EngineKernel_Close(n, 1)
        Case 6
            EngineQuote_Load v, n
        Case 7
            observed = EngineQuote_Plain(0, False)
        Case 8
            observed = EngineQuote_Local(0, False, 1)
        Case 9
            observed = EngineFunding_Posted(1)
        Case 10
            observed = SchBegin(1, n, False)
        Case 11
            observed = EngineLegal_Exhaustion(0, 0, 0, 0, 0, 0, 0, v, n, points)
        Case 12
            observed = EngineYear_BeginPost(1)
        Case 13
            observed = EngineYear_Select()
    End Select
    Exit Function
Trapped:
    PortError = Err.Number
    Resume Caught
Caught:
    On Error GoTo 0
End Function

Private Sub PortProbe(ByVal folderName As String)
    Dim top(1 To 32) As Double
    Dim accessLimits(1 To 4) As Double
    Dim q() As Double
    Dim rates(0 To 0, 1 To 4) As Double
    Dim k As Long
    Dim n As Long
    Dim f As Integer
    Dim original As Double
    If EngineKernel_Project(EngineFacts_YearTotal(), False, rates) <> 0 Then Refuse "No baseline."
    original = EngineKernel_Close(1, 1)
    If PortError(5, top, 1073741824) <> 20810 Then Refuse "Closing index."
    If EngineKernel_Close(1, 1) <> original Then Refuse "Lost the previous close."
    top(YS_HISTORY) = 1073741824
    If PortError(1, top, 32) <> 20733 Then Refuse "Oversized history."
    If PortError(4, top, 0) <> 20810 Then Refuse "Stale posted rows."
    top(YS_HISTORY) = 1
    top(31) = 71
    top(32) = 72
    EngineYear_SetState top, 32
    If EngineYear_History(1) <> 71 Or EngineYear_History(2) <> 72 Then Refuse "History order."
    top(YS_HISTORY) = 0.5
    If PortError(1, top, 32) <> 20733 Then Refuse "Fractional history."
    If PortError(2, top, 0) <> 20733 Then Refuse "Mixed state."
    If PortError(3, top, 0) <> 20733 Then Refuse "Old history."
    If PortError(12, top, 0) <> 20733 Then Refuse "Stale posting."
    If PortError(13, top, 0) <> 20733 Then Refuse "Stale selection."
    EngineYear_Start
    EngineYear_Open 1
    If EngineYear_Select() <> 0 Then Refuse "Failed recovery."
    n = EngineYear_VectorTotal()
    ReDim q(1 To n)
    For k = 1 To n
        q(k) = EngineYear_Vector(k)
    Next k
    q(QF_ORDER) = 1.5
    If PortError(6, q, n) <> 20721 Then Refuse "Rounded order."
    If EngineQuote_Pure() Then Refuse "Stale seal."
    If PortError(7, q, n) <> 20721 Then Refuse "Stale plain quote."
    If PortError(8, q, n) <> 20721 Then Refuse "Stale local quote."
    If PortError(12, q, n) <> 20733 Then Refuse "Posted a rejected quote."
    If PortError(9, q, n) <> 20730 Then Refuse "Stale settlement."
    If EngineYear_Select() <> 0 Then Refuse "Missing annual selection."
    If PortError(6, q, n) <> 20721 Then Refuse "Second rounded order."
    For k = 1 To 4
        accessLimits(k) = EngineYear_Access(k)
    Next k
    q(QF_ORDER) = 3 - EngineYear_Vector(QF_ORDER)
    If EngineFunding_Check(q) <> 0 Then Refuse "Independent check."
    EngineQuote_Load q, n
    If EngineFunding_Solve(True, accessLimits, 4) <> 0 Then Refuse "Independent solve."
    If EngineQuote_Fact(QF_ORDER) = EngineYear_Vector(QF_ORDER) Then Refuse "Order unchanged."
    If PortError(12, q, n) <> 20733 Then Refuse "Independent solve revived selection."
    If EngineYear_Select() <> 0 Then Refuse "Missing quote control."
    If EngineQuote_Plain(EngineFunding_Posted(1), Not EngineFunding_Convert()) <> QS_PRICED Then Refuse "Plain."
    If PortError(12, q, n) <> 20733 Then Refuse "Raw quote still authorized."
    If EngineYear_Select() <> 0 Then Refuse "Missing local control."
    If EngineQuote_Local(0, False, 0) = QS_PRICED Then Refuse "Invalid side accepted."
    If PortError(12, q, n) <> 20733 Then Refuse "Local quote still authorized."
    If EngineYear_Select() <> 0 Then Refuse "Annual reselection."
    EngineSettle_Post 1
    If EngineYear_State(YS_TAXABLE) <> original Then Refuse "Recovered close changed."
    q(QF_ORDER) = 3
    If EngineFunding_Check(q) <> 20729 Then Refuse "Wrong order fault."
    q(QF_ORDER) = 2
    EngineQuote_Load q, n
    If Not EngineQuote_Pure() Then Refuse "Reload failed."
    If EngineFunding_Begin(False, top, 2147483647) <> 20729 Then Refuse "Impossible layers."
    If EngineFunding_PassDue() Then Refuse "Invalid pass."
    If PortError(11, top, 2147483647) <> 20725 Then Refuse "Impossible exhaustion."
    If PortError(10, top, 2147483647) <> 20720 Then Refuse "Impossible bands."
    If EngineDecimal_OwnerPercent(1, 199) <> 1 Then Refuse "Positive sign."
    If EngineDecimal_OwnerPercent(-1, 2) <> 0 Then Refuse "Opposite signs."
    f = FreeFile
    Open folderName & "/port.txt" For Output As #f
    Print #f, "checked"
    Close #f
End Sub
'''


def probe_sources() -> dict[str, str]:
    """Inject checks at the initialized household boundary in a disposable harness copy."""
    modules = parity.loader_sources()
    anchor = '    LoadProjection folderName, householdName, False\n    EngineYear_Start'
    if modules['ParityFunding'].count(anchor) != 1:
        raise AssertionError('Missing unique projection setup')
    modules['ParityFunding'] = modules['ParityFunding'].replace(
        anchor, anchor.replace('    EngineYear_Start', '    PortProbe folderName\n    EngineYear_Start')) + _PROBE
    return modules


class PortStateInCalc(unittest.TestCase):
    """One live disposable session, with all production modules unmodified."""

    def test_refusal_and_recovery(self) -> None:
        """After rejection, compare every emitted opening and settlement to Python."""
        import engine_year_opening as opening
        from parity_fields import OPENING_FIELDS

        with TemporaryDirectory(prefix='port-state-') as scratch:
            profile = Path(scratch).resolve() / 'profile'
            folder = profile.parent / 'case'
            verdict, reason = parity.settle(parity.create_profile(profile), required=parity.calc_required())
            if verdict == 'skip':
                self.skipTest(reason)
            self.assertEqual(verdict, 'run', reason)
            parity.install_profile(profile, probe_sources())
            plan = opening.run_household('ks-single', opening.opening_households()['ks-single'])
            opening.write_opening(folder, [plan])
            outcome = parity.run_macro(profile, 'Standard.ParityFunding.ParityFunding_Run',
                                       {parity.FOLDER_VARIABLE: str(folder)}, done=folder / 'done.txt',
                                       started=folder / 'started.txt', limit=120)
            self.assertEqual(outcome.status, 'done', outcome)
            self.assertEqual((folder / 'port.txt').read_text('ascii').strip(), 'checked')
            self.assertEqual((folder / 'receipt.txt').read_bytes(), (folder / 'receipt_expected.txt').read_bytes())
            report = parity.compare(folder / 'expected.txt', folder / 'actual.txt', OPENING_FIELDS)
            self.assertTrue(report.exact, report.summary() + str(report.first))
            print(f'Port recovery in {outcome.seconds:.2f}s, {report.compared} fields equal.')
