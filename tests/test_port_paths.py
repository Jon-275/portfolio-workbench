"""Overflow decisions, setting layout and recovery of market paths on the two sides of the port."""

from __future__ import annotations

import math
import sys
from dataclasses import replace
from fractions import Fraction
from pathlib import Path
from unittest import TestCase

import engine_market_export as export
import engine_parity as parity
import python_baseline
import saved_ledger
import test_engine_market_parity as market_tests
from engine_fixture import write_values
from parity_fields import DRAWS_FIELDS
from vba_lint import undeclared_names

PATHS = Path(__file__).resolve().parents[1] / 'tools/vba/engine/EnginePaths.bas'
MAX = sys.float_info.max
DOWN = 2.0 ** -600
TOP = 2.0 ** 424
MIN = math.ulp(0.0)
# 48 of them are the second stream of the six-asset setting: six words and six normals, in two years of two random codes.
TOTAL = 694


def boundaries() -> list[tuple[float, float]]:
    """Straddle the last finite products and quotients, using powers of two and nonpowers."""
    cases = [(0., MIN), (sys.float_info.min, MIN), (1., MIN), (MAX, 1e-306), (MAX, MAX),
             (1e299, 1e299), (1 / DOWN, 1 / DOWN), (MAX, 1.), (1., MAX), (1., .5)]
    for e in [-400, 424, 512, 600, 1023]:
        x = math.ldexp(1., e)
        cases.extend([(math.nextafter(x, 0.), MIN), (x, MIN), (math.nextafter(x, MAX), MIN)])
    for b in [math.sqrt(MAX), 1 / DOWN, 3., 1.25, math.nextafter(1., MAX)]:
        a = MAX / b
        cases.extend([(math.nextafter(a, 0.), b), (a, b), (math.nextafter(a, MAX), b)])
    for b in [MIN, 1e-306, DOWN, 1 / 3, .5, math.nextafter(1., 0.)]:
        a = MAX * b
        cases.extend([(math.nextafter(a, 0.), b), (a, b), (math.nextafter(a, MAX), b)])
    return cases


def oracle(a: float, b: float) -> int:
    """One bit per exact result at or past the midpoint between MAX and 2**1024."""
    cutoff = 2**1024 - 2**970
    x, y = Fraction(a), Fraction(b)
    return int(x * y >= cutoff) + 2 * int(x / y >= cutoff)


def settings() -> list[export.DrawSetting]:
    """Actual Texas plan and two synthetic mixes, interleaving refusals and clean starts."""
    plan = saved_ledger.plan_inputs(python_baseline.read('tx-joint'))
    plan = replace(plan, values={**plan.values, 10: 37, 53: 37})
    plan = export.run_inputs(plan, seed=137, pairs=2, vary=True)
    base = export.assumptions(plan)
    cases = [export.DrawSetting('Texas', plan, 2, (1, 1001, 2001, 2101, 2205), base)]
    for n, volatility in [(2, 1e200), (6, 1e300)]:
        invalid = replace(plan, risk=replace(plan.risk, volatility=volatility))
        cases.append(export.DrawSetting(f'scale {volatility}', invalid, 2, (1,), base))
        mixes = tuple(tuple(.75 if j == i % n else .25 if j == (i + 1) % n else 0.
                            for j in range(n)) for i in range(8))
        mix = replace(plan.allocation,
                      asset_names=tuple(f'Asset {i}' for i in range(n)),
                      means=tuple((i + 1) / 64 for i in range(n)),
                      volatilities=tuple((i + 1) / 32 for i in range(n)),
                      ordinary_yields=(0.,) * n, qualified_yields=(0.,) * n,
                      correlation=tuple(tuple(1. if i == j else (i + j + 1) / 128 for i in range(n))
                                        for j in range(n)), working=mixes[:4], retirement=mixes[4:])
        cases.append(export.DrawSetting(f'{n} assets', replace(plan, allocation=mix), 2, (1, 1001, 2001), base))
    return cases


def instrument(sources: dict[str, str]) -> None:
    """Test the private predicates in the same profile, after the last valid setting."""
    anchor = '    RunDraws = expected'
    if sources['ParityMarket'].count(anchor) != 1:
        raise ValueError('RunDraws anchor changed')
    sources['ParityMarket'] = sources['ParityMarket'].replace(
        anchor, '    CheckLimits folderName, numbers\n' + anchor) + CHECKS
    sources['EnginePaths'] += ACCESS


class PathControls(TestCase):
    def test_products_do_not_overflow_during_the_overflow_check(self) -> None:
        """The former scaled test itself overflows when both factors are large."""
        text = PATHS.read_text(encoding='ascii')
        self.assertIn('If a * mDown >= 1 And b * mDown >= 1 Then\n        ProductOverflows = True\n'
                      '        Exit Function\n    End If\n    ProductOverflows = ((a * mDown) * b >= mTop)', text)
        self.assertTrue(math.isinf((1e299 * DOWN) * 1e299))
        for a, b in boundaries():
            flag = False
            if a > 1 and b > 1:
                flag = a * DOWN >= 1 and b * DOWN >= 1
                if not flag:
                    scaled = (a * DOWN) * b
                    self.assertTrue(math.isfinite(scaled))
                    flag = scaled >= TOP
            self.assertEqual(flag, bool(oracle(a, b) & 1), (a, b))

    def test_quotients_are_bounded_before_division(self) -> None:
        """Small positive divisors can overflow the scaled check too."""
        text = PATHS.read_text(encoding='ascii')
        self.assertIn('If a * mDown > b * mTop Then\n        QuotientOverflows = True\n'
                      '        Exit Function\n    End If\n    QuotientOverflows = ((a * mDown) / b >= mTop)', text)
        self.assertTrue(math.isinf((MAX * DOWN) / 1e-306))
        for a, b in boundaries():
            flag = False
            if b < 1 and a >= 2. ** -400:
                flag = a * DOWN > b * TOP
                if not flag:
                    scaled = (a * DOWN) / b
                    self.assertTrue(math.isfinite(scaled))
                    flag = scaled >= TOP
            self.assertEqual(flag, bool(oracle(a, b) & 2), (a, b))

    def test_vector_offsets_use_a_double_stride(self) -> None:
        """Even small, bounded Long products violate the port's indexing rule."""
        text = PATHS.read_text(encoding='ascii').split('Public Sub EnginePaths_Setup(', 1)[1].split('End Sub', 1)[0]
        self.assertIn('Dim stride As Double', text)
        self.assertIn('stride = mSize', text)
        self.assertNotRegex(text, r'\* (mSize|ACCOUNTS)\b|\bmSize \*')
        self.assertIn('stride * stride', text)

    def test_population_and_disposable_hooks(self) -> None:
        """Check both recovery settings and the exact Python refusal independently of a host."""
        sources = parity.loader_sources()
        instrument(sources)
        self.assertEqual(undeclared_names(sources), [])
        self.assertIn('Public Function OverflowBits(', sources['EnginePaths'])
        self.assertIn('CheckLimits folderName, numbers', sources['ParityMarket'])
        items = settings()
        self.assertEqual([len(s.inputs.allocation.means) for s in items], [5, 5, 2, 5, 6])
        total = 0
        for n, setting in enumerate(items, 1):
            ledger, reason = export.draws_expected(n, setting)
            total += len(ledger)
            if n in (2, 4):
                self.assertEqual(reason, 'Scaled asset volatility is too large')
                self.assertEqual(ledger, {(n, 0, 0, 1): 20810.})
            else:
                self.assertIsNone(reason)
                self.assertIn((n, 1001, 12, export.DRAW_FIELD['word']), ledger)
        self.assertEqual((total, len(boundaries())), (TOTAL, 58))


class PathLimitsInLibreOffice(market_tests.MarketInLibreOffice):
    def test_bounds_layout_recovery_and_exact_draws(self) -> None:
        """Compare real accepted and refused settings plus private arithmetic at the binary64 limits."""
        items = settings()
        _, refusals = export.write_draws(self.folder, items)
        self.assertEqual(set(refusals), {2, 4})
        inputs = boundaries()
        write_values(self.folder / 'operands.txt', [x for pair in inputs for x in pair])
        sources = parity.loader_sources()
        instrument(sources)
        parity.install_profile(self.profile, sources)
        self.ran(limit=120)
        self.assertEqual((self.folder / 'answered.txt').read_text().strip(), str(len(items)))
        self.assertEqual(export.read_refusals(self.folder / 'refused.txt'),
                         {n: f'20810 {message}' for n, message in refusals.items()})
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', DRAWS_FIELDS)
        self.assertTrue(report.exact, report.summary())
        self.assertEqual(report.compared, TOTAL)
        self.assertEqual((self.folder / 'limits.txt').read_text().splitlines(),
                         [str(oracle(*pair)) for pair in inputs] + ['recovered'])


ACCESS = """
Public Function OverflowBits(ByVal a As Double, ByVal b As Double) As Long
    If ProductOverflows(a, b) Then OverflowBits = 1
    If QuotientOverflows(a, b) Then OverflowBits = OverflowBits + 2
End Function
"""


CHECKS = """
Private Sub CheckLimits(ByVal folderName As String, ByRef good() As Double)
    Dim v() As Double
    Dim bad() As Double
    Dim n As Long
    Dim i As Long
    Dim delta As Long
    Dim f As Integer
    Dim code As Long
    Dim held As Double
    Dim message As String
    n = ParityCodec_ReadValues(folderName & "/operands.txt", v)
    f = FreeFile
    Open folderName & "/limits.txt" For Output As #f
    For i = 1 To n Step 2
        Print #f, CStr(OverflowBits(v(i), v(i + 1)))
    Next i
    EnginePaths_Spec 1
    held = EnginePaths_Word(1, 0)
    For delta = -1 To 1 Step 2
        ReDim bad(1 To UBound(good) + delta)
        For i = 1 To UBound(bad)
            If i <= UBound(good) Then bad(i) = good(i)
        Next i
        On Error Resume Next
        Err.Clear
        EnginePaths_Setup bad, UBound(bad)
        code = Err.Number
        message = Err.Description
        On Error GoTo 0
        If code <> 20730 Or message <> "PathDomain: the setting's length is not its asset count's." Then Refuse "Wrong vector refusal."
        On Error Resume Next
        Err.Clear
        n = EnginePaths_Count()
        code = Err.Number
        On Error GoTo 0
        If code <> 20730 Then Refuse "Stale setting."
        On Error Resume Next
        Err.Clear
        n = EnginePaths_Years()
        code = Err.Number
        On Error GoTo 0
        If code <> 20730 Then Refuse "Stale path."
        EnginePaths_Setup good, UBound(good)
        EnginePaths_Spec 1
        If EnginePaths_Word(1, 0) <> held Then Refuse "Random stream changed after setup failure."
    Next delta
    Print #f, "recovered"
    Close #f
End Sub
"""
