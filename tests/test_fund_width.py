"""One to ten assets: the second random stream, the early-loss flags, the asset limit and the kept setup.

The workbook still has five assets. These settings are built here, from the Texas test plan.
"""
from __future__ import annotations

import math
from collections.abc import Sequence
from dataclasses import replace
from typing import Any
from unittest import TestCase

import engine_market_export as export
import engine_parity as parity
import python_baseline
import saved_ledger
import test_engine_market_parity as market_tests
from parity_fields import DRAWS_FIELDS
from risk_engine import generator, market
from risk_engine.native_paths import NativeReturnModel
from risk_engine.paths import RiskInputs

SEEDS = (0, 2026, generator.MASK)
LIMIT_TEXT = 'A plan needs 1 to 10 assets.'
FLAGS_TEXT = 'Early-loss flags must be one True or False for each asset.'
MIXED = tuple(asset in (1, 6, 9) for asset in range(10))


def identity(size: int) -> tuple[tuple[float, ...], ...]:
    """Assets that move independently."""
    return tuple(tuple(float(r == c) for c in range(size)) for r in range(size))


def words(seed: int, counter: int, count: int) -> list[int]:
    """The words of the stream whose four state words are mixed from ``counter + 1`` to ``counter + 4``."""
    state = tuple(generator._mix((seed + (counter + word) * 0x9E3779B9) % 2**32) for word in range(1, 5))
    found = []
    for _ in range(count):
        word, state = generator.next_word(state)
        found.append(word)
    return found


def normals(seed: int, counter: int, years: int) -> list[list[float]]:
    """Six normals a year of that stream, by Box and Muller's formula."""
    drawn = words(seed, counter, 6 * years)
    values = []
    for first, second in zip(drawn[::2], drawn[1::2], strict=True):
        radius = math.sqrt(-2 * math.log((first + .5) / 2**32))
        angle = 2 * math.pi * (second + .5) / 2**32
        values += [radius * math.cos(angle), radius * math.sin(angle)]
    return [values[at:at + 6] for at in range(0, len(values), 6)]


def texas(**risk: Any) -> Any:
    """The Texas couple of the frozen tests with inflation varied."""
    plan = saved_ledger.plan_inputs(python_baseline.read('tx-joint'))
    plan = export.run_inputs(plan, seed=2026, pairs=2, vary=True)
    return replace(plan, risk=replace(plan.risk, **risk))


def widened(plan: Any, size: int, *, held: bool) -> Any:
    """The plan with ``size`` assets: the added ones held in every account, or at 0%."""
    mix = plan.allocation
    more = size - len(mix.means)
    added = tuple(.01 * (k + 1) if held else 0. for k in range(more))

    def weights(accounts: Sequence[Sequence[float]]) -> tuple[tuple[float, ...], ...]:
        return tuple((*(w * (1 - sum(added)) for w in account), *added) for account in accounts)

    correlation = tuple(tuple(mix.correlation[r][c] if max(r, c) < len(mix.means) else 1. if r == c else .05
                              for c in range(size)) for r in range(size))
    return replace(plan, allocation=replace(
        mix, asset_names=tuple(f'Asset {k}' for k in range(size)),
        means=(*mix.means, *(.03 + k / 128 for k in range(more))),
        volatilities=(*mix.volatilities, *(.08 + k / 64 for k in range(more))),
        ordinary_yields=(*mix.ordinary_yields, *(0.,) * more),
        qualified_yields=(*mix.qualified_yields, *(0.,) * more),
        correlation=correlation, working=weights(mix.working), retirement=weights(mix.retirement)))


def specs(plan: Any, base: Any, flags: tuple[bool, ...] | None = None) -> dict[int, market.PathSpec]:
    """Every path of a two-pair run, by code."""
    return {spec.code: spec for spec in market.path_specs(plan, base, pairs=2, early_loss=flags)}


class FundWidth(TestCase):
    """Python's paths for one to ten assets."""

    def test_the_two_streams_share_no_seed_word(self) -> None:
        for seed in SEEDS:
            with self.subTest(seed=seed):
                found = {generator._mix((seed + counter * 0x9E3779B9) % 2**32) for counter in range(1, 8001)}
                self.assertEqual(len(found), 8000)
                self.assertEqual([word for trial in (1, 1000) for word in generator.seed_state(export.second_seed(seed), trial)],
                                 [generator._mix((seed + (4 * (trial + 999) + word) * 0x9E3779B9) % 2**32)
                                  for trial in (1, 1000) for word in range(1, 5)])

    def test_each_asset_and_inflation_has_its_own_normal(self) -> None:
        """Hold one of ten independent assets at a time and read its normal back from the returns."""
        size, years = 10, 6
        for seed in SEEDS:
            for trial in (1, 1000):
                first, second = normals(seed, 4 * (trial - 1), years), normals(seed, 4 * (trial + 999), years)
                for asset in range(size):
                    with self.subTest(seed=seed, trial=trial, asset=asset + 1):
                        held = (tuple(float(k == asset) for k in range(size)),) * 4
                        model = NativeReturnModel(RiskInputs((0.,) * size, (.2,) * size, identity(size), held, held))
                        path = model.market_path(tuple(range(41, 41 + years)), 65, seed, trial - 1, vary_inflation=True,
                                                 persistence=0., inflation_sd=.001, lower=-.9, upper=.9)
                        scale = model._log_parameters(1, 1)[asset][0]
                        stream = first if asset < 5 else second
                        for year in range(years):
                            self.assertAlmostEqual(math.log1p(path.returns[year][0]) / scale, stream[year][asset % 5], places=9)
                            self.assertAlmostEqual((path.inflation[year] - .025) / .001, first[year][5], places=9)

    def test_an_asset_nobody_holds_changes_no_path(self) -> None:
        plan = texas()
        base = export.assumptions(plan)
        five = specs(plan, base)
        for size in range(6, 11):
            with self.subTest(assets=size):
                self.assertEqual(specs(widened(plan, size, held=False), base), five)

    def test_the_flags_alone_choose_the_assets_that_fall(self) -> None:
        plan = widened(texas(), 10, held=True)
        base = export.assumptions(plan)
        mix, risk = plan.allocation, plan.risk
        retirement, opening = int(plan.values[10]), int(plan.values[8])
        at = max(opening + 1, retirement) - opening - 1
        for flags in (MIXED, (True,) * 10, (False,) * 10):
            for stress, loss in enumerate(risk.stress_returns):
                with self.subTest(flags=flags, loss=loss):
                    returns = specs(plan, base, flags)[2001 + stress].returns
                    for account, weights in enumerate(mix.retirement):
                        before = sum(w * (1 + m) for w, m in zip(weights, mix.means, strict=True))
                        after = sum(w * (1 + (loss if flag else m))
                                    for w, m, flag in zip(weights, mix.means, flags, strict=True))
                        self.assertAlmostEqual(returns[at][account],
                                               after / before * (1 + base.returns_retired[account]) - 1, places=12)
        quiet = specs(plan, base, (False,) * 10)[2001].returns
        self.assertEqual(quiet, market.base_returns(plan, base, market.plan_ages(plan)))
        self.assertEqual(specs(plan, base), specs(plan, base, (True, True, *(False,) * 8)))

    def test_flags_of_another_shape_are_refused(self) -> None:
        plan = texas()
        base = export.assumptions(plan)
        wrong: list[Any] = [(True,) * 4, (True,) * 6, (1, 1, 0, 0, 0), (True, True, False, False, 2)]
        for flags in wrong:
            with self.subTest(flags=flags), self.assertRaisesRegex(ValueError, FLAGS_TEXT):
                specs(plan, base, flags)

    def test_a_plan_needs_one_to_ten_assets(self) -> None:
        for size in (0, 11):
            weights = (tuple(float(k == 0) for k in range(size)),) * 4
            with self.subTest(assets=size), self.assertRaisesRegex(ValueError, LIMIT_TEXT):
                NativeReturnModel(RiskInputs((-2.,) * size, (.1,) * size, identity(size), weights, weights))


def settings() -> list[export.DrawSetting]:
    """Settings in an order that tries the kept setup: the same again, another, a refused one, the same refused again."""
    plan = texas()
    base = export.assumptions(plan)
    long = replace(plan, values={**plan.values, 8: 0., 10: 65., 53: 125.})
    ten = widened(long, 10, held=True)
    codes = (1, 1000, 1001, 2000, 2001, 2113, 2205)
    short = (1, 1002, 2001, 2101, 2205)
    found = [export.DrawSetting(f'ten assets, seed {seed}', replace(ten, risk=replace(ten.risk, seed=seed)), 1000, codes,
                                export.assumptions(ten)) for seed in SEEDS]
    late = replace(plan, risk=replace(plan.risk, seed=2**32))
    other = replace(plan, risk=replace(plan.risk, seed=7))
    wide = widened(plan, 10, held=True)
    found += [export.DrawSetting(name, inputs, 2, short, base, flags) for name, inputs, flags in (
        ('five', plan, None), ('five again', plan, None), ('another seed', other, None), ('five after another', plan, None),
        ('refused late', late, None), ('five after a refusal', plan, None), ('refused late once more', late, None),
        ('refused late again', late, None), ('five after two refusals', plan, None),
        ('assets 1 and 3 fall', plan, (True, False, True, False, False)), ('none falls', plan, (False,) * 5),
        ('all ten fall', wide, (True,) * 10), ('assets 2, 7 and 10 fall', wide, MIXED))]
    found += [export.DrawSetting(f'{size} assets, the added ones at 0%', widened(plan, size, held=False), 2, short, base)
              for size in range(6, 11)]
    return found


class FundWidthInLibreOffice(market_tests.MarketInLibreOffice):
    """The same settings in VBA."""

    def test_every_draw_return_and_refusal_equals_python(self) -> None:
        items = settings()
        _, refusals = export.write_draws(self.folder, items)
        self.assertEqual([items[n - 1].name for n in refusals],
                         ['refused late', 'refused late once more', 'refused late again'])
        sources = parity.loader_sources()
        anchor = '    RunDraws = expected'
        self.assertEqual(sources['ParityMarket'].count(anchor), 1)
        sources['ParityMarket'] = sources['ParityMarket'].replace(
            anchor, '    CheckKept folderName, numbers, count\n' + anchor) + CHECKS
        sources['EnginePaths'] += ACCESS
        parity.install_profile(self.profile, sources)
        self.ran(limit=600)
        self.assertEqual(export.read_refusals(self.folder / 'refused.txt'),
                         {n: f'20810 {message}' for n, message in refusals.items()})
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', DRAWS_FIELDS)
        self.assertTrue(report.exact, report.summary() + ''.join(
            f'\n  {items[d.trial - 1].name}, code {d.policy}, slot {d.year}, {d.field}: {d.expected} != {d.actual}'
            for d in report.first))
        place = len(export.setting_vector(items[-1].inputs, 2, items[-1].base))
        self.assertEqual((self.folder / 'kept.txt').read_text().split(), [str(place), 'faults', 'ended'])
        print(f'\nfund width: {len(items)} settings, {report.compared:,} values equal by hex; {place} places of the kept '
              'setup checked')


ACCESS = """
Public Function KeptHolds(ByVal place As Long, ByVal x As Double) As Boolean
    KeptHolds = False
    If mKeptLength = 0 Then Exit Function
    KeptHolds = (mKept(place) = x)
End Function

Public Function KeptNothing() As Boolean
    KeptNothing = (mKeptLength = 0)
End Function
"""


CHECKS = """
Private Sub CheckKept(ByVal folderName As String, ByRef good() As Double, ByVal count As Long)
    Dim v() As Double
    Dim i As Long
    Dim attempt As Long
    Dim code As Long
    Dim flagPlace As Long
    Dim f As Integer
    ReDim v(1 To count)
    For i = 1 To count
        v(i) = good(i)
    Next i
    For i = 1 To count
        EnginePaths_Setup good, count
        If Not KeptHolds(i, good(i)) Then Refuse "The accepted setting is not kept."
        v(i) = good(i) + 0.000001
        If TrySetup(v, count) = 0 Then
            If Not KeptHolds(i, v(i)) Then Refuse "A change was not read at place " & CStr(i)
        ElseIf Not KeptNothing() Then
            Refuse "A refused setting was kept at place " & CStr(i)
        End If
        v(i) = good(i)
    Next i
    flagPlace = PS_STRESS_COUNT + PATH_RETURN_STRESSES + 1 + 2 * good(PS_STRESS_COUNT + PATH_RETURN_STRESSES + 1) + 1
    v(flagPlace) = 2
    For attempt = 1 To 2
        If TrySetup(v, count) <> 20730 Then Refuse "A flag of 2 was accepted."
    Next attempt
    v(flagPlace) = good(flagPlace)
    i = PS_STRESS_COUNT + PATH_RETURN_STRESSES + 1
    v(i) = 0
    If TrySetup(v, count) <> ENGINE_ERROR Then Refuse "A plan without assets was accepted."
    v(i) = good(i)
    ReDim v(1 To count + 1)
    For i = 1 To count
        v(i) = good(i)
    Next i
    For attempt = 1 To 2
        If TrySetup(v, count + 1) <> 20730 Then Refuse "A longer setting was accepted."
    Next attempt
    f = FreeFile
    Open folderName & "/kept.txt" For Output As #f
    Print #f, CStr(count)
    Print #f, "faults"
    Print #f, "ended"
    Close #f
End Sub

Private Function TrySetup(ByRef v() As Double, ByVal count As Long) As Long
    Dim code As Long
    On Error GoTo Trapped
    EnginePaths_Setup v, count
    TrySetup = 0
    Exit Function
Trapped:
    code = Err.Number
    Resume Caught
Caught:
    On Error GoTo 0
    TrySetup = code
End Function
"""
