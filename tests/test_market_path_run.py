"""Run market path lifecycle checks against Python and the disposable Calc harness."""

from dataclasses import replace
import unittest

import engine_market_export as export
import engine_parity as parity
import test_engine_market_parity as market

READS = (
    'EnginePaths_Years()', 'EnginePaths_Return(1, 1)', 'EnginePaths_Inflation(1)',
    'EnginePaths_EndAge()', 'EnginePaths_MedicalFloor()', 'EnginePaths_Flexible()',
    'EnginePaths_DrawYears()', 'EnginePaths_Word(1, 0)', 'EnginePaths_Normal(1, 0)',
)


class Access(unittest.TestCase):
    def test_every_path_result_requires_a_completed_specification(self):
        """The run count belongs to setup. All other outputs belong to a completed specification."""
        source = parity.loader_sources()['EnginePaths']
        for call in READS:
            name = call.split('(')[0]
            body = source.split('Public Function ' + name + '(', 1)[1].split('End Function', 1)[0]
            with self.subTest(name=name):
                self.assertIn('If Not mSpecified Then Fault', body)


class PathInCalc(market.MarketInLibreOffice):
    def test_previous_path_cannot_escape_a_failed_call(self):
        """One process, successful generation, invalid code, bad setup, nonrandom path, successful replay."""
        actions = ['EnginePaths_Spec 0', 'EnginePaths_Setup numbers, 0',
                   *(f'answer = {call}' for call in READS)]
        cases = '\n'.join(f'        Case {i}\n            {action}' for i, action in enumerate(actions))
        checks = f"""
Private Sub MustFail(ByVal item As Long, ByRef numbers() As Double)
    Dim answer As Double
    Dim code As Long
    On Error GoTo Refused
    Select Case item
{cases}
    End Select
    On Error GoTo 0
    Err.Raise 20910, "Probe", "Stale access " & CStr(item)
    Exit Sub
Refused:
    code = Err.Number
    On Error GoTo 0
    If code <> 20730 Then Err.Raise 20910, "Probe", "Unexpected error " & CStr(code)
End Sub

Private Sub CheckPaths(ByRef numbers() As Double, ByVal count As Long)
    Dim stage As Long
    Dim item As Long
    For stage = 0 To 1
        EnginePaths_Spec 1
        MustFail stage, numbers
        For item = 2 To {len(actions) - 1}
            MustFail item, numbers
        Next item
        EnginePaths_Setup numbers, count
        MustFail 2, numbers
    Next stage
    EnginePaths_Spec 1
    EnginePaths_Spec 2206
    MustFail {len(actions) - 2}, numbers
    MustFail {len(actions) - 1}, numbers
End Sub
"""
        source = parity.loader_sources()
        anchor = '    EnginePaths_Setup numbers, count'
        self.assertEqual(source['ParityMarket'].count(anchor), 1)
        source['ParityMarket'] = source['ParityMarket'].replace(anchor, anchor + '\n    CheckPaths numbers, count') + checks
        parity.install_profile(self.profile, source)
        inputs = market.matrix()[export.HOST_HOUSEHOLD]
        setting = replace(export.subset_setting(inputs), codes=(1, 1001, 2206, 2207))
        _, refusals = export.write_draws(self.folder, [setting])
        self.assertFalse(refusals)
        self.ran(limit=120.)
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', market.DRAWS_FIELDS)
        self.assertTrue(report.exact, report.summary())
        self.assertGreater(report.compared, 1000)


class MarketContract(unittest.TestCase):
    def test_regular_and_market_runs_share_the_posting_loop(self):
        source = parity.loader_sources()
        kernel = source['EngineKernel']
        self.assertEqual(kernel.count('EngineSettle_Post k'), 1)
        for entry in ('EngineKernel_Project', 'EngineKernel_Market'):
            body = kernel.split('Public Function ' + entry + '(', 1)[1].split('End Function', 1)[0]
            self.assertIn('ProjectRows(', body)
        from vba_modules import ENGINE
        runner = next(m.path for m in ENGINE if m.name == 'EngineRunner')
        self.assertNotIn('EngineKernel_Market', runner.read_text('ascii'))
        self.assertIn('EngineKernel_Extra(k, 24)', source['EngineLedger'])


def trial_inputs():
    """Exercise a shock, retirement, survivor period, and the two reserve amounts in one small household."""
    import engine_fixture as fixture
    import engine_year_opening as opening

    name = 'tx-joint'
    raw = opening.opening_households()[name]
    plan = fixture.changed_plan(raw, name, {8: 60, 9: 59, 10: 61, 26: 800000, 53: 72, 54: 66, 97: 2})
    base = opening.run_household(name, plan)
    n = len(base.opened)
    shock = ((-.75,) * 4,) + ((.01, .03, .07, .025),) * (n - 1)
    return plan, base, (None, shock, shock, shock, shock, shock)


def trial_audit(plan, base, tapes):
    import engine_fixture as fixture
    import native_bootstrap
    import native_funding_paths
    from risk_engine.facts import plan_facts
    from risk_engine.native_annual import NativeAnnualModel
    from risk_engine.paths import Guardrail

    planned = None
    reference = {}
    for h, tape in enumerate(tapes, 1):
        prices = fixture.price_path(base.name, plan) if h == 6 else None
        facts = plan_facts(plan, prices)
        model = NativeAnnualModel.from_facts(plan, facts)
        if h in (3, 4):
            model.hold_medical_reserve(18000. if h == 3 else 25000., {
                y.age: (y.medical_index, y.long_term_care) for y in facts.years if not y.working})
        flexible = h in (2, 6)
        trial = model.run(tape or model.baseline_returns, audit=True,
                          guardrail=Guardrail(1., .25, .5) if flexible else None,
                          planned_openings=planned if flexible else None)
        if h == 1:
            planned = model.planned_openings(trial)
        if flexible and (trial.years[0].real_cut != 0 or not any(y.real_cut > 0 for y in trial.years[1:])):
            raise AssertionError('Expected equality at opening, then a retirement cut.')
        native = native_bootstrap._funding_row(h, model, trial, 'market')
        width = native_funding_paths.FIELD_COUNT
        for k, year in enumerate(trial.years, 1):
            start = 3 + k * width
            amounts = (*native[start:start + width], year.short, year.real_shortfall)
            for j, value in enumerate(amounts, 1):
                reference[h, 0, k, j] = float(value)
    return reference


class SpendingInCalc(market.MarketInLibreOffice):
    def test_baseline_guardrail_reserves_and_replay(self):
        """The ordinary path after both reserve stresses must have no leftover floor."""
        import engine_fixture as fixture
        import engine_year_opening as opening
        from parity_fields import fields_digest
        from test_written_rows import AUDIT

        plan, base, tapes = trial_inputs()
        n = len(base.opened)
        expected = trial_audit(plan, base, tapes)
        self.assertTrue(any(expected[3, 0, k, 8] != expected[4, 0, k, 8] for k in range(1, n + 1)))
        self.assertTrue(any(expected[5, 0, k, 8] != expected[4, 0, k, 8] for k in range(1, n + 1)))
        opening.write_supplied(self.folder, base, tapes)
        fixture.write_manifest(self.folder, fixture.Manifest(
            'path-audit', fields_digest(AUDIT), {'households': 1, 'years': n}))
        (self.folder / 'sample.txt').write_text('6\n', encoding='ascii')
        sources = parity.loader_sources()
        call = '        ended = EngineKernel_Project(years, supplied, rates)'
        self.assertEqual(sources['ParityFunding'].count(call), 1)
        sources['ParityFunding'] = sources['ParityFunding'].replace(call, """
        Dim planned() As Double
        Dim floorAmount As Double
        If h = 1 Then
            ReDim planned(1 To years)
            EngineYear_Start
            planned(1) = TestOpening()
            ended = EngineKernel_Project(years, supplied, rates)
            For k = 2 To years
                If Not EngineKernel_Entry(k - 1, 30, value) Then Refuse "Missing planned close."
                planned(k) = value
            Next k
        Else
            floorAmount = 0
            If h = 3 Then floorAmount = 18000
            If h = 4 Then floorAmount = 25000
            ended = EngineKernel_Market(years, rates, h = 2 Or h = 6, planned, 1, 0.25, 0.5, floorAmount)
        End If""")
        sources['EngineKernel'] += """
Public Function TestOpening() As Double
    TestOpening = InvestedOpening()
End Function
"""
        parity.install_profile(self.profile, sources)
        result = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run',
                                  {parity.FOLDER_VARIABLE: str(self.folder)}, done=self.folder / 'done.txt',
                                  started=self.folder / 'started.txt', limit=240.)
        self.settled(result)
        self.assertEqual(result.status, 'done', result)
        actual, repeated = fixture.read_ledger(self.folder / 'path_audit.txt', AUDIT)
        self.assertFalse(repeated)
        report = parity.compare_values(expected, actual, AUDIT)
        self.assertTrue(report.exact, report.summary() + str(report.first))
        self.assertEqual(report.compared, len(tapes) * n * 40)
        print(f'{report.compared} path values matched on {len(tapes)} paths of {n} years.')
