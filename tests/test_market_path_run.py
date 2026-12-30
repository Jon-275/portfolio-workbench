"""Run market path lifecycle checks against Python and the disposable Calc harness."""

from dataclasses import replace
import unittest

import engine_market_export as export
import engine_parity as parity
from shared_state_baseline import zero_return_rows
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
        Case 11
            EnginePaths_Setup numbers, UBound(numbers)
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
    Dim partial() As Double
    Dim i As Long
    For item = PS_STRESS_COUNT To PS_STRESS_COUNT + PATH_RETURN_STRESSES
        ReDim partial(1 To item)
        For i = 1 To item
            partial(i) = numbers(i)
        Next i
        MustFail 11, partial
    Next item
    ReDim partial(1 To count)
    For i = 1 To count
        partial(i) = numbers(i)
    Next i
    i = PS_STRESS_COUNT + PATH_RETURN_STRESSES + 1
    partial(i) = partial(i) - 0.25
    MustFail 11, partial
    EnginePaths_Setup numbers, count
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


def trial_inputs(retirement=61):
    """Exercise a shock, retirement, survivor period, and the two reserve amounts in one small household."""
    import engine_fixture as fixture
    import engine_year_opening as opening

    name = 'tx-joint'
    raw = opening.opening_households()[name]
    plan = fixture.changed_plan(raw, name, {8: 60, 9: 59, 10: retirement, 26: 800000, 53: 72, 54: 66, 97: 2})
    base = opening.run_household(name, plan)
    n = len(base.opened)
    shock = ((-.75,) * 4,) + ((.01, .03, .07, .025),) * (n - 1)
    return plan, base, (None, shock, shock, shock, shock, shock)


def trial_audit(plan, base, tapes):
    import engine_fixture as fixture
    from risk_engine import market_batch
    from risk_engine.market_layout import funding_paths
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
        native = market_batch._funding_row(h, model, trial, 'market')
        width = funding_paths.FIELD_COUNT
        for k, year in enumerate(trial.years, 1):
            start = 3 + k * width
            amounts = (*native[start:start + width], year.short, year.real_shortfall)
            for j, value in enumerate(amounts, 1):
                reference[h, 0, k, j] = float(value)
    return reference


# Instrument the disposable harness only. A failed attempt must retire the previous
# completed transaction before checking the new settings or the next opening.
REFUSAL_CHECKS = """
Private Sub AssertRejected(ByVal which As Long, ByRef values() As Double, ByRef supplied() As Double, ByVal years As Long)
    Dim rc As Long
    Dim statusCode As Long
    Dim old As Double
    Dim j As Long
    Dim change As Long
    Dim expectedYear As Long
    Dim message As String
    expectedYear = years
    If EngineSettle_Checks() < 1 Then Refuse "Missing precondition settlement."
    On Error GoTo Rejected
    Select Case which
        Case 1
            rc = EngineKernel_Scenario(2206, values, 1, 0.25, 0.5)
        Case 2
            j = PS_STRESS_COUNT + PATH_RETURN_STRESSES + 2
            old = supplied(j)
            supplied(j) = old + 0.0001
            rc = EngineKernel_Scenario(2206, supplied, 1, 0.25, 0.5)
        Case 6
            j = PS_STRESS_COUNT + PATH_RETURN_STRESSES + 2 + 2 * supplied(PS_STRESS_COUNT + PATH_RETURN_STRESSES + 1)
            old = supplied(j)
            supplied(j) = 1 - old
            rc = EngineKernel_Scenario(2206, supplied, 1, 0.25, 0.5)
        Case 3
            rc = EngineKernel_Market(years, supplied, True, values, 2, 0.25, 0.5, 0)
        Case 4, 5
            change = 2
            If which = 5 Then change = years
            expectedYear = change - 1
            old = values(change)
            values(change) = -1
            rc = EngineKernel_Market(years, supplied, True, values, 1, 0.25, 0.5, 0)
    End Select
    On Error GoTo 0
    Refuse "Invalid scenario accepted " & CStr(which)
Rejected:
    statusCode = Err.Number
    message = Err.Description
    On Error GoTo 0
    If which = 6 And message <> "The market mix does not match the loaded plan." Then Refuse "Wrong flag refusal: " & message
    If statusCode <> ENGINE_ERROR Then Refuse "Wrong scenario error " & CStr(statusCode)
    If which = 2 Or which = 6 Then supplied(j) = old
    If change > 0 Then values(change) = old
    If EngineSettle_Checks() <> 0 Then Refuse "Past settlement survived refusal " & CStr(which)
    StaleRead expectedYear, False
    StaleRead expectedYear, True
    NoTrial
End Sub

Private Sub NoTrial()
    Dim fields() As Double
    Dim present() As Boolean
    Dim statusCode As Long
    ReDim fields(1 To 285)
    ReDim present(1 To 285)
    fields(1) = 2206
    present(1) = True
    On Error GoTo Refused
    EngineKernel_Trial fields, present
    On Error GoTo 0
    Refuse "A trial without a completed scenario was readable."
Refused:
    statusCode = Err.Number
    On Error GoTo 0
    If statusCode <> ENGINE_ERROR Then Refuse "Wrong trial fault."
    ' Hosts differ on bounds after Erase. Neither may return the old number or presence flag.
    CheckErased fields, present
End Sub

Private Sub CheckErased(ByRef fields() As Double, ByRef present() As Boolean)
    Dim oldCode As Double
    Dim oldFlag As Boolean
    On Error Resume Next
    oldCode = fields(1)
    oldFlag = present(1)
    On Error GoTo 0
    If oldCode = 2206 Or oldFlag Then Refuse "Prior trial contents retained."
End Sub

Private Sub StaleRead(ByVal k As Long, ByVal settlement As Boolean)
    Dim readValue As Double
    Dim ok As Boolean
    Dim statusCode As Long
    On Error GoTo Refused
    If settlement Then
        ok = EngineSettle_Read(k, 1, readValue)
    Else
        readValue = EngineKernel_Posted()
    End If
    On Error GoTo 0
    Refuse "Past result survived refusal."
Refused:
    statusCode = Err.Number
    On Error GoTo 0
    If settlement And statusCode <> 20734 Then Refuse "Wrong settlement fault."
    If Not settlement And statusCode <> ENGINE_ERROR Then Refuse "Wrong kernel fault."
End Sub
"""


class SpendingInCalc(market.MarketInLibreOffice):
    def test_baseline_guardrail_reserves_and_replay(self):
        """The ordinary path after both reserve stresses must have no leftover floor."""
        import engine_fixture as fixture
        import engine_year_opening as opening
        from parity_fields import fields_digest
        from test_written_rows import AUDIT

        plan, base, tapes = trial_inputs(retirement=63)
        from risk_engine.facts import plan_facts
        self.assertTrue(plan_facts(plan).years[1].working)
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
        declarations = '    Dim samplePath As Long'
        self.assertEqual(sources['ParityFunding'].count(declarations), 1)
        sources['ParityFunding'] = sources['ParityFunding'].replace(
            declarations, declarations + '\n    Dim planned() As Double\n    Dim floorAmount As Double')
        sources['ParityFunding'] = sources['ParityFunding'].replace(call, """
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
        # Probe immediately after export, before the next iteration rebuilds and invalidates facts.
        anchor = '    Next h\n    If auditPath Then Close #fAudit'
        self.assertEqual(sources['ParityFunding'].count(anchor), 1)
        sources['ParityFunding'] = sources['ParityFunding'].replace(anchor, '''
        NoTrial
        If h = 1 Then AssertRejected 3, planned, rates, years
        If h = 2 Then AssertRejected 4, planned, rates, years
        If h = 3 Then AssertRejected 5, planned, rates, years
''' + anchor)
        sources['ParityFunding'] += REFUSAL_CHECKS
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


class MarketCalendar(unittest.TestCase):
    def test_rebuild_prices_and_both_policies_before_a_market_run(self):
        source = parity.loader_sources()
        self.assertTrue('Public Sub EngineFacts_PricePath(' in source['EngineFacts'])
        kernel = source['EngineKernel']
        body = kernel.split('Private Sub PrepareScenario(', 1)[1].split('End Sub', 1)[0]
        for name in ('Scenario', 'Pair'):
            entry = kernel.split('Public Function EngineKernel_' + name + '(', 1)[1].split('End Function', 1)[0]
            self.assertLess(entry.index('PrepareScenario '), entry.index('EngineKernel_Market('))
        body += kernel.split('Private Sub PriceScenario(', 1)[1].split('End Sub', 1)[0]
        marks = ['EngineFacts_Reset', 'EnginePaths_Reset', 'LBound(settings)', 'EnginePaths_Setup',
                 'EnginePaths_Spec', 'PriceScenario rates', 'EngineFacts_PricePath',
                 'EnginePolicy_Build', 'EngineStatePolicy_Build']
        indices = [body.rindex(mark) for mark in marks]
        self.assertEqual(indices, sorted(indices))


def scenario_audit(plan, codes, *, pairs=1):
    """Compute fresh, separately priced expected rows for each path, including repeated codes."""
    from risk_engine import market_batch
    from risk_engine.market_layout import funding_paths
    from risk_engine import market as paths
    from risk_engine.facts import assumptions, plan_facts
    from risk_engine.native_annual import NativeAnnualModel
    from risk_engine.paths import Guardrail

    base = NativeAnnualModel.from_facts(plan, plan_facts(plan))
    planned = base.planned_openings(base.run(base.baseline_returns))
    specs = {s.code: s for s in paths.path_specs(plan, assumptions(plan), pairs=pairs)}
    reference = {}
    records = {}
    lengths = []
    for h, code in enumerate(codes, 1):
        spec = specs[code]
        model = paths.priced_model(plan, spec)
        trial = model.run(spec.returns, audit=True,
                          guardrail=Guardrail(*plan.risk.guardrail) if spec.flexible else None,
                          planned_openings=planned if spec.flexible else None)
        lengths.append(len(trial.years))
        row = market_batch._trial_row(code, model, trial, 'market', 12345)
        if len(row) != 286 or (row[1], row[27], row[-1]) != ('market', 12345, 'market'):
            raise AssertionError('Trial layout changed.')
        for j, value in enumerate(row[:285], 1):
            if j not in (2, 28) and value is not None:
                records[h, 0, 0, j] = float(value)
        native = market_batch._funding_row(h, model, trial, 'market')
        width = funding_paths.FIELD_COUNT
        for k, year in enumerate(trial.years, 1):
            start = 3 + k * width
            amounts = (*native[start:start + width], year.short, year.real_shortfall)
            for j, value in enumerate(amounts, 1):
                reference[h, 0, k, j] = float(value)
    return lengths, reference, records


class ScenarioInCalc(market.MarketInLibreOffice):
    def test_generated_scenarios_rebuild_and_revert_calendar(self):
        """Generate every path in VBA. Only model settings and identities cross the boundary."""
        plan, base, _ = trial_inputs()
        codes = (1, 1001, 2001, 2101, 2203, 2204, 2205, 2206, 2207, 1)
        self.compare_paths(plan, base, codes, 45)

    def test_unfunded_trial_summary(self):
        """A large second-year bill leaves a gap and distinguishes it from the maximum shortfall."""
        import engine_fixture as fixture
        import engine_year_opening as opening

        plan, base, _ = trial_inputs()
        bills = {base.opened[1].calendar_year: 5000000., base.opened[3].calendar_year: 6000000.}
        plan = fixture.changed_plan(plan, base.name, {}, one_offs=bills)
        base = opening.run_household(base.name, plan)
        self.compare_paths(plan, base, (1, 1001, 2206), 12, require_gap=True)

    def test_reserve_excludes_care_and_counts_surcharge_once(self):
        """Two retirees with a surcharge and long-term care. The survivor has a smaller floor."""
        import engine_fixture as fixture
        import engine_year_opening as opening
        from risk_engine.facts import plan_facts
        from risk_engine.native_annual import NativeAnnualModel

        raw, case, _ = trial_inputs()
        plan = fixture.changed_plan(raw, case.name, {
            8: 64, 9: 64, 10: 65, 53: 70, 54: 66, 58: 65, 59: 6000, 60: 5,
            101: 1, 104: 65, 105: 65, 106: 1200, 107: 600, 108: 1200, 109: 600,
            112: 0, 113: 0, 114: 200, 115: 200, 122: 900000, 123: 900000,
            138: 'MFJ', 139: 'MFJ', 140: 2025, 141: 2026,
        })
        base = opening.run_household(case.name, plan)
        facts = plan_facts(plan)
        model = NativeAnnualModel.from_facts(plan, facts)
        regular = model.run(model.baseline_returns, audit=True)
        self.assertGreater(regular.years[0].audit['Healthcare']['L'], 0)
        self.assertGreater(facts.years[0].long_term_care, 0)
        actual = self.compare_paths(plan, base, (2206, 2207, 2206), 6)
        for h, floor in enumerate((18000, 25000, 18000), 1):
            model.hold_medical_reserve(floor, {
                y.age: (y.medical_index, y.long_term_care) for y in facts.years if not y.working})
            stress = model.run(model.baseline_returns, audit=True)
            for k in (1, 3):
                year = facts.years[k - 1]
                stressed = stress.years[k - 1].audit
                surcharge = stressed['Healthcare']['L']
                if k == 1:
                    self.assertGreater(surcharge, 0)
                scaled = floor * year.medical_index * (1 if k == 1 else plan.values[57])
                extra = scaled - (year.medical + surcharge - year.long_term_care)
                self.assertGreater(extra, 0)
                self.assertEqual(actual[h, 0, k, 8], (year.medical + extra) + surcharge)
                self.assertEqual(actual[h, 0, k, 11], min(year.medical + surcharge, year.qualified_medical + surcharge))
                self.assertEqual(actual[h, 0, k, 12], stressed['Cash_Flow']['E'])

    def compare_paths(self, plan, base, codes, longest, require_gap=False):
        import math

        import engine_fixture as fixture
        import engine_year_opening as opening
        from parity_fields import fields_digest
        from risk_engine.facts import plan_facts
        from risk_engine.native_annual import NativeAnnualModel
        from test_written_rows import AUDIT

        lengths, expected, records = scenario_audit(plan, codes)
        n = len(base.opened)
        self.assertEqual((lengths[0], max(lengths), lengths[-1]), (n, longest, n))
        model = NativeAnnualModel.from_facts(plan, plan_facts(plan))
        initial = model.run(model.baseline_returns).opening_balance
        adjacent = math.nextafter(initial, math.inf)
        opening.write_supplied(self.folder, base, (None,) * len(codes))
        fixture.write_manifest(self.folder, fixture.Manifest(
            'path-audit', fields_digest(AUDIT), {'households': 1, 'years': n}))
        (self.folder / 'sample.txt').write_text('1\n', encoding='ascii')
        other = fixture.changed_plan(plan, base.name, {131: .017})
        self.assertEqual(export.setting_vector(plan, 1)[:-8], export.setting_vector(other, 1)[:-8])
        self.assertNotEqual(export.setting_vector(plan, 1)[-8:], export.setting_vector(other, 1)[-8:])
        (self.folder / 'scenarios.txt').write_text(
            opening._line('settings', export.setting_vector(plan, 1)) +
            opening._line('guard', plan.risk.guardrail) + opening._line('ids', codes) +
            opening._line('other', export.setting_vector(other, 1)) +
            opening._line('edge', (initial, adjacent)), encoding='ascii')
        sources = parity.loader_sources()
        self.assertIn('Public Sub EngineKernel_Trial(', sources['EngineKernel'])
        if require_gap:
            self.assertEqual(records[1, 0, 0, 5], 62.)
            self.assertGreater(records[1, 0, 0, 6], records[1, 0, 0, 13])
        end_loop = '    Next h\n    If auditPath Then Close #fAudit'
        replacements = {
            end_loop: '''
        ExportTrial folderName, h
        If h = 1 Then AssertRejected 1, otherPlan, vec, years
        If h = 2 Then AssertRejected 2, otherPlan, vec, years
        If h = 3 Then AssertRejected 6, otherPlan, vec, years
''' + end_loop,
            '        ended = EngineKernel_Project(years, supplied, rates)': """
        Dim marketLines() As String
        Dim vec() As Double
        Dim guard() As Double
        Dim ids() As Double
        Dim otherPlan() As Double
        Dim edge() As Double
        If ParityCodec_ReadLines(folderName & "/scenarios.txt", marketLines) <> 5 Then Refuse "Missing scenarios."
        If WalkLine(marketLines(1), "settings", vec) < 1 Then Refuse "Missing settings."
        If WalkLine(marketLines(2), "guard", guard) <> 3 Then Refuse "Missing guard."
        If WalkLine(marketLines(3), "ids", ids) < h Then Refuse "Missing scenario identity."
        If WalkLine(marketLines(4), "other", otherPlan) <> UBound(vec) Then Refuse "Wrong plan size."
        If WalkLine(marketLines(5), "edge", edge) <> 2 Then Refuse "Missing opening checks."
        If h = 1 Then CheckThreshold edge
        ended = EngineKernel_Scenario(CLng(ids(h)), vec, guard(1), guard(2), guard(3))""",
            'If EngineKernel_Posted() <> years': 'If EngineKernel_Posted() <> EnginePaths_Years()',
            'If auditPath Then ExportAudit fAudit, h, years': 'If auditPath Then ExportAudit fAudit, h, EnginePaths_Years()',
        }
        sources['ParityFunding'] += REFUSAL_CHECKS
        sources['ParityFunding'] += """
Private Sub ExportTrial(ByVal folderName As String, ByVal h As Long)
    Dim fields() As Double
    Dim present() As Boolean
    Dim f As Integer
    Dim j As Long
    EngineKernel_Trial fields, present
    If LBound(fields) <> 1 Or UBound(fields) <> 285 Then Refuse "Wrong record width."
    If LBound(present) <> 1 Or UBound(present) <> 285 Then Refuse "Wrong presence width."
    f = FreeFile
    If h = 1 Then
        Open folderName & "/trial.txt" For Output As #f
    Else
        Open folderName & "/trial.txt" For Append As #f
    End If
    For j = 1 To 285
        If present(j) Then Print #f, ParityCodec_LedgerLine(h, 0, 0, j, fields(j))
    Next j
    Close #f
End Sub
"""
        sources['EngineKernel'] += """
Public Sub CheckThreshold(ByRef edge() As Double)
    EngineYear_Start
    If EngineFacts_Year(1, FACT_WORKING) <> 0 Then Err.Raise ENGINE_ERROR, "Probe", "Must be retired."
    If InvestedOpening() <> edge(1) Then Err.Raise ENGINE_ERROR, "Probe", "Different opening."
    If MarketReduction(1, edge(1), 1, 0.25, 0.5) <> 0 Then Err.Raise ENGINE_ERROR, "Probe", "Cut at equality."
    If MarketReduction(1, edge(2), 1, 0.25, 0.5) <= 0 Then Err.Raise ENGINE_ERROR, "Probe", "Missed cut."
End Sub
"""
        for anchor, replacement in replacements.items():
            self.assertEqual(sources['ParityFunding'].count(anchor), 1)
            sources['ParityFunding'] = sources['ParityFunding'].replace(anchor, replacement)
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
        self.assertEqual(report.compared, sum(lengths) * 40)
        print(f'{report.compared} generated path values matched across {lengths} years per path.')
        fields = tuple(f'column {index}' for index in range(1, 286))
        trial, repeated = fixture.read_ledger(self.folder / 'trial.txt', fields)
        self.assertFalse(repeated)
        compared = parity.compare_values(records, trial, fields)
        self.assertTrue(compared.exact, compared.summary() + str(compared.first))
        self.assertEqual(compared.compared, len(records))
        print(f'{compared.compared} numeric trial columns matched. All other positions absent.')
        return actual


class RecordInCalc(market.MarketInLibreOffice):
    """Check real record mode without replacing any harness code or supplying annual returns."""

    def request(self, plan, start: int, codes: tuple[int, ...]) -> None:
        """Export one household and a contiguous block in execution order."""
        import engine_fixture as fixture
        import engine_year_opening as opening
        from parity_fields import RECORD_FIELDS, fields_digest

        base = opening.run_household('tx-joint', plan)
        opening.write_supplied(self.folder, replace(base, name='record'), (None,))
        (self.folder / 'returns.txt').unlink()
        fixture.write_manifest(self.folder, fixture.Manifest('record', fields_digest(RECORD_FIELDS),
                                                            {'paths': len(codes), 'start': start}))
        (self.folder / 'codes.txt').write_text(''.join(f'{code}\n' for code in codes), encoding='ascii')

    def test_two_pairs_then_all_stresses(self) -> None:
        """Block two starts on the second fixed path. Compare every slot including blanks."""
        import engine_fixture as fixture
        from risk_engine import market_batch as bootstrap
        from openpyxl.utils.cell import get_column_letter
        from parity_fields import TRIAL_FIELDS
        from risk_engine.facts import plan_facts
        from risk_engine.native_annual import NativeAnnualModel
        from test_written_rows import AUDIT

        raw = trial_inputs()[0]
        plan = export.run_inputs(raw, pairs=2, seed=137, vary=True)
        risk = plan.risk
        settings = bootstrap.RunSettings(2, risk.seed, risk.volatility, True, risk.inflation_sd,
                                         risk.persistence, risk.inflation_lower, risk.inflation_upper)
        calendar = NativeAnnualModel.from_facts(plan, plan_facts(plan))
        table = bootstrap.build_captures(calendar, settings, 72, 'market', 12345, progress=None)[bootstrap.trial.SHEET]
        storage = export.run_codes(2)
        order = (1, 1001, 2, 1002, *storage[4:])
        self.assertEqual(len(set(order)), 37)
        for start, codes in ((1, order[:2]), (3, order[2:])):
            self.request(plan, start, codes)
            lengths, audit, trial = scenario_audit(plan, codes, pairs=2)
            self.assertEqual(len(audit), sum(lengths) * 40)
            expected = {}
            for h, code in enumerate(codes, 1):
                row = bootstrap.trial.FIRST + storage.index(code)
                for j in range(1, 286):
                    value = table.get(f'{get_column_letter(j)}{row}')
                    if j not in (2, 28) and value is not None:
                        expected[h, 0, 0, j] = float(value)
            self.assertTrue(parity.compare_values(expected, trial, TRIAL_FIELDS).exact)
            self.ran(limit=600)
            self.assertEqual((self.folder / 'answered.txt').read_text().strip(), str(len(codes)))
            for file, fields, wanted in [('trial.txt', TRIAL_FIELDS, expected), ('path_audit.txt', AUDIT, audit)]:
                actual, repeated = fixture.read_ledger(self.folder / file, fields)
                self.assertFalse(repeated)
                if file == 'trial.txt':
                    seen = tuple(value for (_, _, _, j), value in actual.items() if j == 1)
                    self.assertEqual(seen, codes)
                report = parity.compare_values(wanted, actual, fields)
                self.assertTrue(report.exact, report.summary() + str(report.first))
                self.assertEqual(report.compared, len(wanted))
                print(f'{file} block at {start}: {report.compared} values matched on {len(codes)} paths.')

    def test_refuse_malformed_block_and_clear_old_answers(self) -> None:
        """Reject reordered, truncated and malformed blocks before any output. Then recover."""
        plan = export.run_inputs(trial_inputs()[0], pairs=2, seed=137, vary=False)
        self.request(plan, 1, (1, 1001))
        manifest = self.folder / 'manifest.txt'
        good = manifest.read_text()
        for codes, text, reason in [
            ('1\n2\n', good, 'Wrong path order.'),
            ('1\n1\n', good, 'Wrong path order.'),
            ('1\n1001.2\n', good, 'Not a plain whole number: 1001.2'),
            ('1\n', good, 'Wrong path count.'),
            ('1\n1001\n2\n', good, 'Wrong path count.'),
            ('1\n1001\n', good + 'count_paths 2\n', 'Wrong record manifest size.'),
            ('1\n1001\n', good + 'mode record\n', 'Duplicate mode.'),
            ('1\n1001\n', good.replace('fields_digest ', 'fields_digest bad'), 'Wrong record digest.'),
            ('1\n1001\n', good.replace('count_start 1', 'count_start 0'), 'Invalid record block.'),
        ]:
            with self.subTest(codes=codes, manifest=text):
                manifest.write_text(text)
                (self.folder / 'codes.txt').write_text(codes)
                for name in ('answered.txt', 'trial.txt', 'path_audit.txt'):
                    (self.folder / name).write_text('old')
                self.refused(reason)
        self.request(plan, 1, (1, 1001))
        self.ran(limit=180)
        self.assertFalse((self.folder / 'error.txt').exists())
        self.assertEqual((self.folder / 'answered.txt').read_text().strip(), '2')

    def test_full_and_last_year_at_the_age_limit(self) -> None:
        """A full 125 years uses the last column. Reusing the folder must leave no old tail."""
        import engine_fixture as fixture
        from parity_fields import TRIAL_FIELDS
        from test_written_rows import AUDIT

        raw = trial_inputs()[0]
        for age in (0, 124):
            plan = fixture.changed_plan(raw, 'tx-joint', {
                8: age, 9: max(0, age - 1), 10: max(61, age), 53: 125, 54: 125, **zero_return_rows(joint=True, opening=2026),
            })
            plan = export.run_inputs(plan, pairs=1, seed=137, vary=False)
            codes = (1, 1001)
            self.request(plan, 1, codes)
            lengths, audit, trial = scenario_audit(plan, codes)
            n = 125 - age
            self.assertEqual(lengths, [n, n])
            self.ran(limit=300)
            for file, fields, wanted in [('trial.txt', TRIAL_FIELDS, trial), ('path_audit.txt', AUDIT, audit)]:
                actual, repeated = fixture.read_ledger(self.folder / file, fields)
                self.assertFalse(repeated)
                report = parity.compare_values(wanted, actual, fields)
                self.assertTrue(report.exact, report.summary() + str(report.first))
                if file == 'trial.txt':
                    for leg in (1, 2):
                        self.assertEqual(max(j for h, _, _, j in actual if h == leg), 160 + n)
                        self.assertEqual(actual[leg, 0, 0, 33], 125)
                        self.assertIn((leg, 0, 0, 34 + n), actual)
                else:
                    self.assertEqual(len(actual), 80 * n)
                print(f'{file} age {age} to 125: {report.compared} values matched.')

    def refused(self, reason: str) -> None:
        """A host error or timeout cannot stand in for the expected refusal."""
        outcome = parity.run_macro(self.profile, market.ENTRY, {parity.FOLDER_VARIABLE: str(self.folder)},
                                   done=self.folder / 'done.txt', limit=90, started=self.folder / 'started.txt')
        self.assertEqual(outcome.status, 'failed', outcome)
        self.assertIn(reason, outcome.detail)
        for name in ('answered.txt', 'trial.txt', 'path_audit.txt'):
            self.assertFalse((self.folder / name).exists(), name)

    def test_fixed_block_requires_valid_guardrail(self) -> None:
        """The batch constructs its guardrail before the first fixed draw."""
        from risk_engine.paths import Guardrail

        plan = export.run_inputs(trial_inputs()[0], pairs=1, seed=137, vary=False, guardrail=(.5, 1.01, .25))
        with self.assertRaises(ValueError) as caught:
            Guardrail(*plan.risk.guardrail)
        self.request(plan, 1, (1,))
        self.refused(str(caught.exception))

    def test_abort_after_writing_the_first_path(self) -> None:
        """Instrument the harness to stop at the second trial, then replay the exact same inputs."""
        plan = export.run_inputs(trial_inputs()[0], pairs=2, seed=137, vary=True)
        self.request(plan, 2, (1001, 2))
        sources = parity.loader_sources()
        line = '            ended = EngineKernel_Scenario(code, vec,'
        self.assertEqual(sources['ParityMarket'].count(line), 1)
        sources['ParityMarket'] = sources['ParityMarket'].replace(
            line, '        If h = 2 Then Refuse "Forced stop."\n' + line)
        try:
            parity.install_profile(self.profile, sources)
            self.refused('Forced stop. (path 3)')
        finally:
            parity.install_profile(self.profile, parity.loader_sources())
        self.ran(limit=180)
        self.assertEqual((self.folder / 'answered.txt').read_text().strip(), '2')

    def test_other_mode_preserves_record_files(self) -> None:
        """Other generators must leave the household comparison files alone."""
        export.write_word_trials(self.folder, [(137, 1, 2)])
        for name in ('trial.txt', 'path_audit.txt'):
            (self.folder / name).write_text('prior')
        self.ran(limit=90)
        for name in ('trial.txt', 'path_audit.txt'):
            self.assertEqual((self.folder / name).read_text(), 'prior')

    def test_pair_reuse_and_full_recalculation_agree(self) -> None:
        """One pair never cuts and the other must post seven cuts, on exactly the same settings."""
        import engine_fixture as fixture
        from parity_fields import TRIAL_FIELDS
        from test_written_rows import AUDIT

        plan = export.run_inputs(trial_inputs()[0], pairs=2, seed=137, vary=True, guardrail=(1., .25, .5))
        codes = (1, 1001, 2, 1002)
        self.request(plan, 1, codes)
        lengths, audits, trials = scenario_audit(plan, codes, pairs=2)
        self.assertEqual([trials[h, 0, 0, 9] for h in (2, 4)], [0., 7.])
        self.assertEqual(lengths, [12] * 4)
        for reuse in (True, False):
            with self.subTest(reuse=reuse):
                sources = parity.loader_sources()
                self.assertIn('Public Function EngineKernel_Pair(', sources['EngineKernel'])
                self.install_counters(sources, reuse)
                try:
                    self.ran(limit=240)
                    for file, fields, wanted in [('trial.txt', TRIAL_FIELDS, trials), ('path_audit.txt', AUDIT, audits)]:
                        actual, repeated = fixture.read_ledger(self.folder / file, fields)
                        self.assertFalse(repeated)
                        result = parity.compare_values(wanted, actual, fields)
                        self.assertTrue(result.exact, result.summary() + str(result.first))
                        self.assertEqual(result.compared, len(wanted))
                    counts = (self.folder / 'counters.txt').read_text().splitlines()
                    self.assertEqual(counts, ['2', '2', '3' if reuse else '4'])
                    print(f'Pair reuse {reuse}: {counts} draws, price builds, market posts. '
                          f'{len(trials)} trial values and {len(audits)} annual fields matched.')
                finally:
                    parity.install_profile(self.profile, parity.loader_sources())

    def install_counters(self, sources: dict[str, str], reuse: bool) -> None:
        """Measure calls in an isolated harness. Always reinstall the original modules on exit."""
        def insert(module: str, mark: str, replacement: str) -> None:
            self.assertEqual(sources[module].count(mark), 1, mark)
            sources[module] = sources[module].replace(mark, replacement)

        insert('EngineKernel', 'Option Explicit', '''Option Explicit
Public ProbeDraws As Long
Public ProbePricing As Long
Public ProbeMarket As Long''')
        for module, name, mark in [
            ('EnginePaths', 'ProbeDraws', '        MarketPath code\n'),
            ('EngineKernel', 'ProbePricing', '    EngineFacts_PricePath EnginePaths_EndAge(), prices'),
            ('EngineKernel', 'ProbeMarket', '    EngineKernel_Market = ProjectRows('),
        ]:
            insert(module, mark, f'    {name} = {name} + 1\n' + mark)
        if not reuse:
            insert('ParityMarket', 'Const ALLOW_REUSE As Boolean = True', 'Const ALLOW_REUSE As Boolean = False')
        mark = '    Close #fAudit'
        insert('ParityMarket', mark, mark + '''
    fAudit = FreeFile
    Open folderName & "/counters.txt" For Output As #fAudit
    Print #fAudit, CStr(ProbeDraws)
    Print #fAudit, CStr(ProbePricing)
    Print #fAudit, CStr(ProbeMarket)
    Close #fAudit''')
        parity.install_profile(self.profile, sources)

    def test_pair_failure_clears_both_records_and_replays(self) -> None:
        """A stop midway through the flexible leg must identify its path and leave neither leg published."""
        plan = export.run_inputs(trial_inputs()[0], pairs=2, seed=137, vary=True, guardrail=(1., .25, .5))
        self.request(plan, 3, (2, 1002))
        sources = parity.loader_sources()
        mark = '                reduction = MarketReduction(k, planned(k), trigger, cutRate, flexibleShare)'
        self.assertEqual(sources['EngineKernel'].count(mark), 1)
        sources['EngineKernel'] = sources['EngineKernel'].replace(
            mark, mark + '\n                If k = 6 Then Err.Raise ENGINE_ERROR, "Probe", "Forced year six."')
        try:
            parity.install_profile(self.profile, sources)
            self.refused('Forced year six. (path 4)')
        finally:
            parity.install_profile(self.profile, parity.loader_sources())
        self.ran(limit=180)
        self.assertEqual((self.folder / 'answered.txt').read_text().strip(), '2')

    def test_split_random_pair_preserves_every_bit(self) -> None:
        """A pair split across two blocks runs as two ordinary scenarios with different ordinals."""
        import engine_fixture as fixture
        from parity_fields import TRIAL_FIELDS
        from test_written_rows import AUDIT

        plan = export.run_inputs(trial_inputs()[0], pairs=2, seed=137, vary=True, guardrail=(1., .25, .5))
        for start, code in ((4, 1002), (3, 2)):
            self.request(plan, start, (code,))
            self.ran(limit=180)
            _, audit, trial = scenario_audit(plan, (code,), pairs=2)
            for file, fields, wanted in [('trial.txt', TRIAL_FIELDS, trial), ('path_audit.txt', AUDIT, audit)]:
                actual, repeated = fixture.read_ledger(self.folder / file, fields)
                self.assertFalse(repeated)
                result = parity.compare_values(wanted, actual, fields)
                self.assertTrue(result.exact, result.summary() + str(result.first))

    def test_zero_cut_and_zero_share_keep_the_sign_of_zero(self) -> None:
        """The second pair crosses its trigger. A zero multiplier can still change the audit sign."""
        import engine_fixture as fixture
        from parity_fields import TRIAL_FIELDS
        from test_written_rows import AUDIT

        raw = trial_inputs()[0]
        for guard in ((1., -0., .5), (1., .25, -0.)):
            with self.subTest(guard=guard):
                plan = export.run_inputs(raw, pairs=2, seed=137, vary=True, guardrail=guard)
                self.request(plan, 3, (2, 1002))
                _, audits, trials = scenario_audit(plan, (2, 1002), pairs=2)
                self.assertIn((-0.).hex(), [value.hex() for (h, _, _, j), value in audits.items() if h == 2 and j == 34])
                self.ran(limit=180)
                for file, fields, wanted in [('trial.txt', TRIAL_FIELDS, trials), ('path_audit.txt', AUDIT, audits)]:
                    actual, repeated = fixture.read_ledger(self.folder / file, fields)
                    self.assertFalse(repeated)
                    report = parity.compare_values(wanted, actual, fields)
                    self.assertTrue(report.exact, report.summary() + str(report.first))

    def test_second_leg_review_survives_reset(self) -> None:
        """Keep the unposted year and review details even after discarding both trial arrays."""
        import review_seam

        plan = export.run_inputs(trial_inputs()[0], pairs=2, seed=137, vary=True, guardrail=(1., .25, .5))
        self.request(plan, 3, (2, 1002))
        clean = parity.loader_sources()
        sources = review_seam.host_sources(clean, {})
        mark = '        ended = EngineKernel_Market(years, rates, True, planned, trigger, cutRate, flexibleShare, 0)'
        self.assertEqual(sources['EngineKernel'].count(mark), 1)
        sources['EngineKernel'] = sources['EngineKernel'].replace(
            mark, '        EngineWalk_TestReview 2029, 2, 13, True, 7\n' + mark)
        try:
            parity.install_profile(self.profile, sources)
            self.refused('Review code 1002 year 2029 rule 2 piece 13 conversion 1 detail 7 (path 4)')
        finally:
            parity.install_profile(self.profile, clean)
        self.ran(limit=180)
        self.assertEqual((self.folder / 'answered.txt').read_text().strip(), '2')
