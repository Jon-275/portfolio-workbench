"""Run the three ranked paths on a disposable profile, without a workbook or stored prices."""
from __future__ import annotations

import engine_fixture as fixture
import engine_market_export as export
import engine_parity as parity
from risk_engine import market_batch as bootstrap
from openpyxl.utils.cell import get_column_letter
from parity_fields import TRIAL_FIELDS
from risk_engine.facts import plan_facts
from risk_engine.native_annual import NativeAnnualModel
from shared_state_baseline import zero_return_rows
from test_market_path_run import RecordInCalc, trial_inputs
from test_written_rows import AUDIT


def cases():
    raw, base, _ = trial_inputs()
    bills = {base.opened[1].calendar_year: 5_000_000., base.opened[3].calendar_year: 6_000_000.}
    yield export.run_inputs(fixture.changed_plan(raw, base.name, {}, one_offs=bills), pairs=5, seed=137, vary=True)
    for age in (-0.0, 124):
        plan = fixture.changed_plan(raw, base.name, {
            8: age, 9: max(0, age - 1), 10: max(61, age), 53: 125, 54: 125, **zero_return_rows(joint=True, opening=2026),
        })
        yield export.run_inputs(plan, pairs=1, seed=137, vary=False)


def expected(plan):
    risk = plan.risk
    count = risk.pairs
    settings = bootstrap.RunSettings(count, risk.seed, risk.volatility, risk.vary_inflation, risk.inflation_sd,
                                     risk.persistence, risk.inflation_lower, risk.inflation_upper)
    calendar = NativeAnnualModel.from_facts(plan, plan_facts(plan))
    table = bootstrap.build_captures(calendar, settings, int(plan.values[53]), 'market', 12345, progress=None)
    records, audits = {}, {}
    for h in range(1, count + 1):
        for j in range(1, 286):
            value = table[bootstrap.trial.SHEET].get(f'{get_column_letter(j)}{bootstrap.trial.FIRST + h - 1}')
            if j not in (2, 28) and value is not None:
                records[h, 0, 0, j] = float(value)
    paths = table[bootstrap.funding_paths.DATA_SHEET]
    n = int(plan.values[53] - plan.values[8])
    for rank in (1, 2, 3):
        row = bootstrap.funding_paths.FIRST_ROW + rank - 1
        code = int(paths[f'A{row}'])
        for k in range(n + 1):
            for j in range(1, 39):
                audits[rank, code, k, j] = float(paths[f'{get_column_letter(3 + k * 38 + j)}{row}'])
    return records, audits


def instrument_records(source: str, call: str) -> str:
    """Divert the single-record loader after settings, leaving the full export intact."""
    signature = ('Private Function RunRecords(ByVal folderName As String, ByVal expected As Long, '
                 'ByVal first As Long) As Long\n')
    if source.count(signature) != 1 or call not in ('ProbeFailures(vec)', 'ProbeReruns(folderName, vec)'):
        raise ValueError('Unexpected ranked probe or RunRecords signature')
    prefix, _, rest = source.partition(signature)
    body, end, suffix = rest.partition('\nEnd Function')
    settings = '    EngineMarket_Settings vec'
    setup = '    EnginePaths_Setup vec, UBound(vec)'
    steps = ('    mKind = "path"', '    ParityFunding_LoadRecord folderName', settings, setup)
    hook = '\n'.join(steps) + '\n'
    if (not end or hook not in body or any(body.count(step) != 1 for step in steps)
            or 'RunRecords = Probe' in body or '\nPrivate Function ' in body):
        raise ValueError('Ambiguous RunRecords setup')
    replacement = hook.replace(setup, f'    RunRecords = {call}\n    Exit Function\n' + setup)
    return prefix + signature + body.replace(hook, replacement) + end + suffix


def run(case):
    sources = parity.loader_sources()
    case.assertIn('Public Function EngineKernel_RankedAudit(', sources['EngineKernel'])
    sources['ParityMarket'] = instrument_records(sources['ParityMarket'], 'ProbeReruns(folderName, vec)') + PROBE
    scenario = '    PrepareScenario code, settings, False, planned, rates, baselineEnd, activePeriod'
    case.assertEqual(sources['EngineKernel'].count(scenario), 1)
    sources['EngineKernel'] = sources['EngineKernel'].replace(
        'Private mScenario As Long', 'Public ProbeRuns As Long\nPrivate mScenario As Long').replace(
            scenario, '    ProbeRuns = ProbeRuns + 1\n' + scenario)
    parity.install_profile(case.profile, sources)
    for plan in cases():
        records, audits = expected(plan)
        count = plan.risk.pairs
        if count > 1:
            case.assertTrue(all(records[h, 0, 0, 4] == 0 for h in range(1, count + 1)))
        RecordInCalc.request(case, plan, 1, (1,))
        case.ran(limit=600)
        case.assertEqual((case.folder / 'answered.txt').read_text().strip(), '1')
        for file, fields, wanted in [('trial.txt', TRIAL_FIELDS, records), ('path_audit.txt', AUDIT, audits)]:
            actual, repeated = fixture.read_ledger(case.folder / file, fields)
            case.assertFalse(repeated)
            report = parity.compare_values(wanted, actual, fields)
            case.assertTrue(report.exact, report.summary() + str(report.first))
            case.assertEqual(report.compared, len(wanted))
            print(f'{file} {count} fixed, {int(plan.values[53]-plan.values[8])} years, {report.compared} values matched.')


PROBE = """
Private Function ProbeReruns(ByVal folderName As String, ByRef vec() As Double) As Long
    Dim n As Long
    Dim h As Long
    Dim k As Long
    Dim j As Long
    Dim f As Integer
    Dim ended As Long
    Dim firstCode As Long
    Dim decisions() As Long
    Dim originals() As Double
    Dim flags() As Boolean
    Dim fields() As Double
    Dim present() As Boolean
    Dim results() As Double
    Dim whyCode As Long
    Dim badYear As Long
    Dim review() As Double
    Dim trigger As Double
    Dim cutRate As Double
    Dim share As Double
    trigger = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_GUARDRAIL_1, 1)
    cutRate = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_GUARDRAIL_2, 1)
    share = EngineInputs_Number(BLOCK_MARKET, MARKET_ROW_GUARDRAIL_3, 1)
    If vec(PS_OPENING) = 0 Then
        If ParityCodec_Encode(vec(PS_OPENING)) <> "1 0 0 0" Then Refuse "Expected negative zero on input."
    End If
    n = CLng(vec(PS_PAIRS))
    ReDim originals(1 To n, 1 To 285)
    ReDim flags(1 To n, 1 To 285)
    f = FreeFile
    Open folderName & "/trial.txt" For Output As #f
    For h = 1 To n
        If EngineKernel_Scenario(h, vec, trigger, cutRate, share) <> 0 Then Refuse "Original trial failed."
        EngineKernel_Trial fields, present
        For j = 1 To 285
            originals(h, j) = fields(j)
            flags(h, j) = present(j)
            If present(j) Then Print #f, ParityCodec_LedgerLine(h, 0, 0, j, fields(j))
        Next j
    Next h
    Close #f
    EngineKernel_Rank originals, flags, n, decisions
    If n > 1 Then
        If EngineKernel_Scenario(2207, vec, trigger, cutRate, share) <> 0 Then Refuse "Stress did not finish."
    End If
    ProbeRuns = 0
    f = FreeFile
    Open folderName & "/path_audit.txt" For Output As #f
    For h = 1 To 3
        firstCode = decisions(h)
        For j = 1 To 285
            fields(j) = originals(firstCode, j)
            present(j) = flags(firstCode, j)
        Next j
        ended = EngineKernel_RankedAudit(firstCode, vec, trigger, cutRate, share, fields, present, results, badYear, whyCode, review)
        If ended <> 0 Or badYear <> 0 Or whyCode <> 0 Or ProbeRuns <> h Then Refuse "Expected one fresh audit."
        If LBound(results, 1) <> 0 Or UBound(results, 1) <> vec(PS_LAST) - vec(PS_OPENING) Then Refuse "Wrong years."
        If LBound(results, 2) <> 1 Or UBound(results, 2) <> 38 Then Refuse "Wrong width."
        For j = 1 To 285
            If fields(j) <> originals(firstCode, j) Or present(j) <> flags(firstCode, j) Then Refuse "Record changed."
        Next j
        For k = 0 To UBound(results, 1)
            For j = 1 To 38
                Print #f, ParityCodec_LedgerLine(h, firstCode, k, j, results(k, j))
            Next j
        Next k
    Next h
    Close #f
    ProbeReruns = 1
End Function
"""


def failures(case):
    """Force faults only inside disposable modules. Each case reuses the preceding result buffer."""
    import review_seam

    sources = review_seam.host_sources(parity.loader_sources(), {})

    def patch(module, anchor, code):
        case.assertEqual(sources[module].count(anchor), 1)
        sources[module] = sources[module].replace(anchor, code)

    sources['ParityMarket'] = instrument_records(sources['ParityMarket'], 'ProbeFailures(vec)') + NEGATIVE
    patch('EngineKernel', 'Private mScenario As Long', 'Public ProbeCase As Long\nPrivate mScenario As Long')
    arm = '    If mTestReviewYear > 0 And Not mTable Then'
    patch('EngineWalk', arm, """    If ProbeCase = 8 And Not mTable Then
        If EngineYear_TestCalendar() = 2029 Then
            EndWithCode WALK_END_REFUSED, WALK_REFUSED_NOT_PORTED
            EngineWalk_Walk = mEnd
            Exit Function
        End If
    End If
""" + arm)
    select = '        ended = EngineYear_Select()'
    patch('EngineKernel', select, '        If k = 3 And ProbeCase = 9 Then Err.Raise 6, "Probe", "Late fault."\n' + select)
    anchor = '        If Abs(grid(r, FLOW_AT + CASH_FLOW_CASH_RESIDUAL)) > cent Or Abs(grid(r, FLOW_AT + _'
    patch('EngineLedger', anchor, """        If k = 3 And ProbeCase >= 10 And ProbeCase <= 17 Then
            ProbeResidual cent, grid, r
        End If
""" + anchor)
    sources['EngineLedger'] += """
Private Sub ProbeResidual(ByVal cent As Double, ByRef grid() As Double, ByVal r As Long)
    Dim amount As Double
    Dim fieldAt As Long
    fieldAt = FLOW_AT + CASH_FLOW_CASH_RESIDUAL
    If ProbeCase >= 14 Then fieldAt = FLOW_AT + CASH_FLOW_SPENDING_OBLIGATION_RECONCILIATION
    amount = cent
    If ProbeCase Mod 4 < 2 Then amount = amount + EngineMath_Ulp(1) / 128
    If ProbeCase Mod 2 = 1 Then amount = -amount
    grid(r, fieldAt) = amount
End Sub
"""
    parity.install_profile(case.profile, sources)
    raw = trial_inputs()[0]
    plan = fixture.changed_plan(raw, 'tx-joint', {53: 64, 54: 64})
    RecordInCalc.request(case, export.run_inputs(plan, pairs=1, seed=137, vary=True), 1, (1,))
    case.ran(limit=450)
    case.assertEqual((case.folder / 'answered.txt').read_text().strip(), '1')


NEGATIVE = """
Private Function ProbeFailures(ByRef vec() As Double) As Long
    Dim fields() As Double
    Dim present() As Boolean
    Dim results() As Double
    Dim h As Long
    If EngineKernel_Scenario(1, vec, 1, 0, 0) <> 0 Then Refuse "No reference trial."
    EngineKernel_Trial fields, present
    For h = 0 To 21
        ProbeCase = h
        ProbeOne vec, fields, present, results
    Next h
    ProbeFailures = 1
End Function

Private Sub ProbeOne(ByRef vec() As Double, ByRef fields() As Double, ByRef present() As Boolean, ByRef results() As Double)
    Dim review() As Double
    Dim badYear As Long
    Dim whyCode As Long
    Dim ended As Long
    Dim code As Long
    Dim failure As Long
    Dim reason As String
    Dim want As String
    Dim j As Long
    Dim snapshot() As Double
    Dim flags() As Boolean
    Dim old As Double
    Dim stale As Boolean
    Dim readFault As Long
    Dim controlValue As Double
    Dim labelText As String
    labelText = " in case " & CStr(ProbeCase)
    ReDim snapshot(1 To 285)
    ReDim flags(1 To 285)
    For j = 1 To 285
        snapshot(j) = fields(j)
        flags(j) = present(j)
    Next j
    code = 1
    badYear = 11
    whyCode = 12
    ReDim review(1 To 1)
    review(1) = 13
    ReDim results(0 To 4, 1 To 38)
    results(0, 1) = 77
    Select Case ProbeCase
        Case 1, 2
            code = 2
            If ProbeCase = 2 Then code = 1001
            want = "Rank outside the fixed population."
        Case 3
            flags(36) = False
            want = "The ranked record changed."
        Case 4
            flags(285) = True
            want = "The ranked record changed."
        Case 5
            snapshot(162) = snapshot(162) + 1
            want = "The ranked closing changed."
        Case 6
            snapshot(160) = snapshot(160) + 1
            want = "The ranked opening changed."
        Case 7
            EngineWalk_TestReview 2029, 2, 13, True, 7
        Case 18
            snapshot(36) = snapshot(36) + 1
            want = "The ranked record changed."
        Case 19
            snapshot(6) = snapshot(6) + 1
            want = "The ranked record changed."
        Case 20
            controlValue = -1
            want = "Guardrail trigger, cut and flexible share must be between 0 and 1"
        Case 9
            want = "Late fault."
        Case 12, 13, 16, 17
            want = "Unreconciled ranked funding year."
    End Select
    On Error GoTo Caught
    ended = EngineKernel_RankedAudit(code, vec, 1, controlValue, 0, snapshot, flags, results, badYear, whyCode, review)
    GoTo VerifyResult
Caught:
    failure = Err.Number
    reason = Err.Description
    Resume VerifyResult
VerifyResult:
    On Error GoTo 0
    If EngineFacts_Ready() Then Refuse "Facts remained ready" & labelText
    If want <> "" Then
        If reason <> want Then Refuse "Expected " & want & labelText & " Got " & reason
        If ProbeCase = 9 Then
            If failure <> 6 Then Refuse "Lost fault number" & labelText
        ElseIf failure <> ENGINE_ERROR Then
            Refuse "Wrong error" & labelText
        End If
    ElseIf failure <> 0 Then
        Refuse reason & labelText
    ElseIf ProbeCase = 7 Then
        If ended <> 1 Or whyCode <> 2 Or review(FUNDING_DETAIL_REVIEW_PIECE) <> 13 Or _
            review(FUNDING_DETAIL_CONVERSION_PASS) <> 1 Or review(FUNDING_DETAIL_REVIEW_DETAIL) <> 7 Then Refuse "Review lost."
    ElseIf ProbeCase = 8 Then
        If ended <> 2 Or whyCode <> 17 Then Refuse "Refusal lost."
    Else
        If ended <> 0 Or badYear <> 0 Or whyCode <> 0 Then Refuse "Could not replay" & labelText
        If results(0, 1) <> 2026 Or results(4, 28) <> fields(8) Then Refuse "Wrong replay" & labelText
    End If
    If ProbeCase <> 7 Then
        On Error Resume Next
        Err.Clear
        old = review(1)
        readFault = Err.Number
        On Error GoTo 0
        If readFault <> 0 And readFault <> 9 Then Refuse "Unexpected review error " & CStr(readFault) & labelText
        If old <> 0 Then Refuse "Stale review" & labelText
    End If
    If ProbeCase <> 7 And ProbeCase <> 8 And whyCode <> 0 Then Refuse "Stale reason" & labelText
    If ended = 0 And failure = 0 Then Exit Sub
    Select Case ProbeCase
        Case 5
            If badYear <> 2028 Then Refuse "Wrong closing year."
        Case 6
            If badYear <> 2026 Then Refuse "Wrong opening year."
        Case 7 To 9, 12, 13, 16, 17
            If badYear <> 2029 Then Refuse "Wrong fault year " & CStr(badYear) & labelText
        Case Else
            If badYear <> 0 Then Refuse "Stale year" & labelText
    End Select
    On Error Resume Next
    Err.Clear
    stale = results(0, 1) <> 0
    readFault = Err.Number
    On Error GoTo 0
    If readFault <> 0 And readFault <> 9 Then Refuse "Unexpected result error " & CStr(readFault) & labelText
    If stale Then Refuse "Stale audit" & labelText
End Sub
"""
