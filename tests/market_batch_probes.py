"""Compare the in-memory batch against independently constructed release captures."""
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


def install(case, sources, probe):
    hook = '    ParityFunding_LoadRecord folderName'
    case.assertEqual(sources['ParityMarket'].count(hook), 1)
    sources['ParityMarket'] = sources['ParityMarket'].replace(
        hook, hook + '\n    RunRecords = ProbeBatch(folderName)\n    Exit Function') + COMMON + probe
    parity.install_profile(case.profile, sources)


def captures(plan, context, stamp, *, tape=None):
    """Return all typed cells from the independent Python release route."""
    risk = plan.risk
    settings = bootstrap.RunSettings(risk.pairs, risk.seed, risk.volatility, risk.vary_inflation, risk.inflation_sd,
                                     risk.persistence, risk.inflation_lower, risk.inflation_upper)
    calendar = NativeAnnualModel.from_facts(plan, plan_facts(plan))
    return bootstrap.build_captures(calendar, settings, int(plan.values[53]), context, stamp, progress=None, tape=tape)


def expected(plan, *, tape=None):
    table = captures(plan, 'market', 12345, tape=tape)
    trials, audits = {}, {}
    rows = table[bootstrap.trial.SHEET]
    for h, code in enumerate(export.run_codes(plan.risk.pairs), 1):
        row = bootstrap.trial.FIRST + h - 1
        assert rows[f'A{row}'] == code
        for j in range(1, 286):
            value = rows.get(f'{get_column_letter(j)}{row}')
            if j not in (2, 28) and value is not None:
                trials[h, 0, 0, j] = float(value)
    rows = table[bootstrap.funding_paths.DATA_SHEET]
    for h in range(1, 4):
        row = bootstrap.funding_paths.FIRST_ROW + h - 1
        code = int(rows[f'A{row}'])
        for k in range(int(plan.values[53] - plan.values[8]) + 1):
            for j in range(1, 39):
                audits[h, code, k, j] = float(rows[f'{get_column_letter(3 + k * 38 + j)}{row}'])
    return trials, audits


def run(case):
    install(case, parity.loader_sources(), COMPLETE)
    raw, base, _ = trial_inputs()
    for count, end, vary in [(1, 64, False), (5, 72, True), (1, 125, False)]:
        changes = {53: end, 54: min(66, end)}
        if end == 125:
            changes.update({8: 124, 9: 123, 10: 124, 54: 125, **zero_return_rows(joint=True, opening=2026)})
        bills = {base.opened[2].calendar_year: 5_000_000.} if vary else {}
        plan = export.run_inputs(fixture.changed_plan(raw, base.name, changes, one_offs=bills),
                                 pairs=count, seed=137, vary=vary, guardrail=(1., .25, .5))
        RecordInCalc.request(case, plan, 1, (1,))
        trials, audits = expected(plan)
        case.ran(limit=600)
        case.assertEqual((case.folder / 'answered.txt').read_text().strip(), '1')
        compare(case, count, trials, audits)


def compare(case, count, trials, audits):
    """Require one copy of every trial and audit field, with identical presence and value."""
    for name, fields, wanted in [('trial.txt', TRIAL_FIELDS, trials), ('path_audit.txt', AUDIT, audits)]:
        actual, repeated = fixture.read_ledger(case.folder / name, fields)
        case.assertFalse(repeated)
        report = parity.compare_values(wanted, actual, fields)
        case.assertTrue(report.exact, report.summary() + str(report.first))
        case.assertEqual(report.compared, len(wanted))
        print(f'{count} pairs, 33 stresses, {name} matched all {report.compared} values.')


COMMON = """
Private Sub ShortConstants()
    Dim values(1 To 1) As Double
    Dim caught As Long
    On Error GoTo Rejected
    EngineYear_SetConstants values, 1
    On Error GoTo 0
    Refuse "Accepted incomplete constants."
Rejected:
    caught = Err.Number
    On Error GoTo 0
    If caught <> 20733 Then Refuse "Unexpected constants failure."
End Sub

Private Sub CheckLocked(ByVal testAudit As Boolean)
    Dim fields() As Double
    Dim present() As Boolean
    Dim results() As Double
    Dim code As Long
    Dim caught As Long
    Dim stale As Boolean
    ReDim fields(1 To 285)
    ReDim present(1 To 285)
    ReDim results(0 To 1, 1 To 38)
    code = 123
    fields(1) = 123
    present(1) = True
    results(0, 1) = 123
    On Error GoTo Rejected
    If testAudit Then
        EngineMarket_Audit 1, code, results
    Else
        EngineMarket_Record 1, fields, present
    End If
    On Error GoTo 0
    Refuse "Unfinished batch readable."
Rejected:
    caught = Err.Number
    On Error GoTo 0
    If caught <> ENGINE_ERROR Then Refuse "Wrong read fault."
    On Error Resume Next
    If testAudit Then
        stale = code <> 0
        stale = stale Or results(0, 1) <> 0
    Else
        stale = fields(1) <> 0
        stale = stale Or present(1)
    End If
    On Error GoTo 0
    If stale Then Refuse "Stale reader."
End Sub
"""

COMPLETE = """
Private Function ProbeBatch(ByVal folderName As String) As Long
    Dim k As Long
    Dim j As Long
    Dim h As Long
    Dim f As Integer
    Dim code As Long
    Dim stage As Long
    Dim fields() As Double
    Dim present() As Boolean
    Dim results() As Double
    Dim report() As Long
    Dim note As String
    EngineMarket_Start 2033, False, True, ""
    CheckLocked False
    CheckLocked True
    Do While EngineMarket_Next() > 0
        stage = EngineMarket_Advance()
        h = h + 1
        If h > 2036 Then Refuse "Too many executions."
    Loop
    EngineMarket_Snapshot report, note
    If stage <> MB_COMPLETE Then Refuse "Stopped at " & CStr(report(MB_LAST)) & " " & note
    If h <> report(MB_TOTAL) + 3 Or report(MB_AUDITED) <> 3 Then Refuse "Missing audit."
    f = FreeFile
    Open folderName & "/trial.txt" For Output As #f
    For h = 1 To report(MB_TOTAL)
        EngineMarket_Record h, fields, present
        For j = 1 To 285
            If present(j) Then Print #f, ParityCodec_LedgerLine(h, 0, 0, j, fields(j))
        Next j
    Next h
    Close #f
    f = FreeFile
    Open folderName & "/path_audit.txt" For Output As #f
    For h = 1 To 3
        EngineMarket_Audit h, code, results
        For k = 0 To UBound(results, 1)
            For j = 1 To 38
                Print #f, ParityCodec_LedgerLine(h, code, k, j, results(k, j))
            Next j
        Next k
    Next h
    Close #f
    If UBound(results, 1) = 1 Then
        EngineMarket_Cancel
    ElseIf report(MB_PAIRS) = 1 Then
        EngineLegal_SetConstants EngineLegal_Constant(7)
    Else
        ShortConstants
    End If
    CheckLocked False
    CheckLocked True
    ProbeBatch = 1
End Function
"""


def fault_sources(case):
    """Inject faults only into the disposable profile used by the batch probes."""
    import review_seam

    sources = review_seam.host_sources(parity.loader_sources(), {})
    hook = '    If mTestReviewYear > 0 And Not mTable Then'
    case.assertEqual(sources['EngineWalk'].count(hook), 1)
    sources['EngineWalk'] = sources['EngineWalk'].replace(
        'Private mTestReviewYear As Long', 'Public ProbeStop As Long\nPrivate mTestReviewYear As Long').replace(
            hook, """    If ProbeStop = 1 And Not mTable Then
        If EngineYear_TestCalendar() = 2029 Then
            EndWithCode WALK_END_REFUSED, WALK_REFUSED_SIGNED_ZERO
            EngineWalk_Walk = mEnd
            Exit Function
        End If
    End If
""" + hook)
    # Flexible paths first price an independent baseline. Arm the refusal only after that succeeds.
    hook = '    PrepareScenario code, settings, False, planned, rates, baselineEnd, activePeriod'
    case.assertEqual(sources['EngineKernel'].count(hook), 1)
    sources['EngineKernel'] = sources['EngineKernel'].replace(
        hook, hook + '\n    If code = 1001 And ProbeStop = 3 Then ProbeStop = 1')
    hook = '        ended = EngineYear_Select()'
    case.assertEqual(sources['EngineKernel'].count(hook), 1)
    sources['EngineKernel'] = sources['EngineKernel'].replace(
        hook, '        If ProbeStop = 2 And k = 3 Then Err.Raise 6, "Probe", "Late fault."\n' + hook)
    return sources


def failures(case):
    """Exercise the real walk, then reset or abandon before a single output becomes available."""
    install(case, fault_sources(case), FAILURES)
    raw = trial_inputs()[0]
    plan = fixture.changed_plan(raw, 'tx-joint', {53: 64, 54: 64})
    RecordInCalc.request(case, export.run_inputs(plan, pairs=1, seed=137, vary=True), 1, (1,))
    case.ran(limit=250)
    case.assertEqual((case.folder / 'answered.txt').read_text().strip(), '1')


FAILURES = """
Private Sub TryAdvance()
    Dim stage As Long
    Dim caught As Long
    On Error GoTo Rejected
    stage = EngineMarket_Advance()
    On Error GoTo 0
    Refuse "Advanced a retired household."
Rejected:
    caught = Err.Number
    On Error GoTo 0
    If caught <> ENGINE_ERROR Then Refuse "Wrong failure after reload."
End Sub

Private Function ProbeBatch(ByVal folderName As String) As Long
    Dim report() As Long
    Dim note As String
    Dim stage As Long
    Dim j As Long
    For j = 1 To 11
        If j > 3 Then ParityFunding_LoadRecord folderName
        ProbeStop = 0
        EngineMarket_Start 35, False, True, ""
        If j = 1 Then EngineWalk_TestReview 2029, 2, 13, True, 7
        If j = 2 Then ProbeStop = 2
        stage = EngineMarket_Advance()
        If j = 1 Then
            If EngineMarket_Next() <> 1001 Then Refuse "Skipped the flexible path."
            CheckLocked False
            ProbeStop = 3
            stage = EngineMarket_Advance()
            EngineMarket_Snapshot report, note
            If stage <> MB_INCOMPLETE Or report(MB_FIRST_CODE) <> 1 Or report(MB_FIRST_YEAR) <> 2029 Then Refuse "Lost first review."
            If report(MB_RULE) <> 2 Or report(MB_PIECE) <> 13 Or report(MB_CONVERT) <> 1 Or report(MB_DETAIL) <> 7 Then Refuse "Wrong review."
            If report(MB_STOP_CODE) <> 1001 Or report(MB_STOP_YEAR) <> 2029 Or report(MB_REASON) <> 18 Then _
                Refuse "Lost refusal " & CStr(report(MB_STOP_CODE)) & " " & CStr(report(MB_STOP_YEAR)) & " " & CStr(report(MB_REASON)) & note
        ElseIf j = 10 Or j = 11 Then
            If j = 10 Then
                ProbeStop = 1
            Else
                EngineWalk_TestReview 2029, 2, 13, True, 7
            End If
            stage = EngineMarket_Advance()
            EngineMarket_Snapshot report, note
            If j = 10 Then
                If stage <> MB_FAILED Or report(MB_STOP_CODE) <> 1001 Or report(MB_STOP_YEAR) <> 2029 Or _
                    report(MB_REASON) <> 18 Or report(MB_STOP) <> MB_REFUSED Then Refuse "Baseline refusal missing."
            Else
                If report(MB_FIRST_CODE) <> 1001 Or report(MB_FIRST_YEAR) <> 2029 Or report(MB_DETAIL) <> 7 Then Refuse "Baseline review missing."
                EngineMarket_Cancel
            End If
        ElseIf j = 2 Then
            EngineMarket_Snapshot report, note
            If stage <> MB_FAILED Or report(MB_STOP_YEAR) <> 2029 Or report(MB_REASON) <> 6 Or note <> "Late fault." Then Refuse "Lost late fault."
        Else
            If stage <> MB_PATHS Or EngineMarket_Next() <> 1001 Then Refuse "Restart failed."
            Select Case j
                Case 3
                    EngineMarket_Cancel
                Case 4
                    EnginePlan_Reset
                Case 5
                    EngineStatePolicy_Select SP_NONE
                Case 6
                    EngineInputs_Clear
                Case 7
                    ParityFunding_LoadRecord folderName
                Case 8
                    EngineLegal_SetConstants EngineLegal_Constant(7)
                Case 9
                    ShortConstants
            End Select
            If EngineMarket_Next() <> 0 Then Refuse "Mixed households."
            TryAdvance
        End If
        CheckLocked False
        CheckLocked True
    Next j
    ProbeBatch = 1
End Function
"""
