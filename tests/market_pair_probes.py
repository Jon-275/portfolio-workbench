"""Count actual pricing, drawing and posting in an isolated market batch profile."""

from typing import Any

import engine_market_export as export
import engine_parity as parity
import market_batch_probes as batch


def plan() -> Any:
    """Pair one is reusable, pair two cuts seven times."""
    return export.run_inputs(batch.trial_inputs()[0], pairs=2, seed=137, vary=True, guardrail=(1., .25, .5))


def instrument(case: Any) -> dict[str, str]:
    """Count model calls and allow a wrong pending identity only in the test copy."""
    sources = batch.fault_sources(case)
    for module, name, mark in [
        ('EnginePaths', 'ProbeDraws', '        MarketPath code\n'),
        ('EngineKernel', 'ProbePricing', '    EngineFacts_PricePath EnginePaths_EndAge(), prices'),
        ('EngineKernel', 'ProbeMarket', '    EngineKernel_Market = ProjectRows('),
        ('EngineKernel', 'ProbePlans', '    EngineKernel_Planned = EngineKernel_Project('),
    ]:
        case.assertEqual(sources[module].count(mark), 1, mark)
        sources[module] = sources[module].replace(mark, f'    {name} = {name} + 1\n' + mark)
        sources['EngineMarket'] = sources['EngineMarket'].replace(
            'Option Explicit', f'Option Explicit\nPublic {name} As Long')
    case.assertIn('Private mPending As Long', sources['EngineMarket'])
    sources['EngineMarket'] += """
Public Sub Mismatch()
    mPending = 2
End Sub
"""
    return sources


def run(case: Any) -> None:
    """Check every logical step separately, including when the fixed result is copied."""
    household = plan()
    trials, audits = batch.expected(household)
    for reuse in (True, False):
        with case.subTest(reuse=reuse):
            try:
                probe = batch.COMPLETE.replace('    EngineMarket_Start 2033',
                                               f'    EngineMarket_Start 2033, True, {reuse}')
                probe = probe.replace('        h = h + 1', '''        h = h + 1
        If ProbePlans <> 1 Then Refuse "Baseline repeated."
        If h <= 4 Then
            If ProbeDraws <> (h + 1) \\ 2 Or ProbePricing <> ProbeDraws Then Refuse "Repriced a pair."
            If ProbeMarket <> h - Abs(CLng(SUBSTITUTE And h >= 2)) Then Refuse "Wrong market posting count."
        End If'''.replace('SUBSTITUTE', str(reuse)))
                probe = probe.replace('    EngineMarket_Snapshot report, note', f'''
    If ProbePricing <> 38 Or ProbeDraws <> 5 Or ProbeMarket <> {39 if reuse else 40} Then Refuse "Wrong final counts."
    EngineMarket_Snapshot report, note''')
                batch.install(case, instrument(case), probe)
                batch.RecordInCalc.request(case, household, 1, (1,))
                case.ran(limit=600)
                case.assertEqual((case.folder / 'answered.txt').read_text().strip(), '1')
                batch.compare(case, 2, trials, audits)
            finally:
                parity.install_profile(case.profile, parity.loader_sources())


def failures(case: Any) -> None:
    """Leave no test hooks installed on success, refusal or a failed assertion."""
    try:
        probe = batch.FAILURES.split('Private Function ProbeBatch(', 1)[0] + STOPS
        batch.install(case, instrument(case), probe)
        batch.RecordInCalc.request(case, plan(), 1, (1,))
        case.ran(limit=350)
        case.assertEqual((case.folder / 'answered.txt').read_text().strip(), '1')
    finally:
        parity.install_profile(case.profile, parity.loader_sources())


STOPS = """
Private Function ProbeBatch(ByVal folderName As String) As Long
    Dim report() As Long
    Dim note As String
    Dim stage As Long
    Dim j As Long
    For j = 1 To 13
        If j > 1 Then ParityFunding_LoadRecord folderName
        ProbePlans = 0
        ProbeMarket = 0
        ProbeStop = 0
        If j = 1 Then ProbeStop = 1
        If j = 2 Then ProbeStop = 2
        If j = 3 Then EngineWalk_TestReview 2029, 2, 13, True, 7
        EngineMarket_Start 37, True, (j <> 5)
        If ProbePlans <> 1 Or ProbeMarket <> 0 Then Refuse "Preflight repeated or late."
        If j <= 3 Then
            EngineMarket_Snapshot report, note
            If report(MB_VISITED) <> 0 Or EngineMarket_Next() <> 0 Then Refuse "Posted after failed preflight."
            If j = 3 Then
                If report(MB_STAGE) <> MB_INCOMPLETE Or report(MB_REVIEWS) <> 1 Or report(MB_FIRST_CODE) <> 0 Or _
                    report(MB_FIRST_YEAR) <> 2029 Or report(MB_DETAIL) <> 7 Then Refuse "Lost preflight review."
            Else
                If report(MB_STAGE) <> MB_FAILED Or report(MB_STOP_YEAR) <> 2029 Or report(MB_STOP_CODE) <> 0 Then Refuse "Lost preflight stop."
                If j = 1 And (report(MB_REASON) <> 18 Or report(MB_STOP) <> MB_REFUSED) Then Refuse "Lost preflight refusal."
                If j = 2 And (report(MB_REASON) <> 6 Or note <> "Late fault.") Then Refuse "Lost preflight fault."
            End If
        Else
            If j = 4 Then ProbeStop = 2
            If j = 6 Then EngineWalk_TestReview 2029, 2, 13, True, 7
            stage = EngineMarket_Advance()
            If j <> 4 And EngineMarket_Next() <> 1001 Then Refuse "Missing flexible leg."
            CheckLocked False
            Select Case j
                Case 4, 5
                    If j = 5 Then
                        ProbeStop = 2
                        stage = EngineMarket_Advance()
                    End If
                    EngineMarket_Snapshot report, note
                    If stage <> MB_FAILED Or report(MB_STOP_CODE) <> 1 + (j - 4) * 1000 Or _
                        report(MB_STOP_YEAR) <> 2029 Or report(MB_REASON) <> 6 Or note <> "Late fault." Then Refuse "Lost leg fault."
                Case 6
                    ProbeStop = 1
                    stage = EngineMarket_Advance()
                    EngineMarket_Snapshot report, note
                    If stage <> MB_INCOMPLETE Or report(MB_FIRST_CODE) <> 1 Or report(MB_FIRST_YEAR) <> 2029 Or _
                        report(MB_STOP_CODE) <> 1001 Or report(MB_REASON) <> 18 Or ProbeMarket <> 2 Then Refuse "Reused a review."
                Case 7
                    EngineMarket_Cancel
                    EngineMarket_Snapshot report, note
                    If report(MB_STAGE) <> MB_CANCELLED Or report(MB_VISITED) <> 1 Or ProbeMarket <> 1 Then Refuse "Cancel boundary."
                Case 8
                    EnginePlan_Reset
                Case 9
                    EngineStatePolicy_Select SP_NONE
                Case 10
                    EngineInputs_Clear
                Case 11
                    ParityFunding_LoadRecord folderName
                Case 12
                    Mismatch
                    TryAdvance
                Case 13
                    stage = EngineMarket_Advance()
                    stage = EngineMarket_Advance()
                    EngineWalk_TestReview 2029, 2, 13, True, 7
                    stage = EngineMarket_Advance()
                    EngineMarket_Snapshot report, note
                    If report(MB_FIRST_CODE) <> 1002 Or report(MB_FIRST_YEAR) <> 2029 Or _
                        report(MB_REVIEWS) <> 1 Or ProbeMarket <> 3 Then Refuse "Lost flexible review."
                    EngineMarket_Cancel
            End Select
            If EngineMarket_Next() <> 0 Then Refuse "Retained pending tape."
        End If
        If EngineFacts_Ready() <> (j = 11) Or EngineStatePolicy_Ready() <> (j = 11) Then Refuse "Wrong price lifetime."
        CheckLocked False
        CheckLocked True
    Next j
    ProbeBatch = 1
End Function
"""
