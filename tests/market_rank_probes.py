"""Exercise M14 ordering on disposable records. Nothing here is packaged in the workbook."""

from __future__ import annotations

from math import inf, nextafter
from pathlib import Path
from random import Random

import engine_fixture
import engine_market_export
from risk_engine.paths import TrialOutcome
from risk_engine.report import _representative_trials


def examples() -> list[list[TrialOutcome]]:
    """Make every tie-breaker decide a rank. Physical order is independent of trial ID."""
    cases = [
        [TrialOutcome(1, None, 0., 0.)],
        [TrialOutcome(1, None, 0., .003), TrialOutcome(2, 125, 0., .003)],
        [TrialOutcome(6, 70, 1e-12, .004), TrialOutcome(5, 75, 0., 100.001),
         TrialOutcome(3, 75, 0., 100.), TrialOutcome(4, None, 0., .004),
         TrialOutcome(1, None, .004, 0.), TrialOutcome(2, 65, .005, 200.)],
        [TrialOutcome(1, 70, .005, 12.), TrialOutcome(3, None, nextafter(.005, 0.), 0.),
         TrialOutcome(2, None, nextafter(.005, inf), 0.)],
        [TrialOutcome(1, 65, 50_000_000., 4.), TrialOutcome(2, 65, 50_000_000., nextafter(4., inf))],
        [TrialOutcome(code, None, 1., 0.) for code in range(1000, 0, -1)],
    ]
    rng = Random(451829)
    for count in (4, 5, 7, 9, 11, 17, 31, 32, 33, 99, 100, 101, 367, 999):
        values = [TrialOutcome(i, rng.choice((None, 65, 65, 80, 125)), rng.randrange(22) / 1000,
                               rng.randrange(15) / 1000) for i in range(1, count + 1)]
        rng.shuffle(values)
        cases.append(values)
    return cases


def write(folder: Path) -> list[str]:
    """Transmit the first eight numeric fields and the age-presence mask, never the expected order."""
    engine_market_export.write_word_trials(folder, [(1, 1, 1)])
    cases = examples()
    values = [len(cases)]
    answers = []
    for trials in cases:
        values.append(len(trials))
        for trial in trials:
            age = trial.first_failure_age
            values.extend((trial.trial, 0, 1, int(age is None), age or 0, trial.max_cash_shortfall,
                           trial.ending_balance_real, 1_000_001 - trial.trial, int(age is not None)))
        answers.append(' '.join(str(code) for _, _, code in _representative_trials(trials)))
    assert answers[:3] == ['1 1 1', '2 1 1', '5 4 2']
    assert answers[5] == '101 501 900'
    (folder / 'ranks.txt').write_text(f'count {len(values)}\n' + ''.join(
        engine_fixture.encode(x) + '\n' for x in values), encoding='ascii')
    return answers + [' '.join(str(1 + (p * (n - 1) + 50) // 100) for p in (10, 50, 90))
                      for n in range(1, 1001)]


def instrument(sources: dict[str, str]) -> None:
    """Use the ordinary codec and cleanup with only the test profile's dispatch replaced."""
    hook = '        answered = RunWords(folderName, counted)'
    if sources['ParityMarket'].count(hook) != 1:
        raise ValueError('The disposable harness changed.')
    sources['ParityMarket'] = sources['ParityMarket'].replace(hook, '        answered = ProbeRanks(folderName)')
    sources['EngineKernel'] += PROBE


PROBE = """
Private Sub ProbeRefusal(ByRef data() As Double, ByRef mask() As Boolean, ByVal n As Long, ByRef probeCodes() As Long)
    Dim code As Long
    ' Seed every refusal, even after a previous invalid call.
    ReDim probeCodes(1 To 3)
    probeCodes(1) = 3
    probeCodes(2) = 4
    probeCodes(3) = 5
    On Error GoTo Caught
    EngineKernel_Rank data, mask, n, probeCodes
    On Error GoTo 0
    Err.Raise ENGINE_ERROR, "Probe", "Accepted a malformed batch."
Caught:
    code = Err.Number
    On Error GoTo 0
    If code <> ENGINE_ERROR Then Err.Raise ENGINE_ERROR, "Probe", "Unexpected refusal."
    ProbeEmpty probeCodes
End Sub

Private Sub ProbeEmpty(ByRef probeCodes() As Long)
    Dim oldCode As Long
    Dim j As Long
    ' Erase may leave zero-initialized slots in Calc. A real trial ID is always positive.
    For j = 1 To 3
        oldCode = 0
        On Error Resume Next
        oldCode = probeCodes(j)
        On Error GoTo 0
        If oldCode <> 0 Then Err.Raise ENGINE_ERROR, "Probe", "Stale rank at position " & CStr(j)
    Next j
End Sub

Public Function ProbeRanks(ByVal folderName As String) As Long
    Dim v() As Double
    Dim data() As Double
    Dim mask() As Boolean
    Dim probeCodes() As Long
    Dim n As Long
    Dim t As Long
    Dim k As Long
    Dim j As Long
    Dim place As Long
    Dim total As Long
    Dim f As Integer
    Dim firstCode As Double
    Dim heldGap As Double
    Dim hugeEnding As Double
    Dim tooShort() As Double
    Dim missingFlags() As Boolean
    total = ParityCodec_ReadValues(folderName & "/ranks.txt", v)
    f = FreeFile
    Open folderName & "/chosen.txt" For Output As #f
    place = 1
    For t = 1 To v(1)
        place = place + 1
        n = v(place)
        ReDim data(1 To n + 1, 1 To 8)
        ReDim mask(1 To n + 1, 1 To 8)
        For k = 1 To n
            For j = 1 To 8
                place = place + 1
                data(k, j) = v(place)
                mask(k, j) = (j <> 2)
            Next j
            place = place + 1
            mask(k, 5) = (v(place) = 1)
        Next k
        firstCode = data(1, 1)
        EngineKernel_Rank data, mask, n, probeCodes
        If firstCode <> data(1, 1) Then Err.Raise ENGINE_ERROR, "Probe", "Reordered inputs."
        If t = 3 Then
            data(1, 1) = data(2, 1)
            ProbeRefusal data, mask, n, probeCodes
            data(1, 1) = 1001
            ProbeRefusal data, mask, n, probeCodes
            data(1, 1) = 1.25
            ProbeRefusal data, mask, n, probeCodes
            data(1, 1) = firstCode
            For j = 1 To 7
                If j <> 2 Then
                    mask(1, j) = False
                    ProbeRefusal data, mask, n, probeCodes
                    mask(1, j) = True
                End If
            Next j
            data(1, 5) = 126
            ProbeRefusal data, mask, n, probeCodes
            data(1, 5) = 70.5
            ProbeRefusal data, mask, n, probeCodes
            data(1, 5) = 70
            data(1, 4) = 1
            ProbeRefusal data, mask, n, probeCodes
            data(1, 4) = 0
            data(1, 3) = 0
            ProbeRefusal data, mask, n, probeCodes
            data(1, 3) = 1
            heldGap = data(2, 6)
            data(2, 6) = -1
            ProbeRefusal data, mask, n, probeCodes
            data(2, 6) = heldGap
            data(2, 7) = -1
            ProbeRefusal data, mask, n, probeCodes
            hugeEnding = 1
            For j = 1 To 1020
                hugeEnding = hugeEnding * 2
            Next j
            data(2, 7) = hugeEnding
            ProbeRefusal data, mask, n, probeCodes
            data(2, 7) = 0
            ReDim tooShort(1 To n, 1 To 6)
            ReDim missingFlags(1 To n - 1, 1 To 8)
            ProbeRefusal tooShort, mask, n, probeCodes
            ProbeRefusal data, missingFlags, n, probeCodes
            ProbeRefusal data, mask, 0, probeCodes
            ProbeRefusal data, mask, 1001, probeCodes
            EngineKernel_Rank data, mask, n, probeCodes
        End If
        Print #f, CStr(probeCodes(1)) & " " & CStr(probeCodes(2)) & " " & CStr(probeCodes(3))
    Next t
    If place <> total Then Err.Raise ENGINE_ERROR, "Probe", "Partial rank input."
    For n = 1 To 1000
        Print #f, CStr(RankPosition(10, n)) & " " & CStr(RankPosition(50, n)) & " " & CStr(RankPosition(90, n))
    Next n
    Close #f
    ProbeRanks = v(1)
End Function
"""
