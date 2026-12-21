"""Disposable conversion probes. The normal comparison still runs with unmodified production code."""

from __future__ import annotations

from dataclasses import replace
from pathlib import Path
from typing import Any
from unittest import TestCase
from unittest.mock import patch

import engine_conversion_fixture as fixture
import engine_parity as parity
import review_seam
from risk_engine import conversion as cv, ledger
from risk_engine.funding_direct import WalkNeedsReview


def sources() -> dict[str, str]:
    """Arm the existing disposable review hook only in the challenge profile."""
    modules = review_seam.host_sources(parity.loader_sources(), {})

    def change(module: str, old: str, new: str) -> None:
        """Unaudited anchor drift must not silently turn a negative test off."""
        if modules[module].count(old) != 1:
            raise ValueError(f'Wrong {module} challenge anchor: {old!r}')
        modules[module] = modules[module].replace(old, new)

    # A comparison is not an open annual transaction. Use a sentinel for that case only.
    getter = '    EngineYear_TestCalendar = EngineFacts_Year(mYear, FACT_YEAR)'
    change('EngineYear', getter, '    If mYear = 0 Then\n        EngineYear_TestCalendar = 9999\n    Else\n    '
           + getter + '\n    End If')
    change('ParityConversion', '    If lines(1) = "decimal" Then', '''    If lines(1) = "challenge" Then
        Challenge f, folderName
    ElseIf lines(1) = "decimal" Then''')
    change('ParityConversion', '            For j = 1 To 5\n', '''            If cvRows(r, 3) = CV_REVIEW Then
                For j = 6 To 8
                    Print #f, ParityCodec_LedgerLine(mExample, 2, r, j, stats(r, j))
                Next j
            End If
            For j = 1 To 5
''')
    modules['ParityConversion'] += CHALLENGE
    return modules


def expected(test: TestCase) -> fixture.Ledger:
    """The first custom walk needs review. Its grid and a subsequent identical custom walk succeed."""
    model = fixture.controls.household('tx-joint')
    request = (0, 12345.67, .49)
    original = cv.solve_funding_counted

    def review(*args: Any, **kwargs: Any) -> Any:
        """Force only that exact custom price, through P-6's ordinary review handling."""
        if args[2].requested_conversion == request[1]:
            test.assertTrue(kwargs['exact'])
            raise WalkNeedsReview(ledger.CODES['funding_detail.review_rule'][1], 13, True,
                                  ledger.CODES['funding_detail.review_detail'][6])
        return original(*args, **kwargs)

    with patch.object(cv, 'solve_funding_counted', review):
        answers, _ = fixture.expected(1, model, request)
    test.assertEqual(answers[1, 0, 53, 3], 4.)
    test.assertEqual({j for _, g, r, j in answers if g == 0 and r == 53}, {1, 3})
    test.assertEqual({j for _, g, r, j in answers if g == 0 and r == 55}, set(range(1, 7)))
    for j, value in enumerate((2., 13., 7.), 6):
        answers[1, 2, 53, j] = value
    for i, args in enumerate((request, ('60', 1, .49), (0, -1, 1000000000001), request), 2):
        more, _ = fixture.expected(i, model, args)
        answers.update(more)
    test.assertEqual(answers[2, 0, 53, 3], 1.)
    test.assertEqual((answers[4, 0, 54, 7], answers[4, 0, 54, 8]), (3., 2.))
    return answers


def run(test: TestCase, profile: Path, folder: Path, *, limit: float = 950.,
        deadline: float | None = None) -> fixture.Ledger:
    """After a partial, mixed or stale path, only a fresh baseline can answer a comparison."""
    plan = fixture.opening.run_household('tx-joint', fixture.opening.opening_households()['tx-joint'])
    fixture.opening.write_supplied(folder, replace(plan, name='record'), (None,))
    try:
        parity.install_profile(profile, sources())
        return fixture.execute(test, profile, folder, expected(test), 'challenge', 5, limit=limit, deadline=deadline)
    finally:
        parity.install_profile(profile, parity.loader_sources())


CHALLENGE = """
' Both unsupported ownership flags refuse before any replacement quote is accepted.
Private Sub Unsupported(ByVal fieldIndex As Long)
    Dim question() As Double
    Dim active() As Double
    Dim cvRows() As Double
    Dim flags() As Boolean
    Dim stats() As Double
    Dim failure As Long
    Dim reason As String
    EngineConversion_Run 1, 0, 1, 0, 1, 0, cvRows, flags, stats
    EngineKernel_ConversionOpening 25, question, active
    question(fieldIndex) = 1
    On Error Resume Next
    EngineConversion_SolveOne question, active, 0, 53, cvRows, flags, stats
    failure = Err.Number
    reason = Err.Description
    On Error GoTo 0
    If failure <> ENGINE_ERROR Or reason <> "Owned brokerage is not ported." Then Refuse "Unexpected brokerage handling."
    If flags(53, 1) Or flags(53, 3) Then Refuse "Leaked prior row."
End Sub

' No readable transaction survives an incomplete projection, changed pricing or input mutation.
Private Sub Challenge(ByVal f As Integer, ByVal folderName As String)
    Dim rates() As Double
    Dim prices() As Double
    Dim v(1 To 8) As Double
    Dim years As Long
    Dim failure As Long
    Dim ended As Long
    Dim prior As Double
    Dim value As Double
    Dim reason As String
    ParityFunding_LoadRecord folderName
    years = EngineFacts_YearTotal()
    ReDim rates(0 To years, 1 To 4)
    If EngineKernel_Project(years, False, rates) <> 0 Then Refuse "Base refused."
    If Not EngineKernel_Entry(years, 30, prior) Then Refuse "Missing balance."
    Unsupported QF_OWNED
    Unsupported QF_MISSOURI_AT_PAR
    v(1) = 1
    v(3) = 1
    v(4) = 12345.67
    v(5) = 1
    v(6) = 0.49
    EngineWalk_TestReview 9999, 2, 13, True, 7
    Example f, folderName, v, 1
    Example f, folderName, v, 1
    v(1) = 2
    v(4) = 1
    Example f, folderName, v, 1
    v(1) = 1
    v(4) = -1
    v(6) = 1000000000001#
    Example f, folderName, v, 1
    If Not EngineKernel_Entry(years, 30, value) Or value <> prior Then Refuse "Changed posted base."
    On Error Resume Next
    ended = EngineKernel_Project(years - 1, False, rates)
    failure = Err.Number
    reason = Err.Description
    On Error GoTo 0
    If failure <> ENGINE_ERROR Or reason <> "Wrong projection horizon." Then Refuse "Bad horizon accepted."
    ExpectRetired
    EngineWalk_TestReview EnginePlan_Count(EngineFacts_Year(2, FACT_YEAR)), 2, 13, False, 7
    If EngineKernel_Project(years, False, rates) <> ENGINE_PATH_REVIEW Then Refuse "Missing base review."
    If EngineKernel_Posted() <> 1 Then Refuse "Wrong posted prefix."
    ExpectRetired
    ReDim prices(1 To years)
    EngineFacts_PricePath EnginePlan_Number(53), prices
    EnginePolicy_Build
    EngineStatePolicy_Build
    If EngineKernel_Project(years, False, rates) <> 0 Then Refuse "Mixed projection failed."
    ExpectRetired
    ParityFunding_LoadRecord folderName
    If EngineKernel_Project(years, False, rates) <> 0 Then Refuse "Base recovery failed."
    v(4) = 12345.67
    v(6) = 0.49
    Example f, folderName, v, 1
    EngineInputs_PutText 1, 1, 1, "changed"
    ExpectRetired
    If EngineFacts_Ready() Or EngineStatePolicy_Ready() Then Refuse "Stale prices after mutation."
End Sub
"""
