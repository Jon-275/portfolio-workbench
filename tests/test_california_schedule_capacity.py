"""Regression for the CA 2205 stress. Drive the real schedule writer, reader, evaluator and seal."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import engine_parity as parity


POLICY = """
Public Sub CapacityRows(ByVal n As Long, ByRef target() As Double)
    Dim j As Long
    ReDim mValue(1 To 1, 1 To SPV_TOTAL)
    mValue(1, SPV_CA_CREDIT_THRESHOLD) = 100000
    mValue(1, SPV_CA_CREDIT_STEP) = 2500
    mValue(1, SPV_CA_CREDIT_REDUCTION) = 6
    mValue(1, SPV_CA_CREDIT) = 6 * n
    mValue(1, SPV_CA_CREDIT_COUNT) = 2
    CaliforniaRows 1, 2
    ReDim target(1 To mRowTotal)
    For j = 1 To mRowTotal
        target(j) = EngineStatePolicy_Row(j)
    Next j
End Sub
"""
QUOTE = """
Public Sub CapacityLoad(ByRef vector() As Double)
    Dim n As Long
    n = UBound(vector)
    If ReadSchedule(vector, n, 1) <> n + 1 Then Err.Raise 20820, "CA", "Trailing values"
End Sub
"""
DRIVER = '''
Option Explicit

Public Sub CapacityRun()
    Dim target() As Double
    Dim n As Variant
    Dim f As Integer
    Dim folder As String
    Dim k As Long
    Dim at As Double
    Dim why As String
    On Error GoTo Failed
    folder = Environ("ENGINE_PARITY_DIR") & "/"
    f = FreeFile
    Open folder & "points.txt" For Output As #f
    For Each n In Array(510, 511, 1001, 2049, 0, 9)
        EngineSchedule_ClearSchedules
        CapacityRows 2, target
        CapacityLoad target
        CapacityRows CLng(n), target
        CapacityLoad target
        If SchKnotCount(1) <> 2 Or SchValueAt(1, 0) <> 24 Then Err.Raise 20820, "CA", "Changed prior schedule"
        EngineSchedule_Seal
        Print #f, CStr(SchKnotCount(2)) & " " & CStr(UBound(target))
        For k = 1 To n
            at = 100000.5 + (k - 1) * 2500
            If SchKnotAt(2, k) <> at Then Err.Raise 20820, "CA", "Wrong breakpoint"
            Print #f, CStr(SchValueAt(2, at - 0.5)) & " " & CStr(SchValueAt(2, at))
        Next k
        If Not EngineSchedule_Unchanged() Then Err.Raise 20820, "CA", "Changed during evaluation"
    Next n
    Close #f
    Open folder & "done.txt" For Output As #f
    Print #f, "done"
    Close #f
    Exit Sub
Failed:
    why = Error$
    Close #f
    Open folder & "error.txt" For Output As #f
    Print #f, why
    Close #f
    Open folder & "done.txt" For Output As #f
    Print #f, "failed"
    Close #f
End Sub
'''


class ScheduleCapacity(unittest.TestCase):
    def test_writer_reader_and_ownership_across_previous_limits(self) -> None:
        sources = parity.loader_sources()
        sources['EngineStatePolicy'] += POLICY
        sources['EngineQuote'] += QUOTE
        sources['CapacityCheck'] = DRIVER
        with TemporaryDirectory(prefix='schedule-') as out:
            root = Path(out).resolve()
            profile = root / 'profile'
            setup = parity.create_profile(profile)
            self.assertEqual(setup.status, 'done', setup)
            parity.install_profile(profile, sources)
            outcome = parity.run_macro(profile, 'Standard.CapacityCheck.CapacityRun',
                                       {parity.FOLDER_VARIABLE: str(root)}, done=root / 'done.txt', limit=180)
            self.assertEqual(outcome.status, 'done', outcome)
            points = iter((root / 'points.txt').read_text('ascii').splitlines())
            for count in (510, 511, 1001, 2049, 0, 9):
                self.assertEqual(next(points), f'{count} {4 * count + 5}')
                for k in range(count):
                    self.assertEqual(next(points), f'{12 * (count - k)} {12 * (count - k - 1)}')
            self.assertIsNone(next(points, None))
