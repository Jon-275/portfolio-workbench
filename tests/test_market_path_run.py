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
