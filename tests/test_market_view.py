"""Reopen a saved trial and reproduce its annual Path_Ledger without using its balances as inputs."""
from __future__ import annotations

import math
import unittest

import engine_fixture as fixture
import engine_parity as parity
import market_batch_probes as batch
import market_pair_probes as paired
from risk_engine import market_layout as layout
from openpyxl.utils.cell import get_column_letter
from risk_engine.facts import assumptions
from risk_engine.market import path_model, path_specs
from risk_engine.paths import Guardrail
import test_engine_market_parity as market
from test_market_rows import KEY, SOURCE, STAMP
from v170_precision import saved_precision

REAL = layout.TRIAL_ANNUAL_FIRST
NOMINAL = REAL + layout.ANNUAL_CAPACITY
VIEW = {
    'age': 'audit(k, 2)', 'year': 'audit(k, 1)', 'opening_balance': f'fields({NOMINAL} + k - 1)',
    'real_balance': f'fields({REAL} + k)', 'nominal_balance': f'fields({NOMINAL} + k)',
    'real_shortfall': 'audit(k, 40)', 'real_cut': 'EngineKernel_Extra(k, 24)', 'short': 'audit(k, 39)',
}


def assignments() -> str:
    """Generate the eight VBA assignments from the ordered annual field list."""
    return '\n'.join(f'        grid(k, {j}) = {expr}' for j, expr in enumerate(VIEW.values(), 1))


def reference(plan, selected):
    """Replay independent audited paths. Return raw expected amounts and retained worksheet rows."""
    table = batch.captures(plan, KEY, STAMP)['Risk_Trials']
    base = batch.NativeAnnualModel.from_facts(plan, batch.plan_facts(plan))
    flex = dict(guardrail=Guardrail(*plan.risk.guardrail), planned_openings=batch.bootstrap.planned_openings(plan, base))
    results, retained = {}, []
    for at, spec in enumerate(path_specs(plan, assumptions(plan), pairs=plan.risk.pairs), 1):
        if spec.code not in selected:
            continue
        path = path_model(plan, spec).run(spec.returns, audit=True, **(flex if spec.flexible else {}))
        prior = path.opening_balance
        for k, year in enumerate(path.years, 1):
            for j, name in enumerate(VIEW, 1):
                amount = prior if name == 'opening_balance' else getattr(year, name)
                results[spec.code, k, 0, j] = float(amount)
            prior = year.nominal_balance
        cells = [(j, float(table[cell])) for j in range(1, layout.TRIAL_RECORD_COLUMN) if j != 2
                 if (cell := f'{get_column_letter(j)}{at + layout.FIRST_CAPTURE_ROW - 1}') in table]
        assert cells[0] == (1, spec.code)
        retained.extend([at, len(cells)])
        for j, value in cells:
            retained.extend([j, saved_precision(value) if spec.code != 1 else value])
    assert {code for code, *_ in results} == set(selected)
    return results, retained


def households():
    first = paired.plan()
    gap = fixture.changed_plan(first, 'tx-joint', {}, one_offs={2028: 5000000., 2030: 6000000.})
    edge = fixture.changed_plan(first, 'tx-joint', {8: 0, 9: 0, 10: 61, 53: 125, 54: 125})
    edge = batch.export.run_inputs(edge, pairs=1, seed=4294967295, vary=False)
    return [(first, batch.export.run_codes(2)), (gap, (1, 1002)), (edge, (1,))]


def neighbors():
    """Round-trip, decimal ties either way, carry, and genuine single-step edits on both sides."""
    for raw in (1., 1.0000000000000002, 1.234567890123455, 9.999999999999996, 1.9633429724939908e-9,
                1142241.891781928, 3.456789012345654, 1.3875432134539692e146):
        for actual in (raw, -raw):
            legal = {actual, saved_precision(actual)}
            nearby = {math.nextafter(value, end) for value in legal for end in (-math.inf, math.inf)}
            for saved in sorted(legal | nearby):
                yield actual, saved, saved in legal


class ViewContract(unittest.TestCase):
    def test_generated_fields_and_worksheet_independence(self) -> None:
        self.assertIn(assignments(), (SOURCE.parent / 'EngineKernel.bas').read_text('ascii'))
        source = SOURCE.read_text('ascii')
        self.assertIn('Public Sub EngineMarketRows_View(', source)
        for word in ('.Value2', 'Application.', 'EngineWriter_', 'WorksheetFunction', 'Format(', 'Round('):
            self.assertNotIn(word, source)

    def test_vba_saved_precision_without_a_workbook(self) -> None:
        from pyopenvba.interpreter import Interpreter

        machine = Interpreter()
        for name in ('EngineTypes', 'EngineDecimal', 'EngineMarketRows'):
            machine.add_module((SOURCE.parent / (name + '.bas')).read_text('ascii'), name=name)
        for actual, saved, ok in neighbors():
            with self.subTest(actual=actual, saved=saved):
                matched = machine.run('SameSavedAmount', [actual, saved], module='EngineMarketRows')
                self.assertEqual(bool(matched), ok)

    def test_python_oracle_exercises_flexible_cuts_long_stresses_and_masks(self) -> None:
        first, gap, edge = households()
        values, retained = reference(*first)
        self.assertEqual(len(values), 538 * 8)
        self.assertEqual(sum(values[1002, k, 0, 7] > 0 for k in range(1, 13)), 7)
        self.assertEqual(reference(*gap)[0][1, 2, 0, 8], 1.)
        self.assertEqual(reference(*edge)[0][1, 125, 0, 1], 125)
        for code in (1, 1002, 2204, 2207):
            self.assertEqual(values[code, 1, 0, 3], 823000)
            self.assertEqual(values[code, 2, 0, 3], values[code, 1, 0, 5])
        self.assertEqual(values[2204, 45, 0, 1], 105)
        self.assertEqual(retained[2:4], [1, 1])
        self.assertTrue(any(saved != raw and ok for raw, saved, ok in neighbors()))


class MarketViewInCalc(market.MarketInLibreOffice):
    def test_reopened_records_and_tampering(self) -> None:
        try:
            modules = batch.fault_sources(self)
            modules['EngineMarketRows'] = SOURCE.read_text('ascii')
            modules['EngineMarketRows'] += """
Public Function ProbeSaved(ByVal actual As Double, ByVal saved As Double) As Boolean
    ProbeSaved = SameSavedAmount(actual, saved)
End Function
"""
            batch.install(self, modules, PROBE.replace('KEY_TEXT', KEY))
            for household, codes in households():
                with self.subTest(pairs=household.risk.pairs):
                    numbers, retained = reference(household, codes)
                    batch.RecordInCalc.request(self, household, 1, (1,))
                    fixture.write_values(self.folder / 'retained.txt', list(map(float, retained)))
                    fixture.write_values(self.folder / 'neighbors.txt', [float(x) for row in neighbors() for x in row])
                    self.ran(limit=600)
                    self.assertEqual((self.folder / 'answered.txt').read_text().strip(), '1')
                    fields = tuple(VIEW)
                    actual, duplicates = fixture.read_ledger(self.folder / 'view.txt', fields)
                    self.assertFalse(duplicates)
                    report = parity.compare_values(numbers, actual, fields)
                    self.assertTrue(report.exact, report.summary() + str(report.first))
                    self.assertEqual(report.compared, len(numbers))
                    print(f'{len(codes)} paths, {report.compared} view cells, {len(list(neighbors()))} numeric checks.')
        finally:
            parity.install_profile(self.profile, parity.loader_sources())


PROBE = """
Private Sub RejectedView(ByVal changed As Long, ByVal header As Variant, ByVal original As Variant)
    Dim meta(1 To 9, 1 To 1) As Variant
    Dim trial(1 To 1, 1 To 286) As Variant
    Dim j As Long
    Dim caught As Long
    Dim reason As String
    Dim result As Variant
    Dim ident As Variant
    Dim selector As Variant
    Dim idx As Long
    Dim baseStatus As String
    Dim marketStatus As String
    For j = 1 To 9
        meta(j, 1) = header(j, 1)
    Next j
    For j = 1 To 286
        trial(1, j) = original(1, j)
    Next j
    selector = 1#
    idx = 1
    baseStatus = "current"
    marketStatus = "current"
    Select Case changed
        Case 1: baseStatus = "review"
        Case 2: marketStatus = "stale"
        Case 3: selector = "1"
        Case 4: selector = 1.5
        Case 5: selector = 3#
        Case 6: idx = 2
        Case 7: meta(1, 1) = "incomplete"
        Case 8: meta(2, 1) = 46124#
        Case 9: meta(3, 1) = LCase$(meta(3, 1))
        Case 10: meta(4, 1) = ""
        Case 11: meta(5, 1) = 3#
        Case 12: meta(6, 1) = 138#
        Case 13: trial(1, 1) = 2#
        Case 14: trial(1, 2) = LCase$(trial(1, 2))
        Case 15: trial(1, 286) = Empty
        Case 16: trial(1, 3) = True
        Case 17: trial(1, 33) = 71#
        Case 18: trial(1, 7) = trial(1, 7) + 1
        Case 19: trial(1, 35) = Empty
        Case 20: trial(1, 285) = 0#
        Case 21: trial(1, 161) = trial(1, 161) + 1
        Case 22: trial(1, 9) = ""
        Case 23: meta(6, 1) = "137"
        Case 24: EngineMarket_Start 2033, False, True, ""
        Case 25: EngineWalk_TestReview 2029, 2, 13, True, 7
        Case 26: ProbeStop = 1
        Case 27: ProbeStop = 2
        Case 28: meta(7, 1) = Empty
        Case 29: meta(8, 1) = 1.5
        Case 30: meta(9, 1) = 3#
    End Select
    result = "old"
    ident = "old"
    On Error Resume Next
    Err.Clear
    EngineMarketRows_View selector, idx, baseStatus, marketStatus, "KEY_TEXT", meta, trial, result, ident
    caught = Err.Number
    reason = Err.Description
    On Error GoTo 0
    ProbeStop = 0
    If caught = 0 Or Not IsEmpty(result) Or Not IsEmpty(ident) Then Refuse "Stale view at " & CStr(changed)
    If (changed = 25 Or changed = 26) And InStr(reason, "2029") = 0 Then Refuse "Lost stop year."
    If changed = 27 And InStr(reason, "Late fault.") = 0 Then Refuse "Lost late fault."
    If changed = 24 Then
        If EngineMarket_Next() <> 1 Then Refuse "Interrupted batch changed."
        EngineMarket_Reset
    End If
End Sub

Private Sub InvalidDisplay(ByVal changed As Long, ByVal meta As Variant, ByVal trial As Variant, _
        ByVal ident As Variant, ByVal grid As Variant)
    Dim proposed(1 To 125, 1 To 8) As Variant
    Dim candidate(1 To 1, 1 To 4) As Variant
    Dim r As Long
    Dim c As Long
    Dim caught As Long
    For r = 1 To 125
        For c = 1 To 8
            proposed(r, c) = grid(r, c)
        Next c
    Next r
    For c = 1 To 4
        candidate(1, c) = ident(1, c)
    Next c
    Select Case changed
        Case 1: candidate(1, 1) = 2#
        Case 2: candidate(1, 2) = LCase$(ident(1, 2))
        Case 3: candidate(1, 3) = 3#
        Case 4: candidate(1, 4) = 0#
        Case 5: proposed(1, 1) = 62#
        Case 6: proposed(1, 2) = 2028#
        Case 7: proposed(2, 3) = 0#
        Case 8: proposed(1, 4) = 0#
        Case 9: proposed(1, 5) = 0#
        Case 10: proposed(1, 6) = -1#
        Case 11: proposed(1, 7) = Empty
        Case 12: proposed(1, 8) = 2#
        Case 13: proposed(1, 8) = False
        Case 14: proposed(125, 8) = 0#
    End Select
    On Error GoTo Rejected
    EngineMarketRows_ValidateView trial(1, 1), 1, meta, trial, candidate, proposed
    On Error GoTo 0
    Refuse "Accepted view mutation " & CStr(changed)
Rejected:
    caught = Err.Number
    On Error GoTo 0
    If caught <> ENGINE_ERROR Then Refuse "Unexpected display fault " & CStr(caught)
End Sub

Private Function ProbeBatch(ByVal folderName As String) As Long
    Dim vals() As Double
    Dim vec() As Double
    Dim n As Long
    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim idx As Long
    Dim count As Long
    Dim meta(1 To 9, 1 To 1) As Variant
    Dim trial(1 To 1, 1 To 286) As Variant
    Dim grid As Variant
    Dim ident As Variant
    Dim status() As Long
    Dim note As String
    Dim f As Integer
    n = ParityCodec_ReadValues(folderName & "/neighbors.txt", vals)
    For i = 1 To n Step 3
        If ProbeSaved(vals(i), vals(i + 1)) <> (vals(i + 2) = 1) Then Refuse "Saved precision at " & CStr(i)
    Next i
    n = ParityCodec_ReadValues(folderName & "/retained.txt", vals)
    EngineMarket_Settings vec
    EngineMarket_Reset
    meta(1, 1) = "complete"
    meta(2, 1) = 46123.625
    meta(3, 1) = "KEY_TEXT"
    meta(4, 1) = "Updated 2 paired paths and 33 stress cases."
    If vec(PS_PAIRS) = 1 Then meta(4, 1) = "Updated 1 paired path and 33 stress cases."
    meta(5, 1) = vec(PS_PAIRS)
    meta(6, 1) = vec(PS_SEED)
    meta(7, 1) = 1#
    meta(8, 1) = vec(PS_PAIRS)
    meta(9, 1) = vec(PS_PAIRS)
    f = FreeFile
    Open folderName & "/view.txt" For Output As #f
    i = 1
    Do While i <= n
        Erase trial
        trial(1, 2) = "KEY_TEXT"
        trial(1, 286) = "KEY_TEXT"
        idx = vals(i)
        count = vals(i + 1)
        i = i + 2
        For j = 1 To count
            trial(1, CLng(vals(i))) = vals(i + 1)
            i = i + 2
        Next j
        If idx = 1 And vec(PS_PAIRS) = 2 And IsEmpty(trial(1, 5)) Then
            For j = 1 To 30
                RejectedView j, meta, trial
            Next j
        End If
        EngineMarketRows_View trial(1, 1), idx, "current", "current", "KEY_TEXT", meta, trial, grid, ident
        EngineMarketRows_ValidateView trial(1, 1), idx, meta, trial, ident, grid
        If idx = 1 And vec(PS_PAIRS) = 2 And IsEmpty(trial(1, 5)) Then
            For j = 1 To 14
                InvalidDisplay j, meta, trial, ident, grid
            Next j
        End If
        EngineMarket_Snapshot status, note
        If status(MB_STAGE) <> MB_IDLE Then Refuse "Replaced batch state."
        If LBound(ident, 1) <> 1 Or LBound(ident, 2) <> 1 Or UBound(ident, 1) <> 1 Or UBound(ident, 2) <> 4 Then Refuse "Key size."
        For j = 1 To 4
            If j <> 2 And VarType(ident(1, j)) <> vbDouble Then Refuse "Key type."
        Next j
        If ident(1, 1) <> trial(1, 1) Or ident(1, 2) <> meta(3, 1) Then Refuse "Wrong view identity."
        If ident(1, 3) <> vec(PS_PAIRS) Or ident(1, 4) <> vec(PS_SEED) Then Refuse "Wrong view settings."
        If LBound(grid, 1) <> 1 Or LBound(grid, 2) <> 1 Or UBound(grid, 1) <> 125 Or UBound(grid, 2) <> 8 Then Refuse "Grid size."
        For k = 1 To 125
            For j = 1 To 8
                If k <= trial(1, 33) - vec(PS_OPENING) Then
                    If VarType(grid(k, j)) <> vbDouble Then Refuse "Missing number."
                    Print #f, ParityCodec_LedgerLine(CLng(trial(1, 1)), k, 0, j, grid(k, j))
                ElseIf Not IsEmpty(grid(k, j)) Then
                    Refuse "Dirty view padding."
                End If
            Next j
        Next k
    Loop
    Close #f
    ProbeBatch = 1
End Function
"""
