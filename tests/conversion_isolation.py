"""K8a isolation. Extend only the disposable ParityConversion profile, never the engine."""
from __future__ import annotations

from dataclasses import replace
from hashlib import sha256
from pathlib import Path
from time import monotonic
from unittest import SkipTest, TestCase

import conversion_state
import engine_conversion_fixture as fixture
from engine_conversion_fixture import Ledger
import engine_parity as parity
import review_seam

# Display rows 0..50 occupy wire rows 1..51. Row 52 is absent. T/U require the prior grid row.
ROWS = (1, 26, 53)
CASES = (('tx-joint', 250000.), ('tx-joint', -0.), ('x-fl-joint-sepp-spouse-owner', -0.))
ANCHOR = '    ElseIf lines(1) = "conversion" Then'


def sources(original: dict[str, str]) -> dict[str, str]:
    """Add two named branches to a copy. Refuse ambiguous entry points or an armed review seam."""
    review_seam.assert_unarmed(original)
    body = original['ParityConversion']
    if body.count(ANCHOR) != 1:
        raise ValueError('ParityConversion isolation anchor moved')
    return {**original, 'ParityConversion': body.replace(ANCHOR, BRANCH + ANCHOR) + PROBE}


def single(ledger: Ledger, row: int) -> Ledger:
    """One standalone solve including every present cell, all eight counters and the opening after use."""
    return {k: v for k, v in ledger.items() if k[0] == 1 and
            ((k[1] in (5, 6) and k[2] == row) or k[1] == 10 + row)}


def prepare(folder: Path) -> Ledger:
    """Use Python's selected opening and numerical requests. Send no answer file to the host."""
    tables = fixture.opening.opening_households()
    ledger: Ledger = {}
    for n, (name, limit) in enumerate(CASES, 1):
        model = fixture.controls.household(name)
        plan = replace(fixture.opening.run_household(name, tables[name]), name='record')
        values, held = fixture.expected(n, model, (0., 12345.67, limit), reverse=True)
        ledger.update(values)
        path = folder / 'alone' / str(n)
        fixture.opening.write_supplied(path, plan, (None,))
        fixture.io.write_values(path / 'opening.txt', held)
        fixture.io.write_values(path / 'settings.txt', [1, 0, 1, 12345.67, 1, limit, 0, 1])
        ledger[n, 8, 1, 1] = limit
        pairs = []
        rows = (*range(1, 52), 53) if n == 1 else (1, 53)
        for r in rows:
            pair = [r, values[n, 0, r, 1]]
            pairs.extend(pair)
            if n == 1 and r in ROWS:
                fresh = folder / str(r)
                fixture.opening.write_supplied(fresh, plan, (None,))
                fixture.io.write_values(fresh / 'opening.txt', held)
                fixture.io.write_values(fresh / 'solo.txt', pair)
            for j, value in enumerate(held, 1):
                ledger[n, 10 + r, j, 1] = value
            for j in range(1, 9):
                ledger[n, 6, r, j] = values[n, 2, r, j] if j <= 5 else 0.
        ledger.update({(n, 5, r, j): v for (_, g, r, j), v in values.items() if g == 4})
        fixture.io.write_values(path / 'solo.txt', pairs)
    return ledger


def verify(alone: Ledger, fresh: dict[int, Ledger]) -> None:
    """Cross-check actual observations independently of each invocation's Python oracle."""
    check = TestCase()
    check.assertEqual(len(alone), 15015)
    check.assertEqual(set(fresh), set(ROWS))
    check.assertGreater(alone[3, 1, 4, 1], 0.)  # a real SEPP year
    check.assertGreater(alone[2, 0, 54, 4], 0.)
    check.assertEqual(alone[3, 0, 54, 4].hex(), (0.).hex())
    for n, sign in ((2, -0.), (3, 0.)):
        check.assertEqual(alone[n, 8, 1, 1].hex(), (-0.).hex())
        for j in (5, 6):
            check.assertEqual(alone[n, 0, 54, j].hex(), sign.hex())
    for n in (1, 2, 3):
        rows = (*range(1, 52), 53) if n == 1 else (1, 53)
        for r in rows:
            for j in range(1, 23):
                # No forward differences on a row priced in isolation.
                for group in (0, 3, 4):
                    key = n, group, r, j
                    if group == 0 and j in (20, 21):
                        continue
                    check.assertEqual(key in alone, (n, 5, r, j) in alone, key)
                    if key in alone:
                        check.assertEqual(alone[key].hex(), alone[n, 5, r, j].hex(), key)
            for j in range(1, 9):
                value = alone[n, 2, r, j] if j <= 5 else 0.
                check.assertEqual(alone[n, 6, r, j].hex(), value.hex(), (n, r, j))
    for row, amount in zip(ROWS, (0., 125000., 12345.67), strict=True):
        check.assertEqual(alone[1, 5, row, 1].hex(), amount.hex())
        held = single(alone, row)
        check.assertEqual(len(held), 194)
        check.assertEqual(held.keys(), fresh[row].keys())
        for key, value in held.items():
            check.assertEqual(fresh[row][key].hex(), value.hex(), key)


def run(test: TestCase, folder: Path) -> None:
    """One three-case comparison and three fresh launches. Reuse neither process nor profile."""
    identity = {'tools_tree': fixture.quote.tools_tree()}
    test.assertRegex(identity['tools_tree'], r'^[a-f0-9]{40}$')
    modules = parity.loader_sources()
    census = conversion_state.check(modules)
    test.assertEqual(census, (240, 212))
    patched = sources(modules)
    conversion_state.check_fresh(patched)
    digest = sha256(patched['ParityConversion'].encode()).hexdigest()
    expected = prepare(folder)

    def call(name: str, mode: str, count: int, wanted: Ledger) -> Ledger:
        """Require the full receipt with independent Python comparison for this invocation."""
        profile = folder / ('profile-' + name)
        outcome = fixture.create_profile(profile)
        verdict, message = parity.settle(outcome, required=parity.calc_required() or name != 'alone')
        if verdict == 'skip':
            raise SkipTest(message)
        if verdict == 'fail':
            raise AssertionError(message)
        fixture.quote.check_tree(identity)
        parity.install_profile(profile, patched)
        start = monotonic()
        result = fixture.execute(test, profile, folder / name, wanted, mode, count, limit=180.)
        fixture.quote.check_tree(identity)
        print(f'{mode} {name} elapsed {monotonic() - start:.2f}s')
        return result

    alone = call('alone', 'alone', 3, expected)
    fresh = {r: call(str(r), 'one-request', 1, single(expected, r)) for r in ROWS}
    verify(alone, fresh)
    print(f'K8a isolation {identity["tools_tree"]} probe {digest} census {census}. '
          '56 standalone rows, signed-zero TX and SEPP, three first solves matched by hex.')


BRANCH = """    ElseIf lines(1) = "alone" Then
        If counted <> 3 Then Refuse "Missing isolation comparison."
        For i = 1 To counted
            IsolationCase f, folderName & "/" & CStr(i), i
        Next i
    ElseIf lines(1) = "one-request" Then
        If counted <> 1 Then Refuse "Expected only one request."
        ParityFunding_LoadRecord folderName
        mExample = 1
        Standalone f, folderName, 1
"""

PROBE = """
' Keep the production comparison, the two existing replays and the standalone leg together.
Private Sub IsolationCase(ByVal f As Integer, ByVal folderName As String, ByVal ordinal As Long)
    Dim rates() As Double
    Dim settings() As Double
    Dim years As Long
    Dim rowsToPrice As Long
    ParityFunding_LoadRecord folderName
    years = EngineFacts_YearTotal()
    ReDim rates(0 To years, 1 To 4)
    If EngineKernel_Project(years, False, rates) <> 0 Then Refuse "Base did not complete."
    If ParityCodec_ReadValues(folderName & "/settings.txt", settings) <> 8 Then Refuse "Wrong settings."
    Print #f, ParityCodec_LedgerLine(ordinal, 8, 1, 1, settings(6))
    Example f, folderName, settings, 1
    If mExample <> ordinal Then Refuse "Unexpected comparison."
    rowsToPrice = 2
    If ordinal = 1 Then rowsToPrice = 52
    Standalone f, folderName, rowsToPrice
End Sub

' Solve from the Python opening each time. No prior quote or annual path is required.
Private Sub Standalone(ByVal f As Integer, ByVal folderName As String, ByVal rowsToPrice As Long)
    Dim held() As Double
    Dim pairs() As Double
    Dim question() As Double
    Dim active() As Double
    Dim cvRows() As Double
    Dim flags() As Boolean
    Dim stats() As Double
    Dim total As Long
    Dim k As Long
    Dim r As Long
    Dim j As Long
    total = ParityCodec_ReadValues(folderName & "/opening.txt", held)
    If total <> 167 Then Refuse "Wrong standalone opening."
    If ParityCodec_ReadValues(folderName & "/solo.txt", pairs) <> 2 * rowsToPrice Then Refuse "Wrong requests."
    For k = 1 To rowsToPrice * 2 Step 2
        r = EnginePlan_Count(pairs(k))
        If r < 1 Or r = 52 Or r > 53 Then Refuse "Wrong row."
        ReDim active(1 To CV_ACTIVE_TOTAL)
        ReDim question(1 To total - CV_ACTIVE_TOTAL)
        For j = 1 To UBound(active)
            active(j) = held(j)
        Next j
        For j = 1 To UBound(question)
            question(j) = held(j + CV_ACTIVE_TOTAL)
        Next j
        ReDim cvRows(1 To 55, 1 To 22)
        ReDim flags(1 To 55, 1 To 22)
        ReDim stats(1 To 53, 1 To 8)
        EngineConversion_SolveOne question, active, pairs(k + 1), r, cvRows, flags, stats
        For j = 1 To 22
            If flags(r, j) Then Print #f, ParityCodec_LedgerLine(mExample, 5, r, j, cvRows(r, j))
        Next j
        For j = 1 To 8
            Print #f, ParityCodec_LedgerLine(mExample, 6, r, j, stats(r, j))
        Next j
        For j = 1 To UBound(active)
            Print #f, ParityCodec_LedgerLine(mExample, 10 + r, j, 1, active(j))
        Next j
        For j = 1 To UBound(question)
            Print #f, ParityCodec_LedgerLine(mExample, 10 + r, CV_ACTIVE_TOTAL + j, 1, question(j))
        Next j
    Next k
End Sub
"""
