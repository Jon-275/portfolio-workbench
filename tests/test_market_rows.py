"""Map a complete market run to the six physical result blocks before the writer opens."""
from __future__ import annotations

from pathlib import Path
import unittest

from openpyxl.utils.cell import coordinate_to_tuple

import engine_fixture as fixture
import engine_parity as parity
import market_batch_probes as batch
import market_pair_probes as paired
from risk_engine.market_layout import trial
from risk_engine.market_layout import funding_paths as funding
from shared_state_baseline import zero_return_rows
import state_catalog
import test_engine_market_parity as market
import vba_modules

SOURCE = Path(__file__).resolve().parents[1] / 'tools/vba/engine/EngineMarketRows.bas'
STAMP = 46123.625
KEY = state_catalog.NATIVE_CONTEXT + 'Example|CaseSensitive|'
SHAPES = ((trial.LAST - trial.FIRST + 1, trial.SIGNATURE_COLUMN - 1), (trial.LAST - trial.FIRST + 1, 1),
          (2, 1), (6, 1), (funding.LAST_ROW - funding.FIRST_ROW + 1, funding.SIGNATURE_COLUMN - 1),
          (funding.LAST_ROW - funding.FIRST_ROW + 1, 1))


def expected(table: dict) -> tuple[dict, dict]:
    """Split Python's worksheet cells, preserving the separate Z8 commit marker."""
    numbers, texts = {}, {}
    for sheet, cells in table.items():
        for address, value in cells.items():
            row, col = coordinate_to_tuple(address)
            if sheet == trial.SHEET:
                block = 2 if col == 1 else 1
                row -= trial.FIRST - 1
            elif sheet == funding.DATA_SHEET:
                block = 6 if col == 1 else 5
                row -= funding.FIRST_ROW - 1
            else:
                if sheet != 'Risk_Data' or col != 26 or row not in range(6, 12):
                    raise ValueError((sheet, address))
                block, row = (3, row - 5) if row < 8 else (7, 1) if row == 8 else (4, row - 8)
                col = 1
            key = block, row, 0, max(1, col - 1)
            if isinstance(value, str):
                texts[key] = value
            else:
                numbers[key] = float(value)
    from market_full import rank_cells
    for row, value in enumerate(rank_cells(table).values(), 4):
        numbers[4, row, 0, 1] = value
    return numbers, texts


def sources() -> dict[str, str]:
    """Install this sheet-free Excel array builder beside the usual kernel for the probe only."""
    return {**parity.loader_sources(), 'EngineMarketRows': SOURCE.read_text('ascii')}


class MarketRowsContract(unittest.TestCase):
    def test_shapes_follow_the_release_layout(self) -> None:
        """Both ID columns are separate, and the metadata skips Z8."""
        source = sources()['EngineMarketRows']
        modules = {entry.name: entry.kind for entry in vba_modules.ENGINE}
        self.assertEqual(modules['EngineMarketRows'], 'excel')
        self.assertEqual(SHAPES, ((2033, 285), (2033, 1), (2, 1), (6, 1), (3, 4791), (3, 1)))
        for name, value in [('TRIAL_ROWS', SHAPES[0][0]), ('TRIAL_WIDTH', SHAPES[0][1]),
                            ('AUDIT_ROWS', SHAPES[4][0]), ('AUDIT_WIDTH', SHAPES[4][1]),
                            ('YEAR_WIDTH', funding.FIELD_COUNT), ('DATE_COLUMN', 28)]:
            self.assertIn(f'Private Const {name} As Long = {value}', source)
        for token in ['.Value2', 'Application.', 'Now()', 'Format(', 'Round(']:
            self.assertNotIn(token, source)
        self.assertIn('EngineMarket_RequireCurrent', source)
        self.assertIn('    mRunContext = runContext', sources()['EngineMarket'])

    def test_caption_and_numeric_boundary_without_a_workbook(self) -> None:
        """Exercise the VBA helpers with the offline interpreter, including cell-only normalization cases."""
        import sys
        from pyopenvba.interpreter import Interpreter, VBARuntimeError

        machine = Interpreter()
        machine.add_module((SOURCE.parent / 'EngineTypes.bas').read_text('ascii'), name='EngineTypes')
        machine.add_module(SOURCE.read_text('ascii'), name='EngineMarketRows')
        for n in (1, 2, 999, 1000):
            caption = machine.run('BatchCaption', [n], module='EngineMarketRows')
            self.assertEqual(caption, f'Updated {n:,} paired {"path" if n == 1 else "paths"} and 33 stress cases.')
        limits = [sys.float_info.min, sys.float_info.max, 'the market trials', 1, 22]
        for amount in (-0., 0., 1.0000000000000002, sys.float_info.min):
            result = machine.run('MarketAmount', [amount, *limits], module='EngineMarketRows')
            self.assertEqual(result.hex(), amount.hex())
        for amount in (5e-324, -5e-324, float('inf')):
            with self.assertRaisesRegex(VBARuntimeError, 'Invalid amount in the market trials at row 8 column 22'):
                machine.run('MarketAmount', [amount, *limits], module='EngineMarketRows')

    def test_oracle_keeps_blank_padding_and_separate_context(self) -> None:
        """Check the oracle on the 12-year household with three independently selected audits."""
        numbers, texts = expected(batch.captures(paired.plan(), KEY, STAMP))
        self.assertEqual(len(texts), 2 * 37 + 2 * 3 + 3)
        self.assertEqual(texts[7, 1, 0, 1], KEY)
        self.assertEqual(texts[4, 1, 0, 1], 'Updated 2 paired paths and 33 stress cases.')
        self.assertEqual(numbers[3, 2, 0, 1], STAMP)
        self.assertEqual(numbers[4, 3, 0, 1], 137)
        self.assertEqual([numbers[4, i + 3, 0, 1] for i in (1, 2, 3)], [numbers[6, i, 0, 1] for i in (1, 2, 3)])
        self.assertEqual(numbers[1, 37, 0, 27], int(STAMP))
        self.assertFalse(any(r > 37 for b, r, _, c in numbers | texts if b in (1, 2)))
        self.assertEqual(sum(key[0] == 5 for key in numbers), 3 * (1 + 13 * funding.FIELD_COUNT))


class MarketRowsInCalc(market.MarketInLibreOffice):
    def test_every_value_type_and_blank_and_rejected_reads(self) -> None:
        """Read every slot of each matrix without touching a worksheet."""
        first = paired.plan()
        edge = fixture.changed_plan(first, 'tx-joint', {
            8: 124, 9: 123, 10: 124, 53: 125, 54: 125, **zero_return_rows(joint=True, opening=2026)})
        edge = batch.export.run_inputs(edge, pairs=1, seed=4294967295, vary=False)
        try:
            modules = sources()
            batch.install(self, modules, PROBE.replace('KEY_TEXT', KEY))
            for household in (first, edge):
                with self.subTest(pairs=household.risk.pairs):
                    numbers, texts = expected(batch.captures(household, KEY, STAMP))
                    batch.RecordInCalc.request(self, household, 1, (1,))
                    self.ran(limit=600)
                    self.assertEqual((self.folder / 'answered.txt').read_text().strip(), '1')
                    fields = tuple(str(i) for i in range(1, SHAPES[4][1] + 1))
                    actual, duplicates = fixture.read_ledger(self.folder / 'numbers.txt', fields)
                    self.assertFalse(duplicates)
                    report = parity.compare_values(numbers, actual, fields)
                    self.assertTrue(report.exact, report.summary() + str(report.first))
                    self.assertEqual(report.compared, len(numbers))
                    got = {}
                    for line in (self.folder / 'texts.txt').read_text(encoding='ascii').splitlines():
                        block, row, col, value = line.split(' ', 3)
                        key = int(block), int(row), 0, int(col)
                        self.assertNotIn(key, got)
                        got[key] = value
                    self.assertEqual(got, texts)
                    blanks = sum(r * c for r, c in SHAPES) + 1 - len(got) - report.compared
                    print(f'{report.compared} numbers, {len(got)} strings, {blanks} blanks.')
        finally:
            parity.install_profile(self.profile, parity.loader_sources())


PROBE = """
Private Sub CheckRefusal(ByVal status As String, ByVal live As String, ByVal pairs As Long, _
        ByVal seed As Double, ByVal stamp As Double)
    Dim blocks() As Variant
    Dim stored As String
    Dim caught As Long
    Dim reason As String
    Dim slot As Long
    Dim held As Variant
    ReDim blocks(1 To 6)
    For slot = 1 To 6
        blocks(slot) = 99
    Next slot
    stored = "old"
    On Error GoTo Rejected
    EngineMarketRows_Build status, live, pairs, seed, stamp, blocks, stored
    On Error GoTo 0
    Refuse "Accepted stale market output for " & status
Rejected:
    caught = Err.Number
    reason = Err.Description
    Resume CheckRetired
CheckRetired:
    On Error GoTo 0
    If caught <> ENGINE_ERROR Then Refuse "Unexpected row fault " & CStr(caught) & " " & reason
    If stored <> "" Then Refuse "Retained market context after " & reason
    ' Calc may keep the old Variant array bounds after Erase. No slot may retain data.
    For slot = 1 To 6
        held = Empty
        On Error Resume Next
        held = blocks(slot)
        On Error GoTo 0
        If Not IsEmpty(held) Then Refuse "Retained market block " & CStr(slot) & " after " & reason
    Next slot
End Sub

Private Sub WriteBlock(ByVal slot As Long, ByVal block As Variant, ByVal rows As Long, ByVal cols As Long, _
                       ByVal f As Integer, ByVal g As Integer)
    Dim i As Long
    Dim j As Long
    If Not IsArray(block) Then Refuse "Missing block."
    If LBound(block, 1) <> 1 Or LBound(block, 2) <> 1 Then Refuse "Wrong origin."
    If UBound(block, 1) <> rows Or UBound(block, 2) <> cols Then Refuse "Wrong size."
    For i = 1 To rows
        For j = 1 To cols
            Select Case VarType(block(i, j))
                Case vbEmpty
                Case vbDouble
                    Print #f, ParityCodec_LedgerLine(slot, i, 0, j, block(i, j))
                Case vbString
                    Print #g, CStr(slot) & " " & CStr(i) & " " & CStr(j) & " " & block(i, j)
                Case Else
                    Refuse "Wrong cell type."
            End Select
        Next j
    Next i
End Sub

Private Function ProbeBatch(ByVal folderName As String) As Long
    Dim blocks() As Variant
    Dim stored As String
    Dim live As String
    Dim pairs As Long
    Dim seed As Double
    Dim stamp As Double
    Dim f As Integer
    Dim g As Integer
    Dim stage As Long
    Dim vec() As Double
    live = "KEY_TEXT"
    stamp = 46123.625
    EngineMarket_Settings vec
    seed = vec(PS_SEED)
    pairs = CLng(vec(PS_PAIRS))
    EngineMarket_Start 2033, True, True, live
    CheckRefusal "current", live, pairs, seed, stamp
    Do While EngineMarket_Next() <> 0
        stage = EngineMarket_Advance()
    Loop
    If stage <> MB_COMPLETE Then Refuse "Unfinished matrix source."
    CheckRefusal "stale", live, pairs, seed, stamp
    CheckRefusal "review", live, pairs, seed, stamp
    CheckRefusal "current", LCase$(live), pairs, seed, stamp
    CheckRefusal "current", live, pairs + 1, seed, stamp
    CheckRefusal "current", live, pairs, seed - 1, stamp
    CheckRefusal "current", live, pairs, seed, 0
    EngineMarketRows_Build "current", live, pairs, seed, stamp, blocks, stored
    If LBound(blocks) <> 1 Or UBound(blocks) <> 6 Then Refuse "Wrong block count."
    f = FreeFile
    Open folderName & "/numbers.txt" For Output As #f
    g = FreeFile
    Open folderName & "/texts.txt" For Output As #g
    WriteBlock 1, blocks(1), 2033, 285, f, g
    WriteBlock 2, blocks(2), 2033, 1, f, g
    WriteBlock 3, blocks(3), 2, 1, f, g
    WriteBlock 4, blocks(4), 6, 1, f, g
    WriteBlock 5, blocks(5), 3, 4791, f, g
    WriteBlock 6, blocks(6), 3, 1, f, g
    Print #g, "7 1 1 " & stored
    Close #f
    Close #g
    EngineMarket_Cancel
    CheckRefusal "current", live, pairs, seed, stamp
    ProbeBatch = 1
End Function
"""
