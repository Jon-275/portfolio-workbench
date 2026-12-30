"""V1 to V4. A view can replace only the path display and its committed identity."""
from pathlib import Path
import re
import unittest

import engine_view_layout as layout
from test_market_view import VIEW

ENGINE = Path(__file__).resolve().parents[1] / 'tools/vba/engine'


def procedure(module, name):
    source = (ENGINE / f'{module}.bas').read_text(encoding='ascii')
    return re.search(rf'^(?:Public|Private) (?:Sub|Function) {name}\(.*?^End ', source, re.M | re.S)[0]


class ViewTransaction(unittest.TestCase):
    def ordered(self, source, *steps):
        for step in steps:
            self.assertIn(step, source)
            source = source.split(step, 1)[1]

    def test_one_replay_then_freeze_selector_and_market_before_write(self):
        # Long market identities are literals. Excel can fail when asked to convert
        # these to formula text. A mixed range must still fail before publication.
        for module, name in [('EngineViewRead', 'SavedCells'), ('EngineWriter', 'RequireValuesOnly')]:
            with self.subTest(module=module):
                guard = procedure(module, name)
                self.assertNotIn('area.Formula', guard)
                self.ordered(guard, 'formulaState = area.HasFormula',
                             'If VarType(formulaState) <> vbBoolean Then Refuse',
                             'If formulaState Then Refuse', 'held = area.Value2')
        self.assertIn('IsExpression(held(r, c))', procedure('EngineViewRead', 'SavedCells'))
        entry = procedure('EngineRunner', 'RunEngine')
        self.ordered(entry, 'If product And mRequest = ENGINE_RUN_VIEW Then', 'RunProductView faultStage, faultCount',
                     'GoTo CleanExit')
        run = procedure('EngineRunner', 'RunProductView')
        self.ordered(run, 'EngineSheetRead_PrepareMarket(', 'EngineViewRead_Load ', 'EngineMarketRows_View ',
                     'DoEvents', 'CheckCancelled', 'HoldCalculation', 'EngineSheetRead_CheckMarket ',
                     'EngineViewRead_Check ', 'CheckCancelled', 'EngineWriter_Open ENGINE_RUN_VIEW, True',
                     'EngineWriter_Commit(ENGINE_RUN_VIEW, ledgers, key, faultStage, faultCount)')
        self.assertNotIn('DoEvents', run.split('HoldCalculation')[1])
        for marker in ('EngineMarket_Start', 'EngineMarket_Advance', 'Application.Calculation', 'ComputeView '):
            self.assertNotIn(marker, run)
        self.assertEqual(run.count('EngineMarketRows_View '), 1)
        self.assertEqual(tuple(layout.HEADERS), tuple(VIEW))

    def test_only_the_view_writes_its_key_and_no_base_or_market_slots(self):
        self.assertIn('mView = (product And runKind = ENGINE_RUN_VIEW)', procedure('EngineWriter', 'EngineWriter_Open'))
        self.assertIn('Or mView', procedure('EngineWriter', 'HasContext'))
        self.assertIn('EngineSheetRead_DirectArea("Engine_ViewContext", "Path_Ledger", "$K$3:$N$3")',
                      procedure('EngineWriter', 'NamedContext'))
        for method in ('EngineWriter_Open', 'EngineWriter_Commit', 'RestorePrior'):
            code = procedure('EngineWriter', method)
            self.assertIn('If mBaseWrite Then', code)
            self.assertNotIn('If mProduct And Not mMarket And Not mView Then', code)
            self.assertNotIn('If mProduct And Not mMarket Then', code)
        destinations = procedure('EngineWriter', 'RequireDestinations')
        self.assertIn('EngineSheetRead_Owns(ContextArea(), "Path_Ledger")', destinations)
        self.assertIn('EngineViewRead_Area(LedgerLabel(mFirst))', destinations)
        self.assertIn('If HasContext() And Not mView Then PrepareSheet', procedure('EngineWriter', 'PrepareSheets'))

    def test_annual_values_read_back_before_the_key_in_both_directions(self):
        commit = procedure('EngineWriter', 'EngineWriter_Commit')
        self.ordered(commit, 'ViewBlock(ledgers, context)', 'PrepareSheets', 'ClearContext',
                     'RequireBlock LedgerArea(k), ledgers(k)', 'RequireDestinations', 'ContextArea().Value2 = context',
                     'EngineViewRead_Refresh', 'RequireBlock ContextArea(), context', 'RequireViewSelection context',
                     'EngineViewRead_Status() <> expected')
        restore = procedure('EngineWriter', 'RestorePrior')
        self.ordered(restore, 'ClearContext', 'LedgerArea(k).Value2 = mPrior(k)', 'If mView Then RequirePrior k',
                     'ContextArea().Value2 = mPriorContext', 'RequireBlock ContextArea(), mPriorContext',
                     'Cleared:', 'ClearContext', 'EngineViewRead_Refresh', 'RequireViewCleared')
        self.assertIn('EngineViewRead_Status()', procedure('EngineWriter', 'RequireViewCleared'))

    def test_preflight_counts_signed_zeros_and_refuses_bad_shapes(self):
        block = procedure('EngineWriter', 'ViewBlock')
        for term in ('ReportBits 1#, words', '125', 'vbDouble', 'ReportNumber(', 'ZeroNotice(zeros, zeroPlaces)',
                     'Path_Ledger!', 'EngineMarketRows_ValidateView'):
            self.assertIn(term, block)
        checks = procedure('EngineMarketRows', 'EngineMarketRows_ValidateView')
        self.assertIn('ViewIdentity ', checks)
        self.assertIn('ViewNumber(', checks)
        self.assertIn('SameSavedAmount(', checks)
        self.assertIn('Invalid short flag.', checks)

    def test_either_standalone_report_returns_before_base_destinations(self) -> None:
        """Each non-base report must finish its own checks and stop before touching base sheets."""
        self.ordered(procedure('EngineWriter', 'RequireDestinations'),
                     'If mCompare Then', 'EngineCompare_Destination()', 'Exit Sub',
                     'If mView Then', 'EngineViewRead_Area(', 'Exit Sub',
                     'If mMarket Then', 'Exit Sub', 'RequireStateNames')

    def test_disabled_path_sheet_refuses_before_any_transaction(self):
        """Check the path dependencies even on the shared manual and single-workbook preflight routes."""
        reader = procedure('EngineSheetRead', 'EngineSheetRead_Refresh')
        self.ordered(reader, 'If EngineSheetRead_Alone()', 'If product Then', 'RefreshReports False',
                     'Application.Calculate', 'Exit Sub', 'If Not product Then', 'Exit Sub', 'RefreshReports reports')
        report = procedure('EngineSheetRead', 'RefreshReports')
        self.assertIn('EngineViewRead_Refresh False', report)
        view = procedure('EngineViewRead', 'EngineViewRead_Refresh')
        self.ordered(view, 'Optional ByVal refresh As Boolean = True', 'EngineViewRead_Area("Engine_ViewStatus")',
                     'If Not area.Worksheet.EnableCalculation Then Refuse',
                     'If Not IsExpression(area.Formula) Then Refuse', 'If refresh Then area.Worksheet.Calculate')
        self.assertNotIn('On Error Resume Next', report + view)
        self.assertNotIn('.EnableCalculation =', report + view)
        self.ordered(procedure('EngineRunner', 'RunEngine'), 'EngineSheetRead_Refresh product, False',
                     'EngineWriter_Open mRequest', 'EngineWriter_Commit(')
        self.ordered(procedure('EngineSheetRead', 'EngineSheetRead_PrepareMarket'), 'EngineSheetRead_RefreshMarket',
                     'ReadMarketValues')
        self.assertIn('EngineSheetRead_Refresh True, True', procedure('EngineSheetRead', 'EngineSheetRead_RefreshMarket'))
