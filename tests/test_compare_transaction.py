"""Independent phase boundaries for the integrated plan and conversion calculation."""
from pathlib import Path
import unittest

ENGINE = Path(__file__).resolve().parents[1] / 'tools/vba/engine'


class CompareTransaction(unittest.TestCase):
    def setUp(self) -> None:
        """Inspect the product sources as packaged, never the instrumented harness."""
        self.reader = (ENGINE / 'EngineSheetRead.bas').read_text()
        self.writer = (ENGINE / 'EngineWriter.bas').read_text()
        self.runner = (ENGINE / 'EngineRunner.bas').read_text()
        self.compare = (ENGINE / 'EngineCompare.bas').read_text()

    def test_market_block_is_current_before_start(self) -> None:
        """A raw cell mutation revokes any plan, including during the last load."""
        body = self.reader.split('Public Function EngineSheetRead_PrepareMarket(', 1)[1].split('Rejected:', 1)[0]
        self.assertGreater(body.index('EnginePlan_LoadMarket'), body.index('EngineInputs_PutNumber'))

    def test_compare_has_an_independent_write(self) -> None:
        """Ledger 8 owns its seven chunks. No comparison branch writes base metadata."""
        self.assertIn('EngineCompare_Stored("Engine_ConversionContext")', self.writer)
        self.assertIn('mFirst = 8\n            mLast = 8', self.writer)
        self.assertIn('EngineCompare_Destination()', self.writer)
        self.assertEqual(self.writer.count('If mBaseWrite Then\n        StateArea().ClearContents'), 2)
        self.assertIn('mBaseWrite = (product And runKind = ENGINE_RUN_BASE)', self.writer)
        self.assertIn('Engine_ConversionStatus', self.reader)

    def test_claim_is_always_for_the_whole_plan(self) -> None:
        """The test-only compare offset selects a phase without ever claiming its own run."""
        self.assertNotIn('Claim(ENGINE_RUN_COMPARE)', self.runner)
        self.assertIn('EngineRunner_LastPhases = "base=" & mBasePhase & ";compare=" & mComparePhase', self.runner)
        self.assertIn('Case 3', self.runner.split('Public Sub EngineTest_Run', 1)[1].split('End Sub')[0])
        self.assertIn('EngineWriter_BaseCurrent(context)', self.runner)

    def test_live_comparison_is_checked_after_yield(self) -> None:
        """All inputs are rechecked after the last interruption point and before the first write."""
        body = self.runner.split('Private Sub RunComparison(', 1)[1].split('End Sub', 1)[0]
        self.assertLess(body.index('EngineCompare_Block('), body.rindex('DoEvents'))
        self.assertLess(body.rindex('DoEvents'), body.index('EngineCompare_RequireCurrent context, baseContext'))
        self.assertLess(body.index('EngineCompare_RequireCurrent context, baseContext'), body.index('EngineWriter_Commit('))
        self.assertIn('EngineRunner_CompareCheckpoint', self.compare)

    def test_status_has_a_live_formula_and_unknown_kind_is_refused(self) -> None:
        """A literal 'current' must never authorize reading or publishing a comparison."""
        body = self.reader.split('Public Function EngineSheetRead_Status(', 1)[1].split('End Function', 1)[0]
        self.assertIn('If Not FormulaEntry(area.Formula) Then Refuse', body)
        self.assertIn('Case ENGINE_RUN_MARKET', body)
        self.assertIn('Case Else', body)
        self.assertIn('Refuse "Unknown result status."', body)
        self.assertIn('status = EngineSheetRead_Status(ENGINE_RUN_COMPARE)', self.compare)

    def test_post_write_formula_cannot_publish_an_obsolete_price(self) -> None:
        """An input formula may depend on a newly written result. Inspect the actual inputs again."""
        body = self.writer.split('Public Function EngineWriter_Commit(', 1)[1].split('End Function', 1)[0]
        paid = body.index('ContextArea().Value2 = context')
        self.assertLess(body.index('compareBase = EngineSheetRead_LiveContext()'), paid)
        refreshed = body.index('EngineSheetRead_Refresh mProduct, True', paid)
        self.assertLess(refreshed, body.index('EngineCompare_RequireCurrent context, compareBase', refreshed))
        self.assertLess(body.index('EngineCompare_RequireCurrent context, compareBase', refreshed),
                        body.index('EngineWriter_Commit = RestoreSheets()'))
