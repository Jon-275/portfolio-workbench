"""Market writes share the tested protection and rollback path without touching base summary cells."""
from pathlib import Path
import re
import unittest

ENGINE = Path(__file__).resolve().parents[1] / 'tools/vba/engine'


class MarketTransaction(unittest.TestCase):
    def setUp(self) -> None:
        """Read the packaged writer, excluding disposable harness instrumentation."""
        self.writer = (ENGINE / 'EngineWriter.bas').read_text(encoding='ascii')

    def section(self, name: str) -> str:
        """Only accept checks in the named routine."""
        body = re.search(rf'^(?:Public|Private) (?:Sub|Function) {name}\(.*?^End ', self.writer, re.M | re.S)
        self.assertIsNotNone(body, name)
        return body[0]

    def test_product_slots_use_direct_ranges(self) -> None:
        """Six distinct rectangles and one final scalar belong to the product market write."""
        labels = self.section('MarketLabel')
        for index, suffix in enumerate(('Trials', 'IDs', 'Header', 'Details', 'Paths', 'PathIDs'), 1):
            self.assertIn(f'Case {index}\n            MarketLabel = "Engine_Out_Market{suffix}"', labels)
        self.assertIn('EngineSheetRead_DirectArea("Engine_MarketContext", "Risk_Data", "$Z$8")',
                      self.section('NamedContext'))
        opened = self.section('EngineWriter_Open')
        self.assertIn('mMarket = (product And runKind = ENGINE_RUN_MARKET)', opened)
        self.assertIn('mFirst = 1\n                mLast = 6', opened)
        self.assertIn('EngineSheetRead_MarketArea(LedgerLabel(k))', opened)
        self.assertIn('RequireValuesOnly ContextArea()', opened)
        self.assertIn('EngineSheetRead_MarketArea(LedgerLabel(k))', self.section('RequireDestinations'))

    def test_restore_never_rewrites_the_base_summary(self) -> None:
        """One clear, all six readbacks, then one commit or a verified recovery."""
        for name in ('RestorePrior', 'EngineWriter_Commit'):
            body = self.section(name)
            self.assertIn('If mBaseWrite Then\n        StateArea().ClearContents', body)
            self.assertLess(body.index('ClearContext'), body.index('LedgerArea(k).Value2 ='))
            self.assertLess(body.index('LedgerArea(k).Value2 ='), body.index('ContextArea().Value2 ='))
            self.assertLess(body.index('ContextArea().Value2 ='), body.index('EngineSheetRead_RefreshMarket'))
        self.assertIn('RequireMarketCleared', self.section('RestorePrior'))
        self.assertIn('RequireCurrentMarket context', self.section('EngineWriter_Commit'))

    def test_preflight_numbers_and_context(self) -> None:
        """Validate all blocks before opening any sheet for writes."""
        preflight = self.section('EngineWriter_MarketBlocks')
        self.assertIn('RequireRankIDs ledgers(4), ledgers(6)', preflight)
        identifiers = self.section('RequireRankIDs')
        self.assertIn('EngineMarket_RankedID(k)', identifiers)
        self.assertIn('details(k + 3, 1)', identifiers)
        self.assertIn('audits(k, 1)', identifiers)
        self.assertIn('ReportBits 1#, words', preflight)
        self.assertIn('ReportNumber(', preflight)
        self.assertIn('ZeroNotice(zeros, zeroPlaces)', preflight)
        self.assertIn('EngineSheetRead_Matches', self.section('RequireCurrentMarket'))
        self.assertIn('EngineSheetRead_Status(ENGINE_RUN_BASE)', self.section('RequireCurrentMarket'))

    def test_other_reports_use_the_same_number_boundary(self) -> None:
        """Require the same byte layout and zero accounting before non-base output."""
        body = self.section('EngineWriter_Number')
        self.assertIn('ReportBits 1#, words', body)
        self.assertIn('ReportNumber(value, place, zeros, zeroPlaces)', body)

    def test_direct_commit_cannot_skip_preflight(self) -> None:
        """Rebind each cached sheet, validate signed and unsupported values, then prepare the write."""
        commit = self.section('EngineWriter_Commit')
        opening = commit.index('PrepareSheets')
        self.assertLess(commit.index('EngineWriter_MarketBlocks(ledgers'), opening)
        self.assertLess(commit.index('RequireDestinations'), opening)
        checks = self.section('RequireDestinations')
        self.assertIn('EngineSheetRead_Owns(ContextArea(), "Risk_Data")', checks)
        self.assertIn('EngineSheetRead_Owns(LedgerArea(k), MarketSheet(k))', checks)
        body = self.section('EngineWriter_MarketBlocks')
        self.assertLess(body.index('MarketPlace(k, r, c)'), body.index('ReportNumber('))
        self.assertIn('If exponentBits = 2047 Or', body)


class MarketRun(unittest.TestCase):
    def test_market_gate_closes_after_the_last_yield(self) -> None:
        """All paths and audits finish and the household is revalidated before any publication."""
        source = (ENGINE / 'EngineRunner.bas').read_text(encoding='ascii')
        entry = source.split('Private Sub RunEngine(', 1)[1]
        self.assertIn('If product And mRequest = ENGINE_RUN_MARKET Then', entry)
        self.assertIn('RunProductMarket faultStage, faultCount', entry)
        body = source.split('Private Sub RunProductMarket(', 1)[1].split('End Sub', 1)[0]
        pos = 0
        for call in ('EngineSheetRead_PrepareMarket(', 'EngineMarket_Start ', 'EngineMarket_Advance()',
                     'YieldMarket', 'EngineMarketNotice_Unwritten()', 'HoldCalculation',
                     'EngineSheetRead_CheckMarket ', 'EngineMarketRows_Build ', 'EngineWriter_Open ',
                     'EngineWriter_Commit('):
            pos = body.index(call, pos) + len(call)
        self.assertLess(body.index('YieldMarket tick, done, total, True'), body.index('faultCount = total + 1'))
        self.assertNotIn('DoEvents', body.split('HoldCalculation')[1])
        self.assertIn('EngineMarket_Reset', entry.split('CleanExit:', 1)[1])
