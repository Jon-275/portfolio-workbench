"""Base transaction invariants shared by normal, review and interrupted runs."""

from pathlib import Path
import unittest

import engine_context

ENGINE = Path(__file__).resolve().parents[1] / 'tools/vba/engine'


class BaseTransaction(unittest.TestCase):
    def setUp(self) -> None:
        self.runner = (ENGINE / 'EngineRunner.bas').read_text(encoding='ascii')
        self.writer = (ENGINE / 'EngineWriter.bas').read_text(encoding='ascii')

    def ordered(self, source: str, *steps: str) -> None:
        for step in steps:
            self.assertIn(step, source, step)
            source = source.split(step, 1)[1]

    def test_product_never_uses_the_fixture_market_or_synthetic_ledger(self) -> None:
        self.ordered(self.runner, 'Private Sub RunEngine(', 'EngineSheetRead_IsFixture()', 'If product Then',
                     'If mRequest <> ENGINE_RUN_BASE Then Refuse', 'DoEvents', 'CheckCancelled',
                     'EngineSheetRead_PrepareBase()', 'EngineWriter_Open mRequest, product',
                     'EngineKernel_Project(years, False, rates)', 'EngineWriter_BaseBlocks(ledgers)',
                     'EngineSheetRead_Matches(EngineSheetRead_LiveContext(), context)',
                     'EngineWriter_Commit(', 'ENGINE_OUTCOME_REVIEW')
        self.ordered(self.writer, 'Public Sub EngineWriter_Open', 'mLast = ENGINE_BASE_LAST',
                     'If Not mProduct Then mLast = ENGINE_FIXTURE_LAST')

    def test_all_metadata_names_match_the_worksheet(self) -> None:
        for row, name in enumerate(engine_context.STORED, 6):
            self.assertEqual(engine_context.CELLS[name], f'B{row}')
            self.assertIn(f'RequireStateCell "{name}", {row}', self.writer)
        self.assertIn('Range("B6:B10")', self.writer)
        self.ordered(self.writer, 'Private Function ReportMetadata(', 'EngineKernel_Posted() + 1',
                     'FUNDING_DETAIL_YEAR', 'FUNDING_DETAIL_REVIEW_RULE',
                     'PROJECTION_PRIMARY_AGE', 'PROJECTION_PRIMARY_AGE')

    def test_commit_and_recovery_read_back_state(self) -> None:
        self.ordered(self.writer, 'Public Function EngineWriter_Commit(', 'ClearContext',
                     'LedgerArea(k).ClearContents', 'LedgerArea(k).Value2 = ledgers(k)',
                     'StateArea().Value2 = metadata', 'RequireBlock StateArea(), metadata',
                     'ContextArea().Value2 = context', 'Application.Calculate',
                     'EngineSheetRead_Matches(EngineSheetRead_LiveContext(), context)',
                     'EngineSheetRead_Status(mRunKind) <> expected', 'RestorePrior(faultStage)')
        self.ordered(self.writer, 'Private Function RestorePrior(', 'StateArea().Value2 = mPriorState',
                     'ContextArea().Value2 = mPriorContext', 'RequireBlock StateArea(), mPriorState',
                     'EngineSheetRead_Matches(ContextArea().Value2, mPriorContext)')

    def test_names_are_bound_once_and_checked_at_publication(self) -> None:
        self.ordered(self.writer, 'Public Sub EngineWriter_Open(', 'Set mAreas(k) =',
                     'held = LedgerArea(k).Value2', 'Set mStored =', 'mPriorContext = ContextArea().Value2')
        self.ordered(self.writer, 'Private Function LedgerArea(', 'Set LedgerArea = mAreas(ledgerIndex)',
                     'Private Function ContextArea()', 'Set ContextArea = mStored')
        self.ordered(self.writer, 'Public Function EngineWriter_Commit(', 'RequireDestinations',
                     'ContextArea().Value2 = context', 'Application.Calculate', 'RequireDestinations')
        self.ordered(self.writer, 'Private Function RestorePrior(', 'ClearContext', 'LedgerArea(k).ClearContents',
                     'RequireDestinations', 'ContextArea().Value2 = mPriorContext')
        self.ordered(self.writer, 'Public Function EngineWriter_Commit(', 'written + 2 = faultCount',
                     'If faultStage = ENGINE_FAULT_ABANDON Then ClearContext', 'Refuse "Injected fault:')

    def test_ci_runs_the_transaction_contract(self) -> None:
        workflow = (ENGINE.parents[2] / '.github/workflows/workbook-checks.yml').read_text()
        self.assertIn("\n          python -m unittest discover -s tests -p 'test_base_transaction.py'\n", workflow)

    def test_no_private_helper_shadows_a_public_call_in_the_packaged_project(self) -> None:
        import re

        names = {'public': set(), 'private': set()}
        for module in ENGINE.glob('*.bas'):
            text = module.read_text(encoding='ascii').lower()
            for scope, name in re.findall(r'^(public|private) (?:sub|function) (\w+)\(', text, re.M):
                names[scope].add(name)
        self.assertIn('lookup', names['public'])
        self.assertFalse(names['public'] & names['private'], names['public'] & names['private'])

    def test_only_the_byte_copy_changes_on_the_disposable_calc_host(self) -> None:
        import calc_binary

        self.assertEqual(self.writer.count('LSet '), 1)
        self.assertEqual(self.writer.count(calc_binary.NATIVE), 1)
        self.assertNotIn('CreateUnoService', self.writer)
        self.assertEqual(calc_binary.translated(self.writer).replace(calc_binary.CALC, calc_binary.NATIVE), self.writer)
        for mutant in (self.writer.replace('LSet words', 'LSet other'), self.writer + calc_binary.NATIVE,
                       self.writer + '\n    LSet extra = value'):
            with self.assertRaises(ValueError):
                calc_binary.translated(mutant)
