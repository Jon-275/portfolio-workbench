"""K8a. Check per-request state, signed ties and the first request in a fresh process."""
from __future__ import annotations

from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import conversion_isolation as isolation
import conversion_state
import engine_conversion_fixture as fixture
import engine_parity as parity


class Offline(unittest.TestCase):
    def test_conversion_call_tree_state(self) -> None:
        """Require the audited module inventory even when no spreadsheet host is installed."""
        self.assertEqual(conversion_state.check(parity.loader_sources()), (223, 215))

    def test_state_drift_fails_by_name(self) -> None:
        """A new persistent value or a missing assignment must not pass a count-only scan."""
        modules = parity.loader_sources()
        for module, old, new, expected in (
            ('EngineMath', 'Option Explicit', 'Option Explicit\nPrivate mPrior As Double', 'mPrior'),
            ('EngineWalk', 'Private mPending As Boolean', 'Private mRetained As Boolean', 'mRetained'),
            ('EngineFunding', '    mSettlement = SETTLEMENT_NONE',
             '    Dim mSettlement As Long\n    mSettlement = SETTLEMENT_NONE', 'mSettlement'),
            ('ParityFunding', '    EngineWalk_UseTable False',
             '    EngineWalk_UseTable False\n    EngineWalk_UseTable True', 'UseTable'),
            ('EngineWalk', '    mTable = useTable', '    mTable = useTable\n    mTable = True', 'mTable'),
            ('EngineQuote', '        mOut(k) = 0', '        mOut(k) = 2', 'mOut'),
            ('EngineConversion', 'Option Explicit', 'Option Explicit\nDim mStale() As Double', 'mStale'),
            ('EngineConversion', '    ended = PriceOne', '    Static mLast As Double\n    ended = PriceOne', 'mLast'),
            ('EngineQuote', '    SplitValues mSplitSeal', "    ' SplitValues mSplitSeal", 'mSplitSeal'),
            ('EngineQuote', '    rates(k) = values', '    unused(k) = values', 'mOrdRate'),
            ('EngineQuote', 'ByRef itemCount As Long', 'ByVal itemCount As Long', 'itemCount'),
            ('EngineWalk', '    mPending = False', "    ' mPending = False", 'mPending'),
            ('EngineFunding', '    mSettlement = SETTLEMENT_NONE', "    ' mSettlement = SETTLEMENT_NONE", 'mSettlement'),
            ('EngineFunding', '    mEarlier(k) = 0', '    mEarlier(k) = 1', 'mEarlier'),
            ('EngineConversion', '    EngineQuote_Load v, UBound(v)', '', 'EngineQuote_Load'),
            ('ParityFunding', '    EngineWalk_UseTable False', '    EngineWalk_UseTable True', 'UseTable'),
            ('EngineWalk', '    mTable = useTable', '    mTable = True', 'mTable'),
            ('EngineWalk', '    EngineLegal_Reset mMandatory, mCapacity', '', 'EngineLegal_Reset'),
            ('EngineSchedule', '    mUsed = SLOT_ONE', '    mUsed = mUsed', 'mUsed'),
            ('EngineConversion', '    ended = PriceOne', '    stats(1, 1) = EngineFacts.mFact(1, 1)\n    ended = PriceOne',
             'EngineFacts.mfact outside the reviewed state'),
        ):
            with self.subTest(module=module, expected=expected):
                self.assertIn(old, modules[module])
                with self.assertRaisesRegex(ValueError, expected):
                    conversion_state.check({**modules, module: modules[module].replace(old, new)})

        # SetupProjection turns replay off. No later caller, including a transitive
        # loader or a helper installed in the disposable profile, may switch it.
        for module, anchor in (('ParityFunding', '    LoadProjection folderName, "record", False'),
                               ('ParityLoader', '    EngineInputs_Clear')):
            self.assertIn(anchor, modules[module])
            changed = {**modules, module: modules[module].replace(anchor, anchor + '\n    EngineWalk_UseTable True', 1)}
            with self.subTest(module=module, mode='original'), self.assertRaisesRegex(ValueError, 'UseTable'):
                conversion_state.check(changed)
            with self.subTest(module=module, mode='fresh'), self.assertRaisesRegex(ValueError, 'UseTable'):
                conversion_state.check_fresh(isolation.sources(changed))

        patched = isolation.sources(modules)
        anchor = '        Standalone f, folderName, 1'
        self.assertEqual(patched['ParityConversion'].count(anchor), 1)
        patched['ParityConversion'] = patched['ParityConversion'].replace(
            anchor, '        EngineWalk_UseTable True\n' + anchor)
        with self.assertRaisesRegex(ValueError, 'UseTable'):
            conversion_state.check_fresh(patched)

    def test_disposable_harness(self) -> None:
        """Keep fresh solves independent of projection or a previous pricing operation."""
        original = parity.loader_sources()
        patched = isolation.sources(original)
        self.assertEqual([k for k in original if original[k] != patched[k]], ['ParityConversion'])
        probe = patched['ParityConversion']
        branch = probe.split(isolation.ANCHOR)[0].split('ElseIf lines(1) = "one-request" Then')[1]
        self.assertIn('Standalone f, folderName, 1', branch)
        self.assertEqual([line.strip() for line in branch.splitlines() if line.strip()], [
            'If counted <> 1 Then Refuse "Expected only one request."',
            'ParityFunding_LoadRecord folderName', 'mExample = 1', 'Standalone f, folderName, 1'])
        conversion_state.check_fresh(patched)
        bad = patched['ParityFunding'].replace('    LoadProjection folderName, "record", False',
                                              '    EngineQuote_Load v, UBound(v)')
        with self.assertRaisesRegex(ValueError, 'enginequote_load'):
            conversion_state.check_fresh({**patched, 'ParityFunding': bad})
        from vba_lint import lint_module
        from vba_modules import HARNESS

        module, = (m for m in HARNESS if m.name == 'ParityConversion')
        self.assertEqual(lint_module(module, probe), [])
        solo = probe.split('Private Sub Standalone(')[1].split('End Sub')[0]
        self.assertEqual(solo.count('EngineConversion_SolveOne '), 1)
        self.assertNotIn('EngineKernel_Project', solo)
        self.assertNotIn('EngineConversion_Run', solo)
        for anchor in ('', isolation.ANCHOR * 2):
            with self.assertRaisesRegex(ValueError, 'anchor'):
                isolation.sources({**original, 'ParityConversion': original['ParityConversion'].replace(
                    isolation.ANCHOR, anchor)})

    def test_independent_transport_and_false_greens(self) -> None:
        """Challenge both zero signs, suppressed cells, stats and the exact fresh comparison."""
        from unittest.mock import patch

        with (TemporaryDirectory() as scratch, patch.object(isolation, 'prepare', return_value={}),
              patch.object(fixture.quote, 'tools_tree', return_value='a' * 40),
              patch.object(parity, 'calc_required', return_value=True),
              patch.object(parity, 'create_profile', return_value=parity.Outcome('done', 120.01)),
              patch.object(parity, 'install_profile', side_effect=AssertionError('late installation')),
              self.assertRaisesRegex(AssertionError, 'timeout')):
            isolation.run(self, Path(scratch))

        with TemporaryDirectory() as scratch:
            folder = Path(scratch).resolve()
            expected = isolation.prepare(folder)
            self.assertEqual(len(expected), 15015)
            for n, sign in ((2, -0.), (3, 0.)):
                path = folder / 'alone' / str(n)
                self.assertEqual(fixture.io.read_values(path / 'settings.txt')[5].hex(), (-0.).hex())
                self.assertEqual(expected[n, 8, 1, 1].hex(), (-0.).hex())
                for j in (5, 6):
                    self.assertEqual(expected[n, 0, 54, j].hex(), sign.hex())
            fresh = {row: isolation.single(expected, row) for row in isolation.ROWS}
            self.assertEqual([len(values) for values in fresh.values()], [194] * 3)
            self.assertEqual([values[1, 5, row, 1] for row, values in fresh.items()], [0., 125000., 12345.67])
            for row in isolation.ROWS:
                path = folder / str(row)
                self.assertEqual(fixture.io.read_values(path / 'solo.txt'), [row, expected[1, 0, row, 1]])
                self.assertFalse((path / 'settings.txt').exists())
                self.assertEqual((path / 'opening.txt').read_bytes(), (folder / 'alone/1/opening.txt').read_bytes())
            isolation.verify(expected, fresh)
            for key, value in (((3, 0, 54, 5), -0.), ((2, 0, 54, 6), 0.), ((3, 8, 1, 1), 0.),
                               ((1, 5, 12, 20), 0.), ((1, 6, 16, 2), 0.), ((1, 5, 1, 1), -0.)):
                with self.subTest(key=key), self.assertRaises(AssertionError):
                    isolation.verify({**expected, key: value}, fresh)
            for changed in ({}, {1: fresh[26]}, {1: {**fresh[1], (1, 5, 1, 1): -0.}},
                            {53: {**fresh[53], (1, 6, 53, 1): 2.}}, {26: {**fresh[26], (1, 36, 3, 1): 1.}}):
                with self.assertRaises(AssertionError):
                    isolation.verify(expected, {**fresh, **changed} if changed else {})


class InCalc(unittest.TestCase):
    def test_conversion_signed_tie_and_fresh_requests(self) -> None:
        """Compare real isolated solves in four new macro processes, with no previous host data."""
        with TemporaryDirectory(prefix='conversion-isolation-') as scratch:
            isolation.run(self, Path(scratch).resolve())


if __name__ == '__main__':
    unittest.main()
