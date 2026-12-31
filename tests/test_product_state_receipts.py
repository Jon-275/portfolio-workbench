"""Acceptance needs real CP3 captures. Run ReceiptControls separately for offline mutations."""
from __future__ import annotations

import os
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile, ZipInfo

import conversion_transaction as compare
import conversion_transaction_flags as flags
import engine_candidate_workbook as candidate
from market_matrix_receipts import HOST
import market_transaction as market
import product_state_receipts as receipts
from workbook_formulas import Cell


class ProductStateReceipts(unittest.TestCase):
    """A missing release capture cannot turn this test green."""

    def test_reconcile(self) -> None:
        root = os.environ.get('ENGINE_STATE_RECEIPTS')
        self.assertTrue(root, 'Set ENGINE_STATE_RECEIPTS to the complete product receipt root.')
        reader = os.environ.get('ENGINE_READER_EVIDENCE')
        import devloop_product_union as union
        book = candidate.candidate(build=False)
        with union.verified(Path(root), book):
            result = receipts.verify(book, Path(root), Path(reader) if reader else None)
        self.assertEqual(result, {'base': 28, 'market': 15, 'comparison': 26, 'view': 25, 'reader': 62,
                                  'native-base': 12, 'native-actions': 20, 'visible': 17,
                                  'flags': 6, 'native-flags': 6})


class ReceiptControls(unittest.TestCase):
    """Small falsifiers for the joins between independently verified sessions."""

    def setUp(self) -> None:
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)

    def profile(self, folder: Path, name: str) -> Path:
        """Simulate the approved Calc installation populating a profile after its first launch."""
        receipts.regenerate(folder, name)
        stamp = folder / 'user/extensions/buildid'
        stamp.parent.mkdir()
        stamp.write_bytes(HOST.split()[-1].encode('ascii'))
        return stamp

    def test_calc_profile_must_record_the_measured_build(self) -> None:
        """Reject a foreign host even with the correct driver, steps and workbook."""
        folder = self.root / 'profile'
        stamp = self.profile(folder, 'visible')
        receipts.check_driver(folder, 'visible')
        for value in (b'', b'0' * 40, stamp.read_bytes() + b'0', None):
            if value is None:
                stamp.unlink()
            else:
                stamp.write_bytes(value)
            with self.subTest(value=value), self.assertRaisesRegex(ValueError, 'Calc build'):
                receipts.check_driver(folder, 'visible')

    def test_partition_and_identity(self) -> None:
        receipts.inventory()
        with patch.object(market, 'STEPS', (*market.STEPS[:-1], market.STEPS[0])):
            with self.assertRaisesRegex(ValueError, 'market'):
                receipts.inventory()
        with patch.object(compare, 'STEPS', compare.STEPS[:-1]):
            with self.assertRaisesRegex(ValueError, 'comparison'):
                receipts.inventory()

    def test_sources_edited_package_bytes_except_archive_times(self) -> None:
        def archive(tag: str, value: bytes, second: int) -> Path:
            path = self.root / (tag + '.xlsm')
            with ZipFile(path, 'w') as out:
                out.writestr(ZipInfo('xl/vbaProject.bin', (2026, 1, 1, 3, 4, second)), value)
            return path

        first = archive('expected', b'vba', 0)
        receipts.same_parts(first, archive('valid', b'vba', 2))
        with self.assertRaisesRegex(ValueError, 'vbaProject'):
            receipts.same_parts(first, archive('changed', b'VBA', 2))

    def test_copied_script_missing_stop_and_false_saves(self) -> None:
        def put(name: str, text: str) -> None:
            (self.root / (name + '.txt')).write_text(text + '\n', encoding='ascii')

        put('commands', 'plan.xlsm\nsave first.xlsx')
        put('started', 'started')
        put('done', 'done')
        put('results', 'save first.xlsx -> automatic calculation True')

        def read() -> None:
            receipts.execution(self.root, 'plan.xlsm', ['save first.xlsx'])

        read()
        for name, value in [('commands', 'other.xlsm\nsave first.xlsx'), ('started', ''), ('done', 'failed'),
                            ('results', 'save first.xlsx -> automatic calculation False'),
                            ('results', ''), ('error', 'Calculation failed')]:
            path = self.root / (name + '.txt')
            original = path.read_bytes() if path.exists() else None
            put(name, value)
            with self.subTest(name=name), self.assertRaises(ValueError):
                read()
            if original is not None:
                path.write_bytes(original)

    def test_each_profile_is_the_one_its_commands_require(self) -> None:
        def install(name: str) -> Path:
            path = self.root / name
            self.profile(path, name)
            return path

        for name in ('base', 'market', 'comparison', 'reader'):
            receipts.check_driver(install(name), name)
        with self.assertRaisesRegex(ValueError, 'driver'):
            receipts.check_driver(self.root / 'comparison', 'market')
        driver = self.root / 'market/user/basic/Standard/EngineStateDriver.xba'
        driver.write_bytes(driver.read_bytes() + b'changed')
        with self.assertRaisesRegex(ValueError, 'driver'):
            receipts.check_driver(self.root / 'market', 'market')

    def test_sessions_agree_on_exact_key_but_own_their_clocks(self) -> None:
        cells = {('Engine_State', c + '14'): c for c in 'BCDEFGHI'}
        cells['Engine_State', 'B14'] = 'engine-context-v2|sample'
        cells.update({market.KEY: 'native-risk-v6|live', market.LIVE: 'native-risk-v6|live',
                      market.STAMP: 44000., ('Risk_Trials', 'B8'): 'native-risk-v6|live'})
        second = cells | {market.STAMP: 44001.}
        receipts.agree(cells, second)
        for key in [market.LIVE, market.KEY, ('Risk_Trials', 'B8'), ('Engine_State', 'I14')]:
            with self.subTest(key=key), self.assertRaises(ValueError):
                receipts.agree(cells, second | {key: second[key] + 'x'})
        stale = second | {key: 'native-risk-v6|prior' for key in [market.LIVE, market.KEY, ('Risk_Trials', 'B8')]}
        with self.assertRaises(ValueError):
            receipts.agree(cells, stale)

    def test_market_clock_matches_calc_decimal_rounding(self) -> None:
        """Mac and Linux Calc both save the decimal midpoint upward, without a tolerance."""
        live = {('Engine_State', c + '14'): c for c in 'BCDEFGHI'}
        live['Engine_State', 'B14'] = 'engine-context-v2|sample'
        live.update({market.LIVE: 'native-risk-v6|live', ('Risk_Data', 'Z1'): 'current',
                     ('Risk_Data', 'Z5'): 'current'})
        for clock, saved in ((46377.99129194444, 46377.9912919444),
                             (46377.99129194445, 46377.9912919445),
                             (46377.991291944454, 46377.9912919445),
                             (46000.12345678912, 46000.1234567891)):
            with self.subTest(clock=clock):
                result = receipts.saved_keys(live | {market.STAMP: clock}, path=False)
                expected = {market.STAMP: result[market.STAMP]}
                receipts.check_keys({market.STAMP: Cell(None, saved, 'n')}, expected)
                other = 46377.9912919444 if saved == 46377.9912919445 else 46377.9912919445
                with self.assertRaisesRegex(ValueError, 'Z7'):
                    receipts.check_keys({market.STAMP: Cell(None, other, 'n')}, expected)

    def test_saved_context_literals_and_formula_caches(self) -> None:
        live = {('Engine_State', c + '14'): c for c in 'BCDEFGHI'}
        live['Engine_State', 'B14'] = 'engine-context-v2|sample'
        live.update({market.LIVE: 'native-risk-v6|live', market.KEY: 'native-risk-v6|prior',
                     ('Risk_Data', 'Z1'): 'stale', ('Risk_Data', 'Z5'): 'incomplete',
                     ('Risk_Trials', 'B8'): 'native-risk-v6|prior', ('Path_Ledger', 'H3'): 'stale',
                     ('Path_Ledger', 'L3'): 'native-risk-v6|prior', market.STAMP: 46000.12345678912})
        for i in range(3):
            live['Risk_Data', f'Z{i + 12}'] = 1.
        expected = receipts.saved_keys(live, path=True)
        self.assertEqual([expected['Risk_Data', f'Z{i + 12}'] for i in range(3)], [(False, 1.)] * 3)
        self.assertEqual(expected['Path_Ledger', 'L3'], (False, live[market.KEY]))
        self.assertEqual(expected['Risk_Data', 'Z1'], (True, 'stale'))
        self.assertEqual(expected['Engine_State', 'I105'], (False, 'I'))
        self.assertEqual(expected['Engine_State', 'J105'], (False, ''.join(compare.segments(compare.DEFAULT))))
        self.assertEqual(expected[market.STAMP], (False, 46000.1234567891))
        cells = {key: Cell('SUM()' if formula else None, value, 'f' if formula else 's')
                 for key, (formula, value) in expected.items()}
        receipts.check_keys(cells, expected)
        for key in [market.KEY, ('Risk_Data', 'Z14'), ('Engine_State', 'J105'), ('Engine_State', 'I104'), ('Path_Ledger', 'L3')]:
            old = cells[key]
            for edit in [Cell(old.formula, 'other', old.kind), Cell(None if old.formula else 'A1', old.value, old.kind)]:
                with self.subTest(key=key), self.assertRaises(ValueError):
                    receipts.check_keys(cells | {key: edit}, expected)

    def test_reopen_requires_same_household_and_different_comparison(self) -> None:
        from unittest.mock import Mock

        def saved(amount: float, altered: bool = False) -> Mock:
            def cell(sheet: str, address: str) -> Cell:
                self.assertEqual(sheet, 'Engine_State')
                letter, row = address[0], int(address[1:])
                value = 'engine-context-v2|sample' if letter == 'B' else letter
                if altered and letter == 'G':
                    value += 'changed'
                if letter == 'J':
                    value = ''.join(compare.segments((0., amount, 250000.)))
                return Cell('A1' if row in (13, 104) else None, value, 's')
            book = Mock()
            book.cell.side_effect = cell
            return book

        expected = ('engine-context-v2|sample', 'C', 'D', 'E', 'F', 'G', 'H', 'I')
        with self.assertRaisesRegex(ValueError, 'candidate inputs'):
            receipts.native_keys(saved(0., True), saved(1235., True), expected)
        receipts.native_keys(saved(0.), saved(1235.), expected)
        for bad in [saved(1235., True), saved(0.), saved(1234.)]:
            with self.assertRaises(ValueError):
                receipts.native_keys(saved(0.), bad, expected)

    def test_required_lanes_and_all_four_reader_groups(self) -> None:
        source = self.root / candidate.NAME
        source.write_bytes(b'source')
        groups = [self.root / 'reader' / f'group-{i}' for i in range(4)]
        for path in [self.root / name for name in receipts.inventory()] + groups[:3]:
            path.mkdir(parents=True)
        with self.assertRaisesRegex(ValueError, 'Distinct'):
            receipts.verify(source, self.root)
        groups[3].symlink_to(groups[1])
        with self.assertRaisesRegex(ValueError, 'Distinct'):
            receipts.verify(source, self.root)
        groups[3].unlink()
        groups[3].mkdir()
        for group in groups:
            self.profile(group / 'profile', 'reader')
        with patch.object(candidate, 'candidate', return_value=source), patch.object(
                receipts, 'native_sessions') as native, patch.object(receipts, 'calc_sessions') as calc, patch.object(
                receipts.readers, 'collect', return_value={'probes': 48, 'unmatched': 0}) as collect:
            with self.assertRaisesRegex(ValueError, 'reader'):
                receipts.verify(source, self.root)
            collect.assert_called_once_with(source, groups)
            calc.assert_not_called()
            collect.return_value = {'probes': 62, 'unmatched': 0}
            native.reset_mock()
            with patch.object(receipts, 'comparison_sessions', return_value={'visible': 17, 'flags': 6,
                                                                            'native-flags': 6}) as extra:
                result = receipts.verify(source, self.root)
                extra.assert_called_once_with(source, self.root)
                self.assertEqual(result['visible'], 17)
            native.assert_called_once_with(source, self.root)
            calc.assert_called_once_with(source, self.root)
            calc.side_effect = lambda *_: source.write_bytes(b'changed')
            with patch.object(receipts, 'comparison_sessions', return_value={}), self.assertRaisesRegex(
                    ValueError, 'changed'):
                receipts.verify(source, self.root)

    def test_visible_and_logical_captures_cannot_be_aliased_or_dropped(self) -> None:
        with self.assertRaisesRegex(ValueError, 'case'):
            receipts.comparison_folders(self.root)
        for lane, names in receipts.COMPARISONS.items():
            for name in names:
                (self.root / lane / name).mkdir(parents=True)
        self.assertEqual(len(receipts.comparison_folders(self.root)), 26)
        path = self.root / 'native-flags/B21-true'
        path.rmdir()
        path.symlink_to(self.root / 'flags/B21-true')
        with self.assertRaisesRegex(ValueError, 'case'):
            receipts.comparison_folders(self.root)
        path.unlink()
        path.mkdir()
        (self.root / 'visible/extra').mkdir()
        with self.assertRaisesRegex(ValueError, 'case'):
            receipts.comparison_folders(self.root)

    def test_excel_logicals_have_a_distinct_result_for_each_input(self) -> None:
        plan = self.root / 'plan.xlsm'
        plan.write_bytes(b'private fixture')
        script = self.root / 'read.applescript'
        script.write_text(flags.reader(flags.native.SCRIPT.read_text()))
        output = self.root / 'verified.json'
        for name, (address, value) in flags.CASES.items():
            valid = dict(case=name, host='Excel', candidate='source', plan=flags.native.digest(plan),
                         build='16.1.2', result='done|complete', observed=flags.native_answer(address, value))
            output.write_text(json.dumps(valid))
            receipts.logical_excel(self.root, name, 'source', '16.1.2')
            for key, bad in [('case', 'other'), ('candidate', '-'), ('host', 'Calc'), ('plan', '-'),
                             ('observed', flags.native_answer(address, not value)), ('build', '16.2.1'),
                             ('result', 'failed|'), ('result', 'done|Excel settings could not be restored')]:
                output.write_text(json.dumps({**valid, key: bad}))
                with self.subTest(case=name, key=key), self.assertRaises(ValueError):
                    receipts.logical_excel(self.root, name, 'source', '16.1.2')
        output.write_text(json.dumps(valid))
        script.write_text('wrong')
        with self.assertRaises(ValueError):
            receipts.logical_excel(self.root, name, 'source', '16.1.2')

    def test_missing_or_extra_report_output_refuses_replay(self) -> None:
        source = self.root / 'plan.xlsm'
        with ZipFile(source, 'w') as archive:
            archive.writestr('stub', 'test')
        self.profile(self.root / 'profile', 'visible')
        folder = self.root / 'captured'
        folder.mkdir()
        (folder / source.name).write_bytes(source.read_bytes())
        commands = ['reports Conversion_Detail 5 59 1 22 active-detail.txt']
        for name, value in {'commands': 'plan.xlsm\n' + commands[0], 'results': '', 'started': 'started',
                            'done': 'done'}.items():
            (folder / (name + '.txt')).write_text(value)
        def replay():
            return receipts.artifacts(self.root, 'visible', source, commands, 'protected 1')
        with self.assertRaises(ValueError):
            replay()
        (folder / 'active-detail.txt').write_text('raw')
        self.assertEqual(replay()[0], [])
        (folder / 'extra.txt').touch()
        with self.assertRaises(ValueError):
            replay()

    def test_comparison_caps_and_cleanup_diagnostics(self) -> None:
        start = self.root / 'started.txt'
        done = self.root / 'done.txt'
        start.touch()
        done.touch()
        for seconds in (420, 421, 500, -1):
            os.utime(start, (1000, 1000))
            os.utime(done, (1000 + seconds, 1000 + seconds))
            if seconds == 420:
                receipts.comparison_clock(self.root, 420)
            else:
                with self.assertRaises(ValueError):
                    receipts.comparison_clock(self.root, 420)
        for reason in ('Excel settings could not be restored.', 'Sheets could not be restored.',
                       'Could not refresh the workbook.', 'Base status could not be marked.'):
            with self.subTest(reason=reason), self.assertRaises(ValueError):
                receipts.check_cleanup(f'{compare.PUBLIC} -> failed|{reason} The base plan was retained.')

    def test_wrong_identity_at_all_four_rows_cannot_serve_as_its_own_oracle(self) -> None:
        correct = ('engine-context-v2|household-a', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight')
        raw = {(receipts.STATE, col + row): val for row in ('13', '14', '104', '105')
               for col, val in zip('BCDEFGHI', correct, strict=True)}
        receipts.check_base_identity(raw, correct)
        for key in raw:
            with self.subTest(key=key), self.assertRaises(ValueError):
                receipts.check_base_identity({**raw, key: 'foreign'}, correct)
        for i in range(8):
            broken = raw.copy()
            for row in ('13', '14', '104', '105'):
                broken[receipts.STATE, 'BCDEFGHI'[i] + row] += '-other'
            with self.assertRaises(ValueError):
                receipts.check_base_identity(broken, correct)
