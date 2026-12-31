"""The native product test owns only the verified session and always stops on a failed step."""

from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

import ledger_fields as ledger
import native_base_plan as host


def location(name, offset=0):
    row = ledger.FIRST_ROW + offset
    sheet, cell = ledger.ref(name, row).replace('$', '').split('!')
    return (sheet, row, cell.removesuffix(str(row))), (sheet, cell)


class DisposableRun(unittest.TestCase):
    def test_saved_vba_matches_the_verified_candidate(self) -> None:
        """A common rewrite in every save must still fail, even in an otherwise empty sheet module."""
        expected = {'EngineLedger': 'Option Explicit\r\nx = 1000000000000#\r\n', 'Sheet1': ''}
        alternate = {'EngineLedger': 'Option Explicit\nx = 1000000000000#\n', 'Sheet1': ''}
        self.assertEqual(host.module_changes(expected, alternate), {})
        self.assertEqual(host.module_changes(expected, {'Sheet1': ''}), {'EngineLedger': 'missing'})
        self.assertEqual(host.module_changes(expected, dict(alternate, Extra='')), {'Extra': 'added'})
        self.assertEqual(host.module_changes(expected, dict(alternate, Sheet1='Stop')), {'Sheet1': [1]})
        changed = dict(alternate, EngineLedger='Option Explicit\nx = 1E+12')
        self.assertEqual(host.module_changes(expected, changed), {'EngineLedger': [2]})
        self.assertEqual(host.module_changes(changed, {'EngineLedger': 'Option Explicit', 'Sheet1': ''}),
                         {'EngineLedger': [2]})
        with patch.object(host, 'ExcelFile') as workbook:
            opened = workbook.return_value.__enter__.return_value
            opened.forms.return_value = ['UnexpectedForm']
            with self.assertRaises(ValueError):
                host.read_modules(Path('unexpected.xlsm'))

    def test_precision_status_requires_both_directions_and_recovery(self) -> None:
        """Matching the final status cannot conceal a single missed edit."""
        expected = ['current', 'stale'] + ['invalid', 'stale'] * 4 + ['current']
        for missed in [None, *range(len(expected))]:
            trial = Mock()
            observed = list(expected)
            if missed is not None:
                observed[missed] = 'invalid' if expected[missed] != 'invalid' else 'stale'
            trial.call.side_effect = observed
            if missed is None:
                self.assertEqual(host.precision_status(trial, 100000), expected)
                self.assertEqual([call.args[2] for call in trial.call.call_args_list],
                                 ['status', 'literal', '=62-2^-47', '=62', '=62+2^-47', '=62',
                                  '=62-2^-46', '=62', '=62+2^-46', '=62', 'restore'])
            else:
                with self.assertRaises(ValueError):
                    host.precision_status(trial, 100000)
                self.assertEqual(trial.call.call_count, missed + 1)

    def test_one_open_per_phase(self) -> None:
        """A failed open or process check must never start a second round of automation."""
        with TemporaryDirectory() as d:
            book = Path(d) / 'trial.xlsm'
            book.write_bytes(b'case')
            for failure in ('open', 'pid', 'macro', 'settings', 'close', 'changed', 'none'):
                with self.subTest(failure=failure):
                    excel = Mock()
                    actions = []
                    def call(action: str, path: Path, *args: str) -> str:
                        """Observe the actual methods invoked against this one copy."""
                        self.assertEqual(path, book)
                        actions.append(action)
                        if action == failure:
                            raise OSError(action)
                        if action == 'open':
                            self.assertEqual(args, (host.native.digest(book),))
                            return 'opened'
                        if action == 'settings':
                            return 'sheet A=True' if failure != 'changed' else str(len(actions)) + '=bad'
                        if action == 'run':
                            return 'failed|stop' if failure == 'macro' else 'done|'
                        return 'ok'
                    excel.call.side_effect = call
                    excel.pid.return_value = None if failure == 'pid' else '42'
                    if failure == 'none':
                        with host.session(excel, book) as trial:
                            trial.run(0, 0, 'done')
                        self.assertEqual(actions, ['open', 'settings', 'run', 'settings', 'close'])
                    else:
                        with self.assertRaises((ValueError, OSError)):
                            with host.session(excel, book) as trial:
                                trial.run(0, 0, 'done')
                    self.assertEqual(actions.count('open'), int(failure != 'pid'))
                    self.assertEqual(actions.count('close'), int(failure not in ('open', 'pid')))

    def test_readback_rejects_a_single_changed_bit(self) -> None:
        """Do not turn a serialization discrepancy into a live comparison pass."""
        key, address = location('projection.primary_age')
        expected = {key: 1.}
        saved = {address: (1., None)}
        self.assertEqual(host.compare_saved(saved, expected)['different'], 0)
        saved[address] = (1.0000000000000002, None)
        self.assertEqual(host.compare_saved(saved, expected)['different'], 1)
        saved[address] = (1., '=1')
        with self.assertRaises(ValueError):
            host.compare_saved(saved, expected)

    def test_no_close_or_second_open_if_process_changes(self) -> None:
        """After a process switch, preserve the session and stop sending Apple events."""
        with TemporaryDirectory() as tmp:
            book = Path(tmp) / 'test.xlsm'
            book.write_bytes(b'fixture')
            excel = Mock()
            excel.pid.side_effect = ['42', '43', '43']
            with self.assertRaises(ValueError):
                with host.session(excel, book):
                    pass
            self.assertEqual([x.args[0] for x in excel.call.call_args_list], ['open'])

    def test_shape_and_edit_are_both_required(self) -> None:
        """The new end date and the old shape coexist during rollback."""
        cells = {('Plan Inputs', host.ENTRIES['D53']): (93., None)}
        cells.update({('Engine_State', f'B{row}'): (value, None) for row, value in enumerate((61, 35, 95), 8)})
        host.require_shape(cells, 'fault9')
        with self.assertRaises(ValueError):
            host.require_shape(cells, 'short')
        cells['Engine_State', 'B8'] = (59, None)
        cells['Engine_State', 'B10'] = (93, None)
        host.require_shape(cells, 'reopened')
        for value in ((93, '=93'), (95, None)):
            cells['Plan Inputs', host.ENTRIES['D53']] = value
            with self.assertRaises(ValueError):
                host.require_shape(cells, 'reopened')

    def test_all_zero_addresses_required(self) -> None:
        """A message naming only the first negative zero is incomplete."""
        age, first = location('projection.primary_age')
        tax, second = location('checks.tax_balance_error', 1)
        locations = (age, tax)
        a, b = '!'.join(first), '!'.join(second)
        message = f'done|2 negative zeros written as zero at {a}, {b}.'
        host.base_population.check_zero_notice(message, locations)
        host.base_population.check_zero_notice(message, locations[::-1])
        for invalid in (message.replace(f', {b}', ''), message.replace('2 negative', '1 negative'),
                        message.replace(b, a), message + message, ''):
            with self.assertRaises(ValueError):
                host.base_population.check_zero_notice(invalid, locations)


class SavedPlanMatrix(unittest.TestCase):
    def test_comparison_follows_only_a_completed_base_replacement(self) -> None:
        """Base faults can invalidate base metadata but must retain the exact prior comparison."""
        state, detail = 'Engine_State', 'Conversion Detail'
        end = ('Plan Inputs', host.ENTRIES['D53'])
        plan = Mock(cells={})
        grid = {(detail, f'{col}{row}'): None for row in range(5, 60) for col in 'ABCDEFGHIJKLMNOPQRSTUV'}
        comparisons = {name: {**grid, (detail, 'D58'): amount} for name, amount in [('original', 123.), ('short', 321.)]}
        copies = {}
        for tag, (base, _) in host.STATES.items():
            short = tag in ('short', 'reopened', 'failed_restore', 'abandoned')
            age = 93 if short else 95
            active = 'short' if short else 'original'
            edited = tag not in ('fresh', 'original')
            cells = {end: (93 if edited else 95, None), (state, 'B2'): (base, 'status'),
                     (state, 'B101'): ('none' if tag == 'fresh' else 'current' if base == 'current' else 'stale', 'gate')}
            for col in 'BCDEFGHI':
                cells[state, col + '13'] = (col + ('93' if edited else '95'), 'live')
                cells[state, col + '104'] = (col + ('93' if edited else '95'), 'live')
                if tag != 'fresh':
                    cells[state, col + '105'] = (col + str(age), None)
                    if base != 'none':
                        cells[state, col + '14'] = (col + str(age), None)
            cells[state, 'J104'] = (''.join(f'vn{v:.14E}|' for v in (0., 0., 250000.)), 'settings')
            if tag != 'fresh':
                cells[state, 'J105'] = (cells[state, 'J104'][0], None)
                cells.update({(state, f'B{i}'): (value, None) for i, value in enumerate((age - 34, 35, age), 8)})
                cells.update({k: (v, None) for k, v in comparisons[active].items()})
            copies[tag] = cells
        with patch.object(host.base_population, 'compares', return_value=True), \
                patch.object(host.saved, 'read_protection', return_value={}), \
                patch.object(host.saved, 'read_cells', side_effect=lambda path: copies[path.stem]):
            self.assertEqual(len(host.verify(Path('unused'), plan, plan, comparisons)), 11)
            for tag in ('cancel', 'fault9', 'short', 'reopened', 'failed_restore', 'abandoned'):
                with self.subTest(tag=tag), patch.dict(copies[tag], {(detail, 'D58'): (99., None)}):
                    with self.assertRaises(ValueError):
                        host.verify(Path('unused'), plan, plan, comparisons)

    def test_all_twelve_live_witnesses(self) -> None:
        """A missing, duplicated or stale live status cannot pass for any of the twelve captures."""
        expected = {
            'fresh': 'none|0', 'original': 'current|61', 'short': 'current|59', 'reopened': 'current|59',
            'edited': 'stale|0', 'cancel': 'stale|0', 'failed_restore': 'none|0', 'abandoned': 'none|0',
            'fault1': 'stale|0', 'fault7': 'stale|0', 'fault8': 'stale|0', 'fault9': 'stale|0'}
        self.assertEqual(set(host.STATES), set(expected))
        for name, state in expected.items():
            trial = Mock(pid='42')
            for flag in ('dirty', 'saved'):
                trial.call.return_value = f'{state}.0|{flag}'
                self.assertEqual(host.observe(trial, name), trial.call.return_value)
                trial.call.assert_called_with('base-state', '42')
            for failure in ('wrong|0|saved', state.split('|')[0] + '|99|saved', state + '|unknown'):
                trial.call.return_value = failure
                with self.assertRaises(ValueError):
                    host.observe(trial, name)

    def test_wait_for_the_exact_saved_state(self) -> None:
        """An initially clean fresh copy still needs Excel's formula caches and a changed file."""
        with TemporaryDirectory() as folder, patch('builtins.print'), patch.object(host.time, 'sleep'):
            book = Path(folder) / 'base-plan.xlsm'
            for name, before, saved in [('fresh', 'none|0|saved', 'none|0|saved'),
                                        ('original', 'current|61|dirty', 'current|61|saved')]:
                for case in ('done', 'timeout', 'changed', 'bad-pid'):
                    with self.subTest(name=name, case=case):
                        book.write_bytes(b'before')
                        trial = Mock(book=book, pid='42')
                        def poll(action: str, pid: str) -> str:
                            """Only a read of the same open copy may complete a save request."""
                            self.assertEqual((action, pid), ('base-state', '42'))
                            if case == 'bad-pid':
                                raise ValueError('Excel changed.')
                            if case == 'timeout':
                                return before
                            book.write_bytes(b'after')
                            return saved if case == 'done' else 'stale|0|saved'
                        trial.call.side_effect = poll
                        with patch.object(host.time, 'monotonic', side_effect=[0, 1, 900]):
                            if case == 'done':
                                self.assertEqual(host.wait_for_save(trial, name, before), saved)
                            else:
                                with self.assertRaises(ValueError):
                                    host.wait_for_save(trial, name, before)
                        self.assertEqual(trial.call.call_count, 1)
            trial = Mock()
            self.assertEqual(host.wait_for_save(trial, 'cancel', 'stale|0|saved'), 'stale|0|saved')
            trial.call.assert_not_called()

    def test_proc_and_digest_bound_before_open(self) -> None:
        """Never open a different saved file or transfer a case to another process."""
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / 'base-plan.xlsm'
            path.write_bytes(b'owned')
            excel = Mock()
            excel.pid.return_value = '42'
            for pid, digest in [('41', host.native.digest(path)), ('42', 'wrong')]:
                with self.assertRaises(ValueError):
                    with host.session(excel, path, owner=pid, pinned=digest):
                        self.fail('Unexpected open.')
            excel.call.assert_not_called()

    def test_saved_package_before_open(self) -> None:
        """Reject altered source, protection or caches even with the matching digest."""
        protection = {'Plan Inputs': {'sheet': '1', 'selectLockedCells': '0', 'selectUnlockedCells': '0'}}
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'fresh.xlsm'
            path.write_bytes(b'save')
            digest = host.native.digest(path)
            for case in ('valid', 'digest', 'source', 'sheet', 'selection', 'cache', 'literal'):
                with self.subTest(case=case), patch.object(host, 'read_modules') as modules, \
                        patch.object(host.saved, 'read_protection') as protected, patch.object(host, 'FormulaView') as view:
                    modules.return_value = {'Sheet1': 'bad' if case == 'source' else ''}
                    protected.return_value = {'Plan Inputs': {'sheet': '0' if case == 'sheet' else '1'}}
                    if case == 'selection':
                        protected.return_value['Plan Inputs']['selectLockedCells'] = '1'
                    view.return_value.__enter__.return_value.cell.side_effect = [Mock(value='none', is_formula=True),
                                                         Mock(value=int(case == 'cache'), is_formula=case != 'literal')]
                    if case == 'valid':
                        host.check_file(path, 'fresh', digest, {'Sheet1': ''}, protection)
                    else:
                        with self.assertRaises(ValueError):
                            host.check_file(path, 'fresh', 'wrong' if case == 'digest' else digest,
                                            {'Sheet1': ''}, protection)

    def test_both_save_routes_and_all_reopens(self) -> None:
        """Mock the full matrix, including an independent short-plan reopen and the read-only sweep."""
        for in_app in (True, False):
            with self.subTest(in_app=in_app), TemporaryDirectory() as tmp:
                root = Path(tmp)
                source = root / 'base-plan.xlsm'
                source.write_bytes(b'candidate')
                excel = Mock()
                excel.pid.return_value = '42'
                matrix = host.Matrix(root, excel, '42', {}, {}, in_app)
                next_name = iter(host.STATES)
                calls = []
                saving = None

                def command(action: str, book: Path, *args: str) -> str:
                    """Represent a capture by its name and a replay by its actual saved bytes."""
                    nonlocal saving
                    calls.append(action)
                    if action == 'open':
                        self.assertEqual(args, (host.native.digest(book),))
                        return 'policy-unchanged|Excel'
                    if action == 'settings':
                        return 'sheet A=true'
                    if action == 'run':
                        return {'0': 'done|', '3': 'cancelled|', '5': 'failed|prior results were restored',
                                '6': 'failed|results are marked as not current', '8': 'failed|nothing was put back'}[args[0]]
                    if action == 'save':
                        self.assertFalse(in_app)
                        self.assertIsNotNone(saving)
                        book.write_text(saving)
                    if action == 'base-state':
                        flag = 'saved'
                        if book == source:
                            if saving is None:
                                saving = next(next_name)
                                flag = 'dirty'
                            else:
                                if in_app:
                                    book.write_text(saving)
                                self.assertEqual(book.read_text(), saving)
                            tag = saving
                            if flag == 'saved':
                                saving = None
                        else:
                            tag = book.read_text()
                        status, rows = host.STATES[tag]
                        return f'{status}|{rows}|{flag}'
                    return 'ok'

                excel.call.side_effect = command
                copies = []
                def private(name: str) -> Path:
                    """Use a different directory for each replay."""
                    folder = root / str(len(copies))
                    folder.mkdir()
                    copies.append(folder / name)
                    return copies[-1]

                with (patch.object(host, 'check_file') as check, patch.object(host, 'excel_working_copy', private),
                      patch.object(host.native, 'excel_build', return_value='test'), patch('builtins.print'),
                      patch.object(host, 'discard_working_copy') as discard, patch.object(host.time, 'sleep')):
                    host.capture(source, matrix, host.native.digest(source))
                    self.assertEqual(calls.count('save'), 0 if in_app else 12)
                    self.assertEqual(calls.count('base-state'), 24)
                    self.assertEqual(calls.count('open'), 2)
                    calls.clear()
                    matrix.reopen()
                    self.assertEqual(check.call_count, 24)
                    self.assertEqual(discard.call_count, 12)
                    self.assertEqual(set(calls), {'base-state', 'open', 'settings', 'close'})
                    for action in ('open', 'close', 'base-state'):
                        self.assertEqual(calls.count(action), 12)
                    for tag, path in zip(host.STATES, copies, strict=True):
                        self.assertEqual(path.read_text(), tag)
                        self.assertEqual(set(matrix.observations[tag]), {'before', 'after', 'reopened'})

    def test_read_only_reopen_must_stop_at_first_discrepancy(self) -> None:
        """No missing, altered, misreported or written-on-close copy can be counted as verified."""
        for case in ('missing', 'pin', 'protection', 'build', 'status', 'written'):
            with self.subTest(case=case), TemporaryDirectory() as tmp:
                root = Path(tmp)
                excel = Mock()
                excel.pid.return_value = '42'
                matrix = host.Matrix(root, excel, '42', {}, {}, False, build='1', settings='sheet A=true')
                for tag in host.STATES:
                    path = root / f'{tag}.xlsm'
                    path.write_text(tag)
                    matrix.observations[tag] = {}
                    matrix.hashes[path.name] = host.native.digest(path)
                if case == 'missing':
                    del matrix.observations['original']
                if case == 'pin':
                    matrix.hashes['fresh.xlsm'] = 'wrong'
                def changed(action: str, path: Path, *args: str) -> str:
                    """Simulate interference during a single replay."""
                    if action == 'settings':
                        return 'sheet A=false' if case == 'protection' else 'sheet A=true'
                    if action == 'base-state':
                        return 'stale|0|saved' if case == 'status' else 'none|0|saved'
                    if action == 'close' and case == 'written':
                        path.write_bytes(b'unexpected write')
                    return 'ok'
                excel.call.side_effect = changed
                with (patch.object(host, 'excel_working_copy', return_value=root / 'base-plan.xlsm'),
                      patch.object(host.native, 'excel_build', return_value='2' if case == 'build' else '1'),
                      patch.object(host, 'check_file'), patch.object(host, 'discard_working_copy') as discard):
                    with self.assertRaises(ValueError):
                        matrix.reopen()
                    discard.assert_not_called()
                    actions = [call.args[0] for call in excel.call.call_args_list]
                    self.assertEqual(actions.count('open'), int(case not in ('pin', 'missing')))
                    self.assertEqual(actions.count('close'), actions.count('open'))
