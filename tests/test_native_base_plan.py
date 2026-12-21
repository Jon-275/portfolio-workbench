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
