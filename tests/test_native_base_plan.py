"""The native product test owns only the verified session and always stops on a failed step."""

from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock

import native_base_plan as host


class DisposableRun(unittest.TestCase):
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
        key = ('Projection', 5, 'C')
        expected = {key: 1.}
        saved = {('Projection', 'C5'): (1., None)}
        self.assertEqual(host.compare_saved(saved, expected)['different'], 0)
        saved['Projection', 'C5'] = (1.0000000000000002, None)
        self.assertEqual(host.compare_saved(saved, expected)['different'], 1)
        saved['Projection', 'C5'] = (1., '=1')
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
        locations = (('Projection', 5, 'C'), ('Checks', 6, 'D'))
        message = 'done|2 negative zeros written as zero at Projection!C5, Checks!D6.'
        host.base_population.check_zero_notice(message, locations)
        host.base_population.check_zero_notice(message, locations[::-1])
        for invalid in (message.replace(', Checks!D6', ''), message.replace('2 negative', '1 negative'),
                        message.replace('Checks!D6', 'Projection!C5'), message + message, ''):
            with self.assertRaises(ValueError):
                host.base_population.check_zero_notice(invalid, locations)
