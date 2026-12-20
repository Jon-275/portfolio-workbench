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
                    self.assertEqual(actions.count('open'), 1)
                    self.assertEqual(actions.count('close'), int(failure != 'open'))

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
