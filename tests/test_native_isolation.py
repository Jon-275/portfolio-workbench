"""Exercise native isolation receipts, launch guards and cleanup without opening Excel."""

import json
from pathlib import Path
from subprocess import CompletedProcess
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import load_workbook

from engine_state_cases import CANCEL, RESTORE, WRITE
import native_isolation as probe


def observations(mode: str) -> list[str]:
    """Independent live witnesses for the 95-to-93 horizon edit and recovery."""
    result = ['build|/Applications/Microsoft Excel.app/']
    for index, observed in enumerate((
        'current|61|done|',
        'stale|0|cancelled|The prior results are unchanged.',
        'stale|0|failed|The prior results were restored. Injected fault: the context was written.',
        'none|0|failed|The results are marked as not current. Injected fault: the write stopped after 3 sheets.',
        'current|59|done|',
    ), 1):
        held = 11 if mode == 'manual' else index + 21
        state = 'TX' if index == 1 else 'FL'
        plan, count, message = observed.split('|', 2)
        result.append(f'{index}|{held}|{held}|{plan}|{count}|{state}|{state}|{state}|OK|missing||{message}')
    return result + ['closed']


class Isolation(unittest.TestCase):
    def test_sentinel_is_local_and_macro_free(self) -> None:
        """The control has no external dependencies and contains exactly one formula."""
        with TemporaryDirectory() as tmp:
            control = Path(tmp) / 'control.xlsx'
            probe.control_book(control)
            with ZipFile(control) as archive:
                self.assertFalse(any('vba' in p.lower() or 'externalLinks' in p for p in archive.namelist()))
            book = load_workbook(control)
            self.addCleanup(book.close)
            self.assertEqual(book.sheetnames, ['Control'])
            self.assertEqual(list(book.active.values), [(1, '=A1+1')])

    def test_each_observation_must_match(self) -> None:
        """Reject a dirty sentinel that recalculated, skipped recovery or an unconfirmed close."""
        for mode in ('manual', 'automatic'):
            good = observations(mode)
            probe.verify(mode, good)
            for step in range(1, 6):
                for field in range(12):
                    with self.subTest(mode=mode, step=step, field=field), self.assertRaises(ValueError):
                        bad = good.copy()
                        parts = bad[step].split('|', 11)
                        parts[field] = '99'
                        bad[step] = '|'.join(parts)
                        probe.verify(mode, bad)
            for bad in (good[:-1], good + ['closed'], good[:-1] + ['failed|6|stop'], good[:3] + good[4:]):
                with self.assertRaises(ValueError):
                    probe.verify(mode, bad)
            good[1] += '1 Excel settings could not be restored.'
            with self.assertRaises(ValueError):
                probe.verify(mode, good)

    def test_expected_failure_cannot_hide_another_error(self) -> None:
        """A matching rollback status alone cannot certify a different or interrupted write."""
        for mode in ('manual', 'automatic'):
            for index in (3, 4):
                for suffix in ('', ' Could not refresh the workbook. Recalculate before using the results.'):
                    bad = observations(mode)
                    if suffix:
                        bad[index] += suffix
                    else:
                        bad[index] = bad[index].split(' Injected fault:')[0]
                    with self.subTest(mode=mode, index=index, suffix=suffix), self.assertRaises(ValueError):
                        probe.verify(mode, bad)

    def test_fault_sequence(self) -> None:
        """Exercise the product fault stages in the same order expected by the receipt."""
        script = probe.SCRIPT.read_text()
        stages = [(0, 0), (CANCEL, 0), (WRITE, 9), (RESTORE, 3), (0, 0)]
        encoded = ', '.join(f'{{{stage}, {count}}}' for stage, count in stages)
        self.assertIn('repeat with runSpec in {' + encoded + '}', script)
        self.assertNotIn('set automation security', script.lower())
        self.assertNotIn('set display alerts to false', script.lower())

    def test_completion_requires_both_modes_and_stable_inputs(self) -> None:
        """Record the starting identities for failed checks and accept only an unchanged run."""
        for scenario in ('ok', 'failed', 'another-build', 'another-commit', 'another-candidate'):
            with self.subTest(scenario=scenario), TemporaryDirectory() as tmp:
                out = Path(tmp) / 'evidence'
                source = Path(tmp) / 'candidate.xlsm'
                source.write_bytes(b'original')
                expected = dict(commit='one', driver='driver', script='script')

                def run(folder: Path, path: Path, pinned: str, pid: str, mode: str) -> str:
                    """Fake the two independently launched sessions, including an interrupted check."""
                    self.assertEqual((folder, path, pid), (out, source, '42'))
                    self.assertEqual(json.loads((folder / 'started.json').read_text())['source'], pinned)
                    if mode == 'automatic':
                        if scenario == 'failed':
                            raise ValueError('Interrupted.')
                        if scenario == 'another-candidate':
                            source.write_bytes(b'changed')
                        if scenario == 'another-build':
                            return 'different'
                    return 'build'

                final = expected if scenario != 'another-commit' else dict(expected, commit='two')
                with (patch.object(probe, 'identity', side_effect=[expected, final]),
                      patch.object(probe.candidate, 'candidate', return_value=source),
                      patch.object(probe.native.Excel, 'pid', return_value='42'),
                      patch.object(probe.native, 'macos_build', return_value='mac'),
                      patch('builtins.print'), patch.object(probe, 'exercise', side_effect=run) as exercise):
                    if scenario == 'ok':
                        probe.main(out)
                        self.assertEqual(json.loads((out / 'passed.json').read_text())['commit'], 'one')
                    else:
                        with self.assertRaises(ValueError):
                            probe.main(out)
                        self.assertFalse((out / 'passed.json').exists())
                    self.assertEqual([call.args[-1] for call in exercise.call_args_list], ['manual', 'automatic'])

    def test_launch_order_and_process_ownership(self) -> None:
        """Never launch with another PID, reuse the user's file, or discard an uncertain session."""
        for scenario in ('ok', 'unverified', 'changed', 'before', 'after', 'close', 'dirty', 'saved'):
            with self.subTest(scenario=scenario), TemporaryDirectory() as tmp:
                out = Path(tmp)
                source = out / 'source.xlsm'
                source.write_bytes(b'candidate')
                model = out / 'isolation.xlsm'
                calls = []

                def check(path: Path) -> None:
                    """Only the fresh copy can reach the package verifier."""
                    self.assertEqual(path, model)
                    self.assertEqual(path.read_bytes(), source.read_bytes())
                    calls.append('verify')
                    if scenario == 'unverified':
                        raise ValueError('Unexpected project.')
                    if scenario == 'changed':
                        path.write_bytes(b'changed')

                def launch(argv: list[str], **kwargs: object) -> CompletedProcess:
                    """Stand in for one guarded native session and its explicit close response."""
                    calls.append('launch')
                    self.assertEqual(argv[:5], ['/usr/bin/osascript', str(probe.SCRIPT), '42', str(model), probe.native.digest(source)])
                    self.assertEqual(argv[5:], [str(out / 'control.xlsx'), probe.native.digest(out / 'control.xlsx'),
                                                 probe.ENTRIES['D53'], probe.ENTRIES['D136'], 'manual'])
                    lines = observations('manual')
                    if scenario == 'dirty':
                        lines[1] = lines[1].replace('11|11', '11|22')
                    if scenario == 'saved':
                        model.write_bytes(b'saved')
                    return CompletedProcess(argv, int(scenario == 'close'), '\n'.join(lines), '')

                with (patch.object(probe, 'excel_working_copy', return_value=model),
                      patch.object(probe, 'verify_engine_candidate', side_effect=check),
                      patch.object(probe, 'discard_working_copy') as discard,
                      patch.object(probe.native.Excel, 'pid', side_effect=['43' if scenario == 'before' else '42',
                                                                         '43' if scenario == 'after' else '42']),
                      patch.object(probe.native, 'excel_build', return_value='build'),
                      patch.object(probe.subprocess, 'run', side_effect=launch)):
                    if scenario == 'ok':
                        self.assertEqual(probe.exercise(out, source, probe.native.digest(source), '42', 'manual'), 'build')
                    else:
                        with self.assertRaises(ValueError):
                            probe.exercise(out, source, probe.native.digest(source), '42', 'manual')
                    if scenario in ('ok', 'dirty'):
                        discard.assert_called_once_with(model)
                    else:
                        discard.assert_not_called()
                launched = scenario not in ('before', 'unverified', 'changed')
                self.assertEqual(calls, ['verify', 'launch'] if launched else ['verify'])
                if launched:
                    self.assertEqual(json.loads((out / 'manual.json').read_text())['source'], probe.native.digest(source))
                self.assertEqual(source.read_bytes(), b'candidate')


class EmptyReportCell(unittest.TestCase):
    @unittest.skipUnless(Path('/usr/bin/osascript').exists(), 'AppleScript requires macOS')
    def test_blank_and_false_lookalikes(self) -> None:
        """An erased Excel cell may come back as empty text. Never admit a number, logical or formula."""
        import subprocess

        source = probe.SCRIPT.read_text()
        start = source.index('on erasedCell(')
        stop = source.index('end erasedCell', start) + len('end erasedCell')
        code = source[start:stop] + """
return {erasedCell("", ""), erasedCell(missing value, ""), erasedCell(0, ""), erasedCell(false, ""), ¬
        erasedCell(" ", ""), erasedCell("", "=123"), erasedCell(95, 95), erasedCell("", 0)}
"""
        result = subprocess.run(['/usr/bin/osascript', '-'], input=code, text=True, capture_output=True, check=True)
        self.assertEqual(result.stdout.strip(), 'true, true, false, false, false, false, false, false')
