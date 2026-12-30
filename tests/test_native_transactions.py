"""Offline controls for the one-save Excel transaction witness. Never invoke Excel."""

from dataclasses import replace
import json
import math
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

import native_transactions as driver
from workbook_formulas import Cell


class Transactions(unittest.TestCase):
    """Mutation checks for live receipts, exact cell identity and session ownership."""

    def test_actions(self) -> None:
        """Product wrappers are separate from the unattended runs that use the same engine."""
        steps = driver.steps(False)
        self.assertEqual([s.args for s in steps if s.args[0] == 'call'], [('call', 'CancelCalculate')])
        calls = [s.args[1] for s in driver.steps(True) if s.args[0] == 'call']
        self.assertEqual(calls, ['CalculatePlan', 'CalculateMarket', 'ViewPath', 'CancelCalculate'])
        self.assertIn(('run', '103', '2'), [s.args for s in steps])
        self.assertIn(('run', '203', '1'), [s.args for s in steps])
        self.assertIn(('run', '303', '1'), [s.args for s in steps])
        self.assertEqual(len(driver.inputs(True)['Plan Inputs']), 9)
        script = driver.SCRIPT.read_text(encoding='utf-8')
        for sheet, changes in driver.inputs(True).items():
            for address, value in changes.items():
                self.assertIn(f'"{sheet}!{address}={value}"', script)
        self.assertNotIn('Plan Inputs', driver.inputs(False))

    def test_wrong_receipts(self) -> None:
        """A current flag cannot stand in for the selected, displayed and stored codes."""
        for short in (False, True):
            rows = 2 if short else 61
            steps = driver.steps(False)
            seen = [dict(tag=s.tag, args=list(s.args), outcome=s.outcome + '|' + ' '.join(s.required)
                         if s.outcome else 'edited', phases=s.phases, live=s.expected(rows)) for s in steps]
            driver.check_live(seen, short, False)
            for step, record in zip(steps, seen, strict=True):
                if not step.outcome:
                    continue
                for message in ('Excel context could not be marked current.', 'COULD NOT REFRESH the workbook.',
                                'Sheet protection COULD NOT BE RESTORED.', 'Results are marked as not current.',
                                'The detailed protection settings of 1 sheets could not be read.'):
                    with self.subTest(tag=step.tag, warning=message), self.assertRaises(ValueError):
                        driver.check_step(step, dict(record, outcome=record['outcome'] + ' ' + message), short)
            for tag, field, bad in (
                ('selected', 'live', replace(next(s for s in steps if s.tag == 'selected'), code=1001).expected(rows)),
                ('stale', 'live', seen[-1]['live']), ('between', 'outcome', 'cancelled|No cells changed.'),
                ('cancel', 'outcome', 'done|'), ('comparison', 'phases', 'base=done;compare=done'),
                ('idle', 'live', seen[-1]['live'].replace('1001|1001', '1001|1')),
                ('badcode', 'outcome', 'failed|Wrong reason.'), ('plan', 'args', ['call', 'CalculatePlan'])):
                with self.subTest(tag=tag, short=short), self.assertRaises(ValueError):
                    driver.check_live([dict(r, **{field: bad}) if r['tag'] == tag else r for r in seen], short, False)
            with self.assertRaises(ValueError):
                driver.check_live(seen[:-1], short, False)
            with self.assertRaises(ValueError):
                driver.check_live(seen, not short, False)

    def test_exact(self) -> None:
        """Flag even one bit, a disguised formula, a typed lookalike or a dirty trailing row."""
        for expected, bad in ((1., Cell(None, math.nextafter(1., 2.), 'n')), (0., Cell(None, -0., 'n')),
                              (None, Cell(None, 0., 'n')), (1., Cell('1', 1., 'f')),
                              (1., Cell(None, True, 'b')), (1., Cell(None, '1', 's'))):
            with self.subTest(bad=bad), self.assertRaisesRegex(ValueError, 'A131'):
                driver.check_cell(('Path_Ledger', 'A131'), bad, expected)
        driver.check_cell(('Path_Ledger', 'E3'), Cell('K3', 1001, 'f'), 1001., formula=True)

    def test_owner(self) -> None:
        """A process change, alternate file or unsolicited operation cannot send an event."""
        book = Path('/tmp/session-test/portfolioworkbench-model.xlsm')
        excel = driver.Guarded('123', book)
        with patch.object(excel, 'pid', return_value='124') as pid, patch.object(driver, 'check_output') as event:
            with self.assertRaises(ValueError):
                excel.call('close', book)
            pid.return_value = '123'
            for action, target in (('save', book), ('close', Path('/tmp/portfolioworkbench-model.xlsm'))):
                with self.assertRaises(ValueError):
                    excel.call(action, target)
            event.assert_not_called()

    def test_save(self) -> None:
        """A stale file digest or a dirty live book is insufficient."""
        session = Mock()
        session.call.side_effect = ['saved', 'dirty', 'saved']
        with (patch.object(driver.time, 'sleep'), patch.object(driver.native, 'digest', side_effect=['old', 'new']),
              patch('builtins.print')):
            self.assertEqual(driver.wait_for_save(session, 'old'), 'new')
        self.assertEqual(session.call.call_count, 3)

    def test_script(self) -> None:
        """Restrict the host bridge to existing process, owned path and scoped operations."""
        script = driver.SCRIPT.read_text().lower()
        for token in ('pgrep -x', 'count workbooks', 'considering case', 'automation security', 'close book saving no',
                      'saved of book', 'update links do not update links', 'engineRunner_LastPhases'.lower()):
            self.assertIn(token, script)
        for token in ('save book', 'quit', 'activate', 'set automation security', 'set display alerts', 'set calculation'):
            self.assertNotIn(token, script)

    def test_session(self) -> None:
        """A complete mocked session opens only a verified copy, checkpoints every step and reopens once."""
        for case in ('ok', 'settings', 'source', 'reopened', 'changed', 'edited'):
            with self.subTest(case=case), TemporaryDirectory() as tmp:
                root = Path(tmp)
                folder = root / 'new'
                source = root / driver.candidate.NAME
                source.write_bytes(b'candidate')
                book = root / 'private' / source.name
                book.parent.mkdir()
                expected = dict(source=driver.native.digest(source))
                host = Mock()
                host.pid.return_value = '42'
                current = None
                order = iter(driver.steps(False))
                opens = 0

                def event(action: str, path: Path, *args: str) -> str:
                    """Simulate only the guarded scripted replies. Detect any unexpected event."""
                    nonlocal current, opens
                    self.assertEqual(path, book)
                    if action == 'open':
                        opens += 1
                        self.assertEqual(args, (driver.native.digest(path),))
                        return 'policy-unchanged|Excel'
                    if action == 'close':
                        return 'closed'
                    if action == 'settings':
                        return 'sheet=bad' if case == 'settings' and current else 'sheet=ok'
                    if action == 'saved':
                        return 'dirty'
                    if action == 'observe':
                        return 'wrong' if opens == 2 and case == 'reopened' else current.expected(61)
                    if action == 'phases':
                        return current.phases
                    if current is None and action == 'edit':
                        return 'edited'
                    current = next(order)
                    self.assertEqual((action, *args), current.args)
                    return current.outcome + '|' + ' '.join(current.required) if current.outcome else 'edited'

                def save(trial: driver.base.Trial, digest: str) -> str:
                    """Simulate the operator's single in-app save as a changed file."""
                    self.assertEqual(trial.book, book)
                    self.assertEqual(digest, expected['source'])
                    book.write_bytes(b'saved')
                    return driver.native.digest(book)

                host.call.side_effect = event
                with (patch.object(driver.candidate, 'candidate', return_value=source),
                      patch.object(driver, 'identity', return_value=expected),
                      patch.object(driver, 'Guarded', return_value=host),
                      patch.object(driver.native.Excel, 'pid', return_value='42'),
                      patch.object(driver.native, 'excel_build', return_value='1'),
                      patch.object(driver.native, 'macos_build', return_value='mac'),
                      patch.object(driver, 'excel_working_copy', return_value=book),
                      patch.object(driver, 'discard_working_copy') as discard,
                      patch.object(driver.base, 'read_modules', side_effect=lambda p: {'a': 'bad' if case == 'source' and p == book else 'ok'}),
                      patch.object(driver.saved, 'read_protection', return_value={}),
                      patch.object(driver, 'wait_for_save', side_effect=save) as prompt,
                      patch('builtins.print')):
                    if case in ('settings', 'source'):
                        with self.assertRaises(ValueError):
                            driver.capture(folder, False, False)
                        discard.assert_not_called()
                        self.assertEqual(opens, 1)
                        self.assertEqual(prompt.call_count, int(case == 'source'))
                        continue
                    driver.capture(folder, False, False)
                    self.assertEqual(opens, 2)
                    discard.assert_called_once_with(book)
                    prompt.assert_called_once()
                    self.assertEqual(json.loads((folder / 'receipt.json').read_text())['identity'], expected)
                    if case == 'changed':
                        (folder / source.name).write_bytes(b'tampered')
                    if case == 'edited':
                        path = folder / 'receipt.json'
                        path.write_text(path.read_text().replace('sheet=ok', 'sheet=bad'))
                    if case != 'ok':
                        reason = {'changed': 'identity', 'reopened': 'reopened result', 'edited': 'checksum'}[case]
                        with self.assertRaisesRegex(ValueError, reason):
                            driver.verify(folder, False, False)
