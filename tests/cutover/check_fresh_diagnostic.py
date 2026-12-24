"""Offline controls for the optional first-build observer. Run this file explicitly with -I -B.

The job runner reads the workflow with PyYAML, which the jobs' locked requirements do not hold. Where it is
absent the tests are skipped by name.
"""
from __future__ import annotations

from contextlib import redirect_stdout
from io import StringIO
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parent))
import fresh_diagnostic as obs  # noqa: E402
try:
    import ci_job_local as jobs  # noqa: E402
except ModuleNotFoundError as missing:
    if missing.name != 'yaml':
        raise
    NO_YAML = 'PyYAML is not installed (the locked test requirements hold none): run this check on a development host'
else:
    NO_YAML = ''

SHA, TREE = '1' * 40, '2' * 40
STEP = 'Build the workbook from this commit'


class Diagnostic(unittest.TestCase):
    def setUp(self) -> None:
        if NO_YAML:
            self.skipTest(NO_YAML)
        # The observer prints the record it writes. The tests read the written file, and the progress line of
        # the run holds marks only.
        self.enterContext(redirect_stdout(StringIO()))
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name).resolve()
        self.repo = self.root / 'repo'
        (self.repo / '.git').mkdir(parents=True)
        self.out = self.root / 'new'
        self.cg = self.root / 'cg'
        self.cg.mkdir()
        self.proc = self.root / 'proc'
        self.proc.mkdir()
        (self.cg / 'memory.events').write_text('oom 0\noom_kill 2\n')
        (self.cg / 'memory.current').write_text('1222222\n')
        (self.cg / 'memory.peak').write_text('2222222\n')
        (self.cg / 'memory.max').write_text('max\n')
        (self.cg / 'cpu.stat').write_text('usage_usec 12\nthrottled_usec 3\n')
        (self.proc / 'meminfo').write_text('MemAvailable: 253334 kB\n')

    def test_exact_plan(self) -> None:
        args = obs.target(SHA, TREE)
        self.assertEqual(args, ['--sha', SHA, '--tree', TREE, '--route', 'full',
                                '--step', STEP, 'fresh_workbooks'])
        plan = jobs.plan(jobs.read(), jobs.Scope(SHA, TREE, 'full'), [args[-1]], args[-2])
        self.assertEqual(len(plan), 1)
        self.assertEqual(plan[0].timeout, 2700)
        self.assertEqual(len(plan[0].steps), 5)
        body = plan[0].steps[-1]['run']
        self.assertEqual(body.count('tools/build_model.sh'), 1)
        self.assertIn('plain/retirement-model.xlsm', body)
        self.assertNotIn('-candidate', body)

    def test_only_change_guest_entry_and_add_trace(self) -> None:
        run = self.root / 'run'
        args = obs.target(SHA, TREE)
        original = obs.ci.command(self.repo, run, self.root, args)
        actual = obs.observed_command(self.repo, run, self.root, args, node=False)
        self.assertEqual(actual.count('/yaml/fresh_diagnostic.py'), 1)
        actual[actual.index('/yaml/fresh_diagnostic.py')] = '/yaml/ci_container_local.py'
        i = actual.index(f'type=bind,src={self.root}/trace,dst=/trace')
        self.assertEqual(actual[i-1], '--mount')
        del actual[i-1:i+1]
        self.assertEqual(actual, original)
        self.assertEqual((self.root / 'fresh_diagnostic.py').read_bytes(), Path(obs.__file__).read_bytes())

    def test_historical_node_bind_is_passed_through_unchanged(self) -> None:
        node = self.root / 'node'
        with patch.object(obs.ci, 'launch', return_value=0) as launch:
            self.assertEqual(obs.launch(self.repo, self.out, SHA, TREE, node), 0)
            launch.assert_called_once_with(self.repo, self.out / 'run', obs.target(SHA, TREE), node)
        cmd = obs.observed_command(self.repo, self.out / 'run', self.root, obs.target(SHA, TREE), node=True)
        self.assertIn(f'type=bind,src={self.root}/node,dst=/usr/local/bin/node,readonly', cmd)
        self.assertIn('B4_NODE_SHA256=' + obs.ci.NODE_PIN['sha256'], cmd)

    def test_target_or_command_drift_refused(self) -> None:
        args = obs.target(SHA, TREE)
        for other in [args[:-1], [*args[:-1], 'risk_tests'], [*args, '--probe'], args[::-1]]:
            with self.assertRaises(ValueError):
                obs.guest(other)
        with patch.object(obs, 'base_command', return_value=['docker', 'run']):
            with self.assertRaises(ValueError):
                obs.observed_command(self.repo, self.root, self.root, args, node=False)

    def test_launch_preserves_failure_and_cannot_reuse_out(self) -> None:
        original = obs.ci.command
        with patch.object(obs.ci, 'launch', return_value=137) as launch:
            self.assertEqual(obs.launch(self.repo, self.out, SHA, TREE), 137)
            launch.assert_called_once_with(self.repo, self.out / 'run', obs.target(SHA, TREE), None)
            self.assertIs(obs.ci.command, original)
            result = json.loads((self.out / 'diagnostic.json').read_text())
            self.assertFalse(result['acceptance'])
            self.assertEqual(result['returncode'], 137)
            self.assertIsNone(result['oom_kills'])
            for dest in [self.out, self.repo / 'x']:
                with self.assertRaises(ValueError):
                    obs.launch(self.repo, dest, SHA, TREE)
            with self.assertRaises(ValueError):
                obs.launch(self.repo, self.root / 'second', SHA[:7], TREE)
            launch.assert_called_once()

    def test_proc_fields_exclude_arguments(self) -> None:
        pid = self.proc / '99'
        pid.mkdir()
        (pid / 'cmdline').write_bytes(b'/opt/soffice.bin\0--secret\0/some/input.xlsx\0')
        (pid / 'stat').write_text('99 (name ) with space) S ' + '0 ' * 10 + '17 23 ' + '0 ' * 6 + '221\n')
        (pid / 'status').write_text('VmRSS: 123 kB\n')
        (self.proc / '98').mkdir()  # Process exited between enumeration and reading.
        (self.cg / 'memory.pressure').write_text('full avg10=0.21 total=311\nsome avg10=0.10 total=3002\n')
        snap = obs.snapshot(self.cg, self.proc)
        self.assertEqual(snap['memory.pressure_usec'], {'full': 311, 'some': 3002})
        self.assertEqual(snap['cpu.pressure_usec'], {})
        self.assertEqual(snap['processes'], [dict(role='calc', pid=99, cpu_ticks=40,
                                                   rss_kib=123, start_ticks=221, state='S')])
        self.assertNotIn('secret', json.dumps(snap))
        self.assertEqual(snap['memory.max'], 'max')
        self.assertEqual(snap['cpu.stat']['usage_usec'], 12)
        self.assertEqual(snap['MemAvailable_kib'], 253334)

    def test_guest_records_final_counters_even_on_failure(self) -> None:
        def interrupted(args: list[str]) -> int:
            self.assertEqual(args, ['--inside', *obs.target(SHA, TREE)])
            (self.cg / 'memory.events').write_text('oom 0\noom_kill 3\n')
            raise RuntimeError('failed baseline')

        with (patch.object(obs.ci, 'isolation'), patch.object(obs.ci, 'main', interrupted),
              patch.object(obs, 'TRACE', self.root), patch.object(obs, 'CG', self.cg),
              patch.object(obs, 'PROC', self.proc), self.assertRaisesRegex(RuntimeError, 'failed baseline')):
            obs.guest(obs.target(SHA, TREE))
        rows = (self.root / 'samples.jsonl').read_text().splitlines()
        self.assertEqual(json.loads(rows[0])['event'], 'start')
        self.assertEqual(json.loads(rows[-1])['event'], 'end')
        self.assertEqual(obs.oom_delta(self.root), 1)

    def test_early_termination_cannot_clear_oom(self) -> None:
        dest = self.root / 'samples.jsonl'
        dest.write_text('{"event":"start","memory.events":{"oom_kill":0}}\n'
                        '{"event":"sample","memory.events":{"oom_kill":0}}\n')
        self.assertIsNone(obs.oom_delta(self.root))

    def test_no_assumptions_from_missing_truncated_or_reset_samples(self) -> None:
        dest = self.root / 'samples.jsonl'
        for seq, expected in [([], None), ([2], None), ([2, 2], 0), ([2, 1], None), ([2, 4, 3], None)]:
            events = ['start', *['sample'] * max(0, len(seq)-2), 'end']
            dest.write_text(''.join(json.dumps({'event': event, 'memory.events': {'oom_kill': n}}) + '\n'
                                    for n, event in zip(seq, events)))
            self.assertEqual(obs.oom_delta(self.root), expected)
        dest.write_text('{"memory.events":{} }\n{"partial"')
        self.assertIsNone(obs.oom_delta(self.root))


if __name__ == '__main__':
    unittest.main()
