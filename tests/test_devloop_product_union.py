"""Host-free controls for the product acceptance join. No test constructs a real release receipt."""
from __future__ import annotations

from contextlib import redirect_stdout
from io import StringIO
import os
from pathlib import Path
import subprocess
import sys
import time
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import devloop_product_union as union
import devloop_selection as selection


class Inventory(unittest.TestCase):
    def test_real_cold_inventory_and_21_plus_one_contingency(self) -> None:
        script = """
import sys
sys.path[:0] = ['tools', 'tests']
import unittest
from unittest.mock import patch
with patch('subprocess.Popen', side_effect=AssertionError('offline')):
    import devloop_product_union as union
    import engine_parity
    engine_parity.SOFFICE = sys.executable
    suite = union.suite('focus')
    print(len(union.plan()['focus']), suite.countTestCases())
"""
        output = subprocess.check_output([sys.executable, '-I', '-B', '-c', script], cwd=union.ROOT,
                                         env={**os.environ, 'ENGINE_PARITY_REQUIRE_CALC': '1', 'FM_FOCUSED': '1'})
        self.assertEqual(output.splitlines()[-1], b'22 22')
        groups = union.plan()
        self.assertEqual([len(ids) for ids in groups.values()], [22, 4, 8, 4, 5, 1, 9])
        self.assertEqual(len(set(sum(groups.values(), ()))), 53)
        focus = groups['focus']
        self.assertEqual(union.stamp(focus[:-1]), '8b5809f8783d712e8520a9c8b9019a84105928ab9192f412c31b29e29c17ec00')
        self.assertEqual(union.stamp(focus[-1:]), '058634f8c130242085f2ec96e9e67166af28042d5a4dc2718ff4e4a898bb1120')
        self.assertEqual(union.stamp(focus[:12] + focus[-1:]),
                         'af547344342665ace86a3ca98757933d50a4e167554e991ff5648a1c9f942115')

    def test_same_count_substitution_order_or_missing_suite_refused(self) -> None:
        focus = selection.FOCUS['cp3-k8b']
        swaps = (focus[1], focus[0], *focus[2:])
        for changed in (swaps, (*focus[:-1], focus[0]), (*focus[:-1], 'invented'), focus[:-1]):
            with patch.dict(selection.FOCUS, {'cp3-k8b': changed}), self.assertRaises(ValueError):
                union.plan()
        with patch.dict(union.PRODUCT, {'faults': union.PRODUCT['review']}), self.assertRaises(ValueError):
            union.plan()

    def test_reader_partition_cannot_move_two_valid_edits_between_groups(self) -> None:
        import devloop_union_replay as replay
        import test_product_reader_groups as groups
        with TemporaryDirectory() as temp:
            root = Path(temp)
            paths = []
            for i in range(4):
                path = root / f'group-{i}/cases/commands.txt'
                path.parent.mkdir(parents=True)
                path.write_text(''.join(f'proof {probe.name}\n' for probe in groups.probes(str(i))))
                paths.append(path)
            replay.reader_order(root)
            for i, path in enumerate(paths):
                whole = path.read_text()
                lines = whole.splitlines(keepends=True)
                for lost in ([*lines[:-1]], [*lines[1:]], []):
                    path.write_text(''.join(lost))
                    with self.subTest(group=i, left=len(lost)), self.assertRaisesRegex(ValueError, f'group {i}'):
                        replay.reader_order(root)
                path.write_text(whole)
            first, second = [p.read_text().splitlines(keepends=True) for p in paths[:2]]
            first[-1], second[-1] = second[-1], first[-1]
            for path, lines in zip(paths[:2], (first, second), strict=True):
                path.write_text(''.join(lines))
            with self.assertRaisesRegex(ValueError, 'group'):
                replay.reader_order(root)

    def test_offline_driver_requires_exact_disposable_instrumentation(self) -> None:
        import devloop_union_replay as replay
        for installer in (replay.context.install, replay.faults.install, replay.review.install):
            with TemporaryDirectory() as temp, self.subTest(module=installer.__module__):
                root = Path(temp)
                profile = root / 'profile'
                stamp = profile / 'user/extensions/buildid'
                stamp.parent.mkdir(parents=True)
                stamp.write_bytes(replay.state.HOST.split()[-1].encode())
                installer(profile)
                replay.driver(root, installer)
                (profile / 'user/basic/Standard/EngineStateDriver.xba').write_bytes(b'changed')
                with self.assertRaisesRegex(ValueError, 'driver'):
                    replay.driver(root, installer)

    def test_real_unittest_lifecycle_including_class_cleanup(self) -> None:
        class Example(unittest.TestCase):
            def test_probe(self) -> None:
                if mode == 'skip':
                    self.skipTest('blocked')
                if mode == 'failure':
                    self.fail('wrong')

            @classmethod
            def tearDownClass(cls) -> None:
                if mode == 'cleanup':
                    raise ValueError('cleanup')

        for mode in ('ok', 'skip', 'failure', 'cleanup'):
            output = StringIO()
            with redirect_stdout(output):
                case = Example('test_probe')
                suite = selection.RequiredSuite([case])
                if mode == 'ok':
                    union.execute(suite, 'request', (case.id(),))
                else:
                    with self.assertRaises((ValueError, AssertionError)):
                        union.execute(suite, 'request', (case.id(),))
                    self.assertNotIn('@case complete', output.getvalue())
        for phase in ('start', 'success', 'stop'):
            self.assertIn('@case ' + phase, output.getvalue())


class Round(unittest.TestCase):
    """Exercise the real manifest and log verifier with disposable fake transport and artifact roots."""

    def setUp(self) -> None:
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name).resolve()
        self.revision = {'commit': 'clean', 'candidate': 'candidate', 'tree': 'tree'}
        self.enterContext(patch.dict(os.environ, {'ENGINE_STATE_RECEIPTS': str(self.root),
                                                 'ENGINE_PARITY_REQUIRE_CALC': '1'}, clear=True))
        self.enterContext(patch.object(union, 'identity', side_effect=lambda: self.revision))
        self.enterContext(patch.object(union, 'launch', side_effect=self.produce))
        self.enterContext(redirect_stdout(StringIO()))
        self.session = os.environ['ENGINE_UNION_SESSION_SHA256'] = union.initialize()
        for name in ('native-base', 'reader'):
            path = self.root / name
            path.mkdir()
            (path / 'raw').write_text(name)
        self.pins: dict[str, str] = {}

    def produce(self, raw, request):
        class Probe(unittest.TestCase):
            def __init__(self, name):
                super().__init__()
                self.name = name

            def id(self):
                return self.name

            def runTest(self):
                pass

        (raw.parent / 'product').mkdir()
        for name in union.OUTPUTS[request['role']]:
            folder = self.root / name
            folder.mkdir(parents=True)
            captured = folder / ('capture' if name.endswith('/review') else 'captured')
            captured.mkdir()
            for edge in ('started', 'done'):
                mark = captured / f'{edge}.txt'
                mark.write_text(edge)
                now = time.time_ns()
                os.utime(mark, ns=(now, now))
            (folder / 'raw').write_text('bytes')
        ids = request['ids']
        with raw.open('x') as log, redirect_stdout(log):
            union.execute(selection.RequiredSuite(map(Probe, ids)), union.token(request), ids)
        return 0

    def collect(self) -> None:
        for role in union.ROLES:
            os.environ['FM_FOCUSED'] = str(int(role == 'focus'))
            self.pins[role] = union.run(role, wrapper_start=time.monotonic_ns() if role == 'focus' else None)
        os.environ.pop('FM_FOCUSED')

    def finish(self) -> None:
        self.collect()
        os.environ['ENGINE_UNION_SHA256'] = union.seal(self.pins)

    def test_complete_join_and_post_replay_mutation(self) -> None:
        self.finish()
        with patch.object(union, 'replay') as replay:
            with union.verified(self.root, Path('book')):
                pass
            replay.assert_called_once()
            with self.assertRaises(ValueError):
                with union.verified(self.root, Path('book')):
                    (self.root / 'comparison/raw').write_text('changed')

    def test_stale_or_interrupted_evidence_cannot_restart(self) -> None:
        # The 22-method timing is stricter than the generic one-hour ceiling.
        self.assertEqual(union.focus_budget(1_992_000_000_000), 2988)
        with self.assertRaises(ValueError):
            union.full_clock(1_500_000_000, 1_992_000_000_001)
        with self.assertRaises(ValueError):
            union.full_clock(1_500_000_000, 2_400_000_000_001)
        with self.assertRaises(ValueError):
            union.full_clock(10, 9)
        (self.root / 'base').mkdir()
        os.environ['FM_FOCUSED'] = '1'
        with self.assertRaises(ValueError):
            union.run('focus', wrapper_start=time.monotonic_ns())
        with self.assertRaises(FileExistsError):
            union.initialize()
        os.environ.pop('FM_FOCUSED')
        with patch.object(union, 'launch', return_value=1), self.assertRaises(ValueError):
            union.run('context')
        with self.assertRaises(FileExistsError):
            union.run('context')

    def test_session_candidate_and_raw_file_drift(self) -> None:
        self.finish()
        for key in ('ENGINE_UNION_SESSION_SHA256', 'ENGINE_UNION_SHA256'):
            with patch.dict(os.environ, {key: '0' * 64}), self.assertRaises(ValueError):
                union.verify()
        for key in self.revision:
            with patch.dict(self.revision, {key: 'different'}), self.assertRaises(ValueError):
                union.verify()
        path = self.root / 'reader/raw'
        os.utime(path, ns=(1, 1))
        with self.assertRaises(ValueError):
            union.verify()

    def test_missing_wrong_or_reused_role_and_linked_profile(self) -> None:
        self.collect()
        for pins in ({}, dict(self.pins, native=self.pins['reader']), dict(self.pins, extra='0')):
            with self.assertRaises(ValueError):
                union.seal(pins)
        (self.root / 'reader/alias').symlink_to(self.root / 'native-base/raw')
        with self.assertRaises(ValueError):
            union.seal(self.pins)

    def test_callbacks_require_success_after_start_and_clean_exit(self) -> None:
        self.collect()
        raw = (self.root / 'union/focus/raw.log').read_bytes()
        raw = raw.split(b'@case exit')[0]
        union.check_log(raw, union.request('focus'))
        for value in (b'@case start', b'@case success', b'@case stop', b'@case complete', b'OK', b'Ran 22 tests'):
            with self.assertRaises(ValueError):
                union.check_log(raw.replace(value, b'wrong', 1), union.request('focus'))

    def test_old_live_marker_and_oversized_focus_are_not_current_evidence(self) -> None:
        self.collect()
        request = union.request('focus')
        with self.assertRaises(ValueError):
            union.record(request, 2_400_000_000_001)
        os.utime(self.root / 'base/captured/started.txt', ns=(1, 1))
        with self.assertRaises(ValueError):
            union.record(request, int((self.root / 'union/focus/raw.log').read_text().split()[-1]))

    def test_lost_or_substituted_shown_evidence_refused(self) -> None:
        self.collect()
        (self.root / 'union/review/product/shown/raw').unlink()
        with self.assertRaises(ValueError):
            union.seal(self.pins)

    def test_synthetic_summary_cannot_reuse_an_unrelated_worker(self) -> None:
        self.collect()
        controls = self.root / 'union/offline'
        (controls / 'raw.log').write_bytes((self.root / 'union/focus/raw.log').read_bytes())
        with self.assertRaises(ValueError):
            union.seal(self.pins)

    def test_external_reader_and_other_input_roots_are_pinned(self) -> None:
        with patch.dict(os.environ, {'ENGINE_READER_EVIDENCE': str(self.root / 'other')}), self.assertRaises(ValueError):
            union.run('reader')
        (self.root / 'native-base/raw').unlink()
        with self.assertRaises(ValueError):
            union.run('native')
        os.environ['FM_FOCUSED'] = '1'
        with self.assertRaisesRegex(ValueError, 'with headroom'):
            union.run('focus', wrapper_start=time.monotonic_ns() - 2401 * 10**9)
        self.assertIn('@case complete 22', (self.root / 'union/focus/raw.log').read_text())
        self.assertFalse((self.root / 'union/focus/receipt.json').exists())
