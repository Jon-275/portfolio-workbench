"""Host-free controls for the cold-run preflight. No task records are written."""
from __future__ import annotations

from contextlib import redirect_stdout
from hashlib import sha256
import io
import json
import os
from pathlib import Path
import subprocess
import sys
import time
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import devloop_partition as dp

K6, K7 = 'cp3-k6b', 'cp3-k7a'


class Discovery(unittest.TestCase):
    """Check actual imports in independent interpreters. Never execute a host case."""

    def test_mac_wrapper_includes_actual_calc_files(self) -> None:
        with TemporaryDirectory() as temp, patch.object(sys, 'platform', 'darwin'):
            folder = Path(temp).resolve()
            host = folder / 'Contents' / 'MacOS' / 'soffice'
            libs = host.parents[1] / 'Frameworks'
            wrapper = folder / 'soffice'
            host.parent.mkdir(parents=True)
            libs.mkdir()
            host.write_bytes(b'host executable')
            wrapper.write_text(f'#!/bin/bash\nexec "{host}"  "$@"\n')
            for name in ('libmergedlo.dylib', 'libsclo.dylib'):
                (libs / name).write_bytes(name.encode())
            files = dp.calc_files(wrapper)
            self.assertEqual(set(files), {str(wrapper), str(host), *map(str, libs.iterdir())})
            host.write_bytes(b'changed app')
            self.assertNotEqual(files, dp.calc_files(wrapper))
            wrapper.write_text('#!/bin/bash\nexec unknown "$@"\n')
            with self.assertRaises(ValueError):
                dp.calc_files(wrapper)

    def test_real_cold_inventory(self) -> None:
        code = """
import sys, os, unittest
sys.path[:0] = ['tests', 'tools']
import devloop_partition as dp
import devloop_selection as ds
for key, modules, sizes in [
    ('cp3-k6b', ['test_engine_ledger_parity'], [1,1,12]),
    ('cp3-k7a', ['test_engine_sum_sites','test_engine_market_refusals','test_engine_market_parity'], [13,1,7,13])
]:
    parts = [[c.id() for c in dp.select(key, part)] for part in dp.GROUPS[key]]
    full = [c.id() for c in ds.cases(unittest.TestLoader().loadTestsFromNames(modules))]
    assert [len(p) for p in parts] == sizes and sum(parts, []) == full
    assert len(full) == len(set(full))
    if key == 'cp3-k6b':
        assert parts[0] == ['test_engine_ledger_parity.LedgerParity.test_all_base_ledgers']
    else:
        assert [sum('.MarketRuns.' in n for n in p) for p in parts] == [0,1,7,0]
        assert parts[1][0].endswith('test_each_planted_defect_ends_as_the_table_says')
        assert set(ds.FOCUS['cp3-k7']) < set(full)
        assert sys.modules[modules[-1]].MUTANTS_WANTED
"""
        self.cold(code)

    def cold(self, code: str) -> None:
        env = dict(os.environ, ENGINE_PARITY_REQUIRE_CALC='1', ENGINE_MARKET_MUTANTS='1')
        env.pop('FM_FOCUSED', None)
        subprocess.run([sys.executable, '-I', '-B', '-c', code], env=env, cwd=dp.ROOT, check=True)

    def test_mutants_must_be_enabled_before_import(self) -> None:
        self.cold("""
import os, sys
sys.path[:0] = ['tests', 'tools']
os.environ.pop('ENGINE_MARKET_MUTANTS')
import test_engine_market_parity
os.environ['ENGINE_MARKET_MUTANTS'] = '1'
import devloop_partition as dp
try:
    dp.select('cp3-k7a', 'rest')
except ValueError:
    pass
else:
    raise AssertionError('Accepted the disabled mutant table')
""")

    def test_cli_refuses_arbitrary_task_or_method(self) -> None:
        for args in (('run', K7, 'first', '-k', 'test_paths'),
                     ('run', K6, 'test_all_base_ledgers'), ('verify', K7, 'first')):
            result = subprocess.run([sys.executable, '-I', '-B', dp.__file__, args[0], args[1], '/no-output',
                                     *args[2:]], cwd=dp.ROOT, capture_output=True)
            self.assertEqual(result.returncode, 2, result.stderr)

    def test_no_filters_injected_or_missing(self) -> None:
        for args in ((K6, 'test_all_base_ledgers'), ('cp3-k7', 'first'), (K6, '../first')):
            with self.assertRaises(ValueError):
                dp.select(*args)
        for env in ({}, {'ENGINE_PARITY_REQUIRE_CALC': '1', 'FM_FOCUSED': '1'}):
            with patch.dict(os.environ, env, clear=True), self.assertRaises(ValueError):
                dp.select(K6, 'first')
        with patch.dict(os.environ, {'ENGINE_PARITY_REQUIRE_CALC': '1'}, clear=True):
            with self.assertRaises(ValueError):
                dp.select(K7, 'rest')
            with patch.object(unittest.TestLoader, 'loadTestsFromNames', return_value=unittest.TestSuite()):
                with self.assertRaises(ValueError):
                    dp.select(K6, 'first')


class Coverage(unittest.TestCase):
    """Use only in-memory sample cases in a temporary, explicitly synthetic round."""

    def setUp(self) -> None:
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name).resolve() / 'round'
        self.identity = dict(tree='sample', commit='recorded', producer='mock', host='fixture')
        self.outcome = 'pass'
        self.version = 'LibreOffice 26.8.3.1 ' + 'a' * 40
        self.log: list[str] = []
        self.enterContext(patch.object(dp, 'identity', side_effect=lambda: dict(self.identity)))
        self.enterContext(patch.object(dp, 'launch', side_effect=self.fake))
        self.enterContext(patch.object(dp.parity, 'soffice_version', side_effect=lambda: self.version))
        self.enterContext(patch.object(dp, 'select', side_effect=self.suite))

    def suite(self, task: str, part: str) -> unittest.TestSuite:
        owner = self

        class Sample(unittest.TestCase):
            @classmethod
            def setUpClass(cls) -> None:
                owner.log.append('setup')

            @classmethod
            def tearDownClass(cls) -> None:
                owner.log.append('cleanup')
                if owner.outcome == 'cleanup':
                    raise ValueError('broken teardown')

            name: str

            def id(self) -> str:
                return self.name

            def runTest(self) -> None:
                owner.log.append(self.name)
                if owner.outcome == 'skip':
                    with self.subTest(value='skip'):
                        self.skipTest('no host')
                if owner.outcome == 'failure':
                    self.fail('broken')

        cases = []
        for name in dp.GROUPS[task][part]:
            case = Sample()
            case.name = name
            cases.append(case)
        return dp.RequiredSuite(cases)

    def fake(self, path: Path, request: dict) -> int:
        with path.open('x') as output, redirect_stdout(output):
            dp.worker(request)
        return 0

    def series(self, task: str = K6) -> None:
        for part in dp.GROUPS[task]:
            dp.run(task, self.folder, part)

    def test_complete_runs_keep_order_and_class_fixtures(self) -> None:
        for task, count in ((K6, 14), (K7, 34)):
            self.folder = self.folder.parent / task
            self.log.clear()
            self.series(task)
            self.assertEqual(self.log, [x for p in dp.GROUPS[task]
                                       for x in ('setup', *dp.GROUPS[task][p], 'cleanup')])
            with patch.object(dp.parity, 'soffice_version', side_effect=AssertionError('host started')):
                self.assertEqual(dp.verify(task, self.folder)['tests'], count)
            with self.assertRaises((FileExistsError, ValueError)):
                dp.run(task, self.folder, 'first')
            with self.assertRaises((FileExistsError, ValueError)):
                dp.run(task, self.folder, 'rest')

    def test_excess_runtime_is_reported_without_capping(self) -> None:
        with patch.object(dp.time, 'monotonic_ns', side_effect=[0, 2400 * 10**9, 0, 1000000000, 0, 2400 * 10**9 + 1]):
            self.series()
        result = dp.verify(K6, self.folder)
        self.assertEqual(result['timeout_s'], [3600, 2, 3601])
        self.assertTrue(result['split_again'])
        self.assertFalse(result['acceptance'])

    def test_nonterminal_checkout_changes_reject_publication(self) -> None:
        with patch.object(dp, 'identity', side_effect=[self.identity, self.identity, {'tree': 'changed'}]):
            with self.assertRaises(ValueError):
                dp.run(K6, self.folder, 'first')
        self.assertFalse((self.folder / 'first' / 'receipt.json').exists())

    def test_failures_cannot_publish(self) -> None:
        for self.outcome in ('skip', 'failure', 'cleanup'):
            self.folder = self.folder.parent / self.outcome
            with self.assertRaises((ValueError, AssertionError)):
                dp.run(K6, self.folder, 'first')
            self.assertFalse((self.folder / 'first' / 'receipt.json').exists())
        with patch.object(dp, 'launch', return_value=1), self.assertRaises(ValueError):
            dp.run(K6, self.folder.parent / 'exit', 'first')

    def test_wrong_provenance_missing_or_extra_files(self) -> None:
        dp.run(K6, self.folder, 'first')
        with self.assertRaises(ValueError):
            dp.verify(K6, self.folder)
        with self.assertRaises(ValueError):
            dp.run(K6, self.folder, 'rest')
        dp.run(K6, self.folder, 'audit')
        for field in self.identity:
            with patch.dict(self.identity, {field: 'changed'}), self.assertRaises(ValueError):
                dp.run(K6, self.folder, 'rest')
        dp.run(K6, self.folder, 'rest')
        with self.assertRaises(ValueError):
            dp.verify(K7, self.folder)
        (self.folder / 'other').mkdir()
        with self.assertRaises(ValueError):
            dp.verify(K6, self.folder)

    def test_cross_round_splice_and_host_drift(self) -> None:
        first = self.folder
        self.series()
        self.folder = first.parent / 'other'
        self.series()
        (first / 'rest').rename(first / 'held')
        (self.folder / 'rest').rename(first / 'rest')
        (first / 'held').rename(self.folder / 'rest')
        with self.assertRaises(ValueError):
            dp.verify(K6, first)
        self.folder = first.parent / 'drift'
        dp.run(K6, self.folder, 'first')
        dp.run(K6, self.folder, 'audit')
        self.version = 'LibreOffice 26.8.3.2 ' + 'b' * 40
        with self.assertRaises(ValueError):
            dp.run(K6, self.folder, 'rest')

    def test_missing_duplicate_swapped_events_even_with_updated_hash(self) -> None:
        self.series()
        raw = self.folder / 'rest' / 'raw.log'
        receipt = raw.with_name('receipt.json')
        record = json.loads(receipt.read_bytes())
        original = raw.read_bytes()
        a, b = (n.encode() for n in dp.GROUPS[K6]['rest'][:2])
        for changed in (original.replace(a, b), original.replace(a, b''),
                        original.replace(a, b'@temp').replace(b, a).replace(b'@temp', b)):
            self.assertNotEqual(original, changed)
            raw.write_bytes(changed)
            receipt.write_bytes(dp.encode(dict(record, raw=sha256(changed).hexdigest())))
            with self.assertRaises(ValueError):
                dp.verify(K6, self.folder)
        raw.write_bytes(original)
        receipt.write_bytes(dp.encode(dict(record, elapsed_ns=record['elapsed_ns'] + 1)))
        with self.assertRaises(ValueError):
            dp.verify(K6, self.folder)
        receipt.write_bytes(dp.encode(dict(record, elapsed_ns=True)))
        with self.assertRaises(ValueError):
            dp.verify(K6, self.folder)
        receipt.write_bytes(dp.encode(record))
        outside = self.folder.parent / 'outside'
        raw.rename(outside)
        raw.symlink_to(outside)
        with self.assertRaises(ValueError):
            dp.verify(K6, self.folder)

    def test_host_and_summary_are_required_even_with_rehashed_raw_output(self) -> None:
        self.series()
        raw = self.folder / 'rest' / 'raw.log'
        receipt = raw.with_name('receipt.json')
        saved = json.loads(receipt.read_bytes())
        data = raw.read_bytes()
        host = self.version.encode()
        for original, replacement in ((host, b'LibreOffice fake'), (host, host[:-1]),
                                      (b'Ran 12 tests', b'Ran 11 tests'),
                                      (b'Ran 12 tests', b'Ran 1 test in 0.001s\nRan 12 tests'),
                                      (b'OK\n', b'FAILED (failures=1)\nOK\n'),
                                      (b'OK\n', b'OK (skipped=1)\nOK\n')):
            with self.subTest(replacement=replacement):
                changed = data.replace(original, replacement)
                self.assertNotEqual(data, changed)
                raw.write_bytes(changed)
                receipt.write_bytes(dp.encode(dict(saved, raw=sha256(changed).hexdigest())))
                with self.assertRaises(ValueError):
                    dp.check_log(changed, saved['request'], saved['elapsed_ns'])
                with self.assertRaises(ValueError):
                    dp.verify(K6, self.folder)

    def test_earlier_evidence_rechecked_before_later_worker(self) -> None:
        dp.run(K7, self.folder, 'first')
        dp.run(K7, self.folder, 'mutants')
        dp.run(K7, self.folder, 'paths')
        (self.folder / 'first' / 'raw.log').write_bytes(b'changed')
        with patch.object(dp, 'launch', side_effect=AssertionError('worker started')):
            with self.assertRaises(ValueError):
                dp.run(K7, self.folder, 'rest')

    def test_preflight_cannot_seed_acceptance(self) -> None:
        first = dp.run(K6, self.folder, 'first')
        with self.assertRaises(ValueError):
            dp.run(K6, self.folder, 'audit', previous=first['receipt'])
        self.assertFalse((self.folder / 'audit').exists())

    def test_acceptance_requires_the_actual_prior_hash(self) -> None:
        """A worker receipt never proves that its enclosing gate passed."""
        import devloop_partition_gate as gates

        self.version = gates.HOST
        self.folder = self.folder.parent / K7
        root = self.folder.parent
        self.enterContext(patch.dict(os.environ, ENGINE_PARTITION_ROOT=str(root)))

        def stage(part: str, previous: str = '', age: int = 0) -> dict:
            """Exercise the real wrapper around the sample worker, using only its printed pin."""
            os.environ['ENGINE_PARTITION_PREVIOUS'] = previous
            out = io.StringIO()
            with redirect_stdout(out):
                gates.execute(K7, part, time.monotonic_ns() - age * 10**9)
            result = json.loads(out.getvalue().splitlines()[-1])
            self.assertEqual(result['receipt'], dp.digest(self.folder / part / 'complete.json'))
            self.assertNotEqual(result['receipt'], dp.digest(self.folder / part / 'receipt.json'))
            return result

        with self.assertRaisesRegex(ValueError, 'headroom'):
            stage('first', age=2401)
        first = self.folder / 'first'
        worker = dp.digest(first / 'receipt.json')
        self.assertFalse((first / 'complete.json').exists())
        with patch.object(dp, 'launch', side_effect=AssertionError('unapproved worker')):
            with self.assertRaises(ValueError):
                dp.run(K7, self.folder, 'mutants', previous=worker)
        self.assertFalse((self.folder / 'mutants').exists())
        self.folder.rename(root / 'failed-budget')

        # A failed final flush must not leave a valid-looking completion for a later worker.
        with (patch.object(os, 'fsync', side_effect=[None, None, OSError('flush failed')]),
              self.assertRaisesRegex(OSError, 'flush failed')):
            stage('first')
        self.assertFalse((first / 'complete.json').exists())
        self.folder.rename(root / 'failed-flush')
        initial = stage('first', age=3)
        marker = first / 'complete.json'
        pristine = marker.read_bytes()
        self.assertGreaterEqual(initial['need_s'], 5)
        with patch.object(dp, 'launch', side_effect=AssertionError('bad predecessor accepted')):
            for wrong in (None, '', 'd' * 64, dp.digest(first / 'receipt.json')):
                with self.subTest(previous=wrong), self.assertRaises(ValueError):
                    dp.run(K7, self.folder, 'mutants', previous=wrong)
            for defect in ({'elapsed_ns': 2401 * 10**9}, {'elapsed_ns': 1}, {'prior': 'b' * 64},
                           {'worker': 'a' * 64}, {'need_s': 3601}, {'timeout': 1}, {'task': K6}):
                marker.write_bytes(dp.encode({**json.loads(pristine), **defect}))
                with self.subTest(defect=defect), self.assertRaises(ValueError):
                    dp.run(K7, self.folder, 'mutants', previous=dp.digest(marker))
            marker.write_bytes(pristine)

        def launch(path: Path, request: dict) -> int:
            """Use the real population checker with an explicit synthetic mutation transcript."""
            with path.open('x') as out, redirect_stdout(out):
                if request['part'] == 'mutants':
                    print(*gates.mutants(), sep='\n')
                dp.worker(request)
            return 0

        with patch.object(dp, 'launch', side_effect=launch):
            mutants = stage('mutants', initial['receipt'])
            paths = stage('paths', mutants['receipt'])
            rest = stage('rest', paths['receipt'])
        pins = [record['receipt'] for record in (initial, mutants, paths, rest)]
        self.assertEqual(rest['summary']['receipts'], pins)
        self.assertEqual(rest['summary']['timeout_s'][0], initial['need_s'])
        for part, prior in zip(dp.GROUPS[K7], ['', *pins[:-1]], strict=True):
            self.assertEqual(json.loads((self.folder / part / 'complete.json').read_bytes())['prior'], prior)
        with self.assertRaises(ValueError):
            dp.verify(K7, self.folder)
        with self.assertRaises(ValueError):
            dp.verify(K7, self.folder, gate=True)
        with self.assertRaises(ValueError):
            dp.verify(K7, self.folder, gate=True, final=pins[-2])
        self.assertEqual(dp.verify(K7, self.folder, gate=True, final=pins[-1]), rest['summary'])
        # A plausible new duration and an unchanged budget still alter the digest the next request embeds.
        original = json.loads(marker.read_bytes())
        marker.write_bytes(dp.encode({**original, 'elapsed_ns': original['elapsed_ns'] + 1}))
        with self.assertRaises(ValueError):
            dp.verify(K7, self.folder, gate=True, final=pins[-1])
        marker.unlink()
        with self.assertRaises(ValueError):
            dp.verify(K7, self.folder, gate=True, final=pins[-1])


class GateChecks(unittest.TestCase):
    def test_wrapper_selection_is_literal(self) -> None:
        import devloop_partition_gate as gates
        import importlib
        for (task, part), (name, module) in gates.ROUTES.items():
            self.assertTrue(name.startswith(task))
            wrapper = importlib.import_module(module)
            self.assertEqual((wrapper.TASK, wrapper.PART), (task, part))
            loader = unittest.TestLoader()
            with patch.dict(os.environ, {}, clear=True):
                with self.assertRaises(ValueError):
                    wrapper.load_tests(loader, unittest.TestSuite(), None)
            with patch.dict(os.environ, dict(ENGINE_PARITY_REQUIRE_CALC='1', ENGINE_MARKET_MUTANTS='1',
                                             ENGINE_PARTITION_TASK=name), clear=True):
                self.assertEqual(wrapper.load_tests(loader, unittest.TestSuite(), None).countTestCases(), 1)
                loader.testNamePatterns = ['*']
                with self.assertRaises(ValueError):
                    wrapper.load_tests(loader, unittest.TestSuite(), None)

    def test_budget_with_headroom(self) -> None:
        import devloop_partition_gate as gates
        self.assertEqual(gates.budget(2400 * 10**9, 3600), 3600)
        for elapsed, limit in ((2400 * 10**9 + 1, 3600), (1200 * 10**9, 1799), (0, 1200),
                               (2400 * 10**9, 3601)):
            with self.assertRaises(ValueError):
                gates.budget(elapsed, limit)

    def test_mutant_output_requires_exact_order_and_outcomes(self) -> None:
        import devloop_partition_gate as gates
        lines = gates.mutants()
        self.assertEqual(len(lines), 18)
        self.assertEqual(sum(': equivalent: ' in line for line in lines), 1)
        gates.population(K7, 'mutants', lines)
        import test_engine_market_parity as market

        key = next(iter(market.MUTANTS))
        altered = (*market.MUTANTS[key][:3], frozenset({'wrong sentinel'}))
        with patch.dict(market.MUTANTS, {key: altered}), self.assertRaisesRegex(ValueError, 'outcomes'):
            gates.mutants()
        module, old, new, expected = market.MUTANTS[key]
        with (patch.dict(market.MUTANTS, {key: (module, old, new + ' ', expected)}),
              self.assertRaisesRegex(ValueError, 'definitions')):
            gates.mutants()
        for wrong in (lines[:-1], lines[::-1], [*lines, lines[-1]], [*lines[:-1], lines[-1] + ' error']):
            with self.assertRaises(ValueError):
                gates.population(K7, 'mutants', wrong)

    def test_ledger_subcases(self) -> None:
        import devloop_partition_gate as gates
        names = ['texas-example', 'x-or-joint-retry', 'x-tx-single-retry', *(str(i) for i in range(68))]
        base = [f'{name}: 1000 written values matched.' for name in names]
        base[-1] = '67: 1187544 written values matched.'
        audit = [f'{name}: 160 audit values matched on 4 paths.' for name in names[:3]]
        audit.extend(f'{name}: 2000 audit values matched on 1 paths.' for name in names[3:])
        audit[-1] = '67: 3680 audit values matched on 1 paths.'
        audit.append('facts: 71 plans, 3070 baseline years')
        for part, rows in (('first', base), ('audit', audit)):
            gates.population(K6, part, rows)
            for invalid in (rows[:-1], [rows[1], *rows[1:]], [rows[0].replace('0 ', '1 '), *rows[1:]]):
                with self.assertRaises(ValueError):
                    gates.population(K6, part, invalid)
