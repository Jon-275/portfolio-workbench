"""Offline K7 acceptance. Set ENGINE_MARKET_RECEIPTS to the parent of observed/ and thousand/.

Run just Controls for negative witnesses without external captures. The complete test
requires the actual receipts. To reprice directly use python -m test_market_matrix_receipts DIR.
"""

from __future__ import annotations

import argparse
from hashlib import sha256
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import market_matrix_receipts as review


class Controls(unittest.TestCase):
    """Incomplete, mixed, stale and modified evidence must never count as parity."""

    def test_expected_partition(self) -> None:
        names = review.expected_names()
        self.assertEqual(len(names), 156)
        self.assertIn('ca-single-seed-2026-vary-on-normal', names)
        self.assertIn('or-joint-seed-4294967295-vary-off-no-facts-reuse', names)
        with TemporaryDirectory() as temp:
            root = Path(temp)
            for name in names:
                (root / name).mkdir()
            self.assertEqual(review.inventory(root, names), [])
            prior = root / (min(names) + '.attempt-abc')
            prior.mkdir()
            self.assertEqual(review.inventory(root, names), [prior.name])
            (prior / 'receipt.json').touch()
            with self.assertRaises(ValueError):
                review.inventory(root, names)
            (prior / 'receipt.json').unlink()
            (root / max(names)).rename(root / 'extra')
            with self.assertRaises(ValueError):
                review.inventory(root, names)

    def test_harness_dependencies_include_indirect_imports(self) -> None:
        """Require every test module reachable from a producer, even under a local import."""
        import ast

        files = {p.stem: p for p in Path(__file__).parent.glob('*.py')}
        todo = ['market_matrix', 'market_thousand']
        seen = set()
        while todo:
            name = todo.pop()
            if name not in files or name in seen:
                continue
            seen.add(name)
            for node in ast.walk(ast.parse(files[name].read_text())):
                if isinstance(node, ast.Import):
                    todo.extend(i.name.split('.')[0] for i in node.names)
                elif isinstance(node, ast.ImportFrom) and node.module:
                    todo.append(node.module.split('.')[0])
                elif isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute):
                    if node.func.attr == 'import_module':
                        todo.append(ast.literal_eval(node.args[0]))
        self.assertCountEqual(review.HARNESS, seen)
        self.assertIn('tools', review.SOURCES)
        self.assertNotIn('tests', review.SOURCES)

    def test_source_binding(self) -> None:
        with patch.object(review, 'git', side_effect=[review.TREE, 'tools/vba/engine/EnginePaths.bas']):
            with self.assertRaisesRegex(ValueError, 'EnginePaths'):
                review.require_source()
        with patch.object(review, 'git', return_value='0' * 40):
            with self.assertRaisesRegex(ValueError, 'tree'):
                review.require_source()

    def test_exact_json_and_time_types(self) -> None:
        with TemporaryDirectory() as temp:
            path = Path(temp) / 'receipt.json'
            for text in ('{"status":"failed","status":"passed"}', '{"limit_s":NaN}', '{"t":Infinity}'):
                path.write_text(text)
                with self.assertRaises(ValueError):
                    review.read(path)
        for quantity in (True, 0, -1, float('inf'), float('nan')):
            with self.assertRaises(ValueError):
                review.seconds(quantity)
        with self.assertRaises(ValueError):
            review.same({'skipped': False}, {'skipped': 0}, 'counts')

    def test_matrix_reprices_signed_values_and_rechecks_inputs(self) -> None:
        import market_matrix as matrix
        import market_thousand as runs
        import engine_fixture as fixture
        import market_full
        from test_market_rows import KEY, STAMP, expected

        setting = next(s for s in matrix.settings() if s.name == 'ca-single seed 2026 vary on')
        numbers, texts = expected(matrix.batch.captures(setting.inputs, KEY, STAMP))
        tapes, meta = matrix.oracle(setting.inputs)
        with TemporaryDirectory() as temp:
            root = Path(temp)
            path = root / 'ca-single-seed-2026-vary-on-normal'
            household = market_full.opening.run_household('ca-single', setting.inputs)
            market_full.write_request(path, household)
            for name, content in zip(runs.MARKERS, ('started', 'done', '5'), strict=True):
                (path / name).write_text(content)
            fixture.write_ledger(path / 'numbers.txt', numbers)
            (path / 'texts.txt').write_text(''.join(f'{b} {r} {c} {v}\n' for (b, r, _, c), v in texts.items()))
            fixture.write_ledger(path / 'matrix_tape.txt', tapes['matrix_tape.txt'][0])
            (path / 'matrix_counts.txt').write_text('1\n8\n41\n45\n42\n4\n')
            result = matrix.check(path, 'normal', tapes, meta, setting.inputs, False)
            record = dict(identity=matrix.identity(path, review.TREE, 'normal', setting.name),
                          seconds=300., measured=result)
            receipt = path / 'receipt.json'
            receipt.write_text(json.dumps(record))
            args = (path, setting, 'normal', household, tapes, meta)
            self.assertEqual(review.observed(*args)['measured']['reused'], 4)
            for filename in ('record/inputs.txt', 'started.txt', 'done.txt', 'matrix_counts.txt', 'numbers.txt'):
                item = path / filename
                raw = item.read_bytes()
                item.write_bytes(raw + b'changed')
                with self.assertRaises(ValueError):
                    review.observed(*args)
                item.write_bytes(raw)
            # Even recomputing a checksum after corruption cannot make a wrong number pass.
            key = next(k for k, v in numbers.items() if v == 0.)
            numbers[key] = -0.
            fixture.write_ledger(path / 'numbers.txt', numbers)
            record['identity']['outputs']['numbers.txt'] = sha256((path / 'numbers.txt').read_bytes()).hexdigest()
            receipt.write_text(json.dumps(record))
            with self.assertRaisesRegex(ValueError, 'differ'):
                review.observed(*args)

    def test_raw_texas_block_and_missing_ranked_replay(self) -> None:
        """The fourth block includes rank 171, which must have its own exact independent audit."""
        import market_thousand as runs
        import engine_fixture as fixture

        plan = runs.texas()
        with TemporaryDirectory() as temp:
            root = Path(temp)
            (root / '.lock').touch()
            attempt = root / 'attempt-0001'
            data = attempt / 'capture'
            jobs = runs.jobs(4)
            self.assertEqual(jobs[1].codes, (171,))
            for job in jobs:
                folder = data / f'start-{job.start}-{len(job.codes)}'
                runs.write_record(folder, plan, job)
                for name, token in zip(runs.MARKERS, ('started', 'done', str(len(job.codes))), strict=True):
                    (folder / name).write_text(token)
                _, audit, trial = runs.scenario_audit(plan, job.codes, pairs=1000)
                fixture.write_ledger(folder / 'path_audit.txt', audit)
                fixture.write_ledger(folder / 'trial.txt', trial)
            record = dict(binding=review.binding(4), host=review.HOST, attempt=1, limit_s=1500.,
                          status='passed', total_s=850., macro_s=830., counts=runs.block_counts(4),
                          files=runs.files(data))
            receipt = attempt / 'receipt.json'
            receipt.write_text(json.dumps(record))
            with patch.object(runs, 'invoke', side_effect=AssertionError('Unexpected host call')):
                self.assertEqual(review.session(root, plan, 4), record)
                (data / 'start-341-1').rename(data / 'start-342-1')
                record['files'] = runs.files(data)
                receipt.write_text(json.dumps(record))
                with self.assertRaisesRegex(ValueError, 'Wrong path block'):
                    review.session(root, plan, 4)

    def test_recovery_and_full_identity(self) -> None:
        with TemporaryDirectory() as temp:
            path = Path(temp) / 'full'
            path.mkdir()
            (path / '.lock').touch()
            prior = path / 'attempt-0001'
            prior.mkdir()
            record = dict(binding=review.binding(None), status='failed', host=review.HOST, attempt=1,
                          limit_s=21600., error='time', total_s=21610.)
            (prior / 'receipt.json').write_text(json.dumps(record))
            with self.assertRaises(ValueError):
                review.session(path, None, None)
            final = path / 'attempt-0002'
            (final / 'capture').mkdir(parents=True)
            good = dict(record, status='passed', attempt=2, macro_s=100., files={}, counts=review.FULL)
            good.pop('error')
            receipt = final / 'receipt.json'
            receipt.write_text(json.dumps(good))
            with patch.object(review.runs, 'capture', return_value=(review.FULL, 0.)) as checked:
                self.assertEqual(review.session(path, None, None), good)
                self.assertTrue(checked.call_args.kwargs['replay'])
                for changed in (dict(host='LibreOffice other'), dict(binding=review.binding(20)),
                                dict(status='running'), dict(macro_s=21601.), dict(total_s=5.),
                                dict(attempt=1), dict(counts={**review.FULL, 'cells': 595819})):
                    receipt.write_text(json.dumps({**good, **changed}))
                    with self.assertRaises(ValueError):
                        review.session(path, None, None)


class Acceptance(unittest.TestCase):
    """Normal Devloop acceptance requires all 177 sessions."""

    def test_all_receipts(self) -> None:
        folder = os.environ.get('ENGINE_MARKET_RECEIPTS')
        self.assertTrue(folder, 'Set ENGINE_MARKET_RECEIPTS to the retained observed/ and thousand/ parent.')
        print(json.dumps(review.verify(Path(folder)), sort_keys=True), flush=True)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    print(json.dumps(review.verify(parser.parse_args().folder), indent=2, sort_keys=True))
