"""Offline controls for the resumable K7c matrix. Never start a host here."""

from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import engine_fixture as fixture
import market_matrix as matrix


class Matrix(unittest.TestCase):
    def test_settings_never_split_modes_across_workers(self) -> None:
        jobs = matrix.settings()
        self.assertEqual(len(jobs), 52)
        self.assertEqual(len({job.name for job in jobs}), 52)
        self.assertEqual({job.inputs.risk.seed for job in jobs}, {2026, 4294967295})
        self.assertEqual({job.inputs.risk.vary_inflation for job in jobs}, {True, False})
        self.assertTrue(all(len(job.codes) == 43 for job in jobs))
        self.assertEqual(len(matrix.MODES), 3)
        split = [job.name for i in range(4) for job in jobs[i::4]]
        self.assertCountEqual(split, [job.name for job in jobs])

    def test_counters_count_three_replays_and_both_facts_routes(self) -> None:
        self.assertEqual(matrix.counters('normal', 2), [1, 8, 41, 45, 44, 2])
        self.assertEqual(matrix.counters('no-reuse', 2), [1, 8, 41, 45, 46, 0])
        self.assertEqual(matrix.counters('no-facts-reuse', 2), [18, 13, 46, 93, 46, 0])
        for mode in matrix.MODES:
            sources = matrix.instrument(mode)
            # Fixed and flexible unpaired paths use different calls to the same draw routine.
            draw = sources['EnginePaths'].split('Private Sub MarketPath(', 1)[1].split('End Sub', 1)[0]
            self.assertEqual(draw.count('MatrixDraws = MatrixDraws + 1'), 1)
            self.assertEqual(sources['EnginePaths'].count('MatrixDraws = MatrixDraws + 1'), 1)
            self.assertIn('MatrixTape rates', sources['EngineKernel'])
            self.assertIn('MatrixTape mRates', sources['EngineMarket'])
            self.assertIn('MatrixFacts = MatrixFacts + 1', sources['EngineFacts'])

    def test_tape_and_replays_bind_ordinal_code_and_year(self) -> None:
        tape = matrix.Tape()
        codes = matrix.export.run_codes(5)
        for i, code in enumerate(codes):
            tape.record(i, code, [(2027, 1.02)], [(0., 0., -0., 0.)])
        rows = tape.ledger((1, 3, 5))
        self.assertEqual(len(rows), 46 * 6)
        for step, code in ((2, 1001), (44, 1), (45, 3), (46, 5)):
            self.assertEqual(rows[step, code, 1, 1], 2027.)
            self.assertEqual(rows[step, code, 1, 5].hex(), (-0.).hex())
        self.assertNotEqual(rows, tape.ledger((1, 3, 4)))

    def test_no_signed_zero_substitution_or_duplicate(self) -> None:
        with TemporaryDirectory() as temp:
            path = Path(temp) / 'trial.txt'
            rows = {(1, 0, 0, 1): -0.}
            fixture.write_ledger(path, rows)
            matrix.compare(path, rows, ['value'])
            with self.assertRaises(AssertionError):
                matrix.compare(path, {(1, 0, 0, 1): 0.}, ['value'])
            path.write_bytes(path.read_bytes() * 2)
            with self.assertRaises(AssertionError):
                matrix.compare(path, rows, ['value'])

    def test_receipt_cannot_mask_changed_evidence_or_build(self) -> None:
        with TemporaryDirectory() as temp:
            folder = Path(temp)
            for name in matrix.OUTPUTS + matrix.PROBES:
                (folder / name).write_text('ok')
            held = matrix.identity(folder, 'tree', 'normal', 'texas')
            self.assertNotEqual(held, matrix.identity(folder, 'tree', 'normal', 'tx-single'))
            self.assertNotEqual(held, matrix.identity(folder, 'other', 'normal', 'texas'))
            self.assertNotEqual(held, matrix.identity(folder, 'tree', 'no-reuse', 'texas'))
            (folder / 'numbers.txt').write_text('bad')
            self.assertNotEqual(held, matrix.identity(folder, 'tree', 'normal', 'texas'))

    def test_full_modes_use_the_actual_array_builder_and_harness(self) -> None:
        import market_full
        self.assertEqual(tuple(matrix.MODES), market_full.MODES)
        for mode in matrix.MODES:
            sources = matrix.instrument(mode)
            self.assertEqual(sources['EngineMarketRows'], market_full.sources()['EngineMarketRows'])
            self.assertIn('MatrixBegin folderName', sources['ParityMarket'])
            self.assertIn('MatrixFinish folderName', sources['ParityMarket'])
            self.assertNotIn('ProbeBatch', sources['ParityMarket'])
        self.assertIn('numbers.txt', matrix.OUTPUTS)
        self.assertIn('texts.txt', matrix.OUTPUTS)
        self.assertIn('manifest.txt', matrix.OUTPUTS)
