"""Offline controls for the retained Texas captures. These tests never start a host."""
from dataclasses import replace
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

import engine_parity as parity
import market_thousand as runs


class Full(TestCase):
    def test_actual_request_uses_the_recorded_texas_plan(self):
        with TemporaryDirectory() as tmp:
            plan = runs.texas()
            folder = Path(tmp)
            self.assertEqual((plan.risk.pairs, plan.risk.seed, plan.risk.vary_inflation), (1000, 2026, False))
            self.assertEqual((plan.values[8], plan.values[53]), (35, 95))
            runs.write_full(folder, plan)
            self.assertIn('count_pairs 1000\ncount_strategy 0\n', (folder / 'manifest.txt').read_text())
            self.assertFalse((folder / 'returns.txt').exists())
            self.assertIn('EngineMarketRows', runs.market_full.sources())
            with self.assertRaises(ValueError):
                runs.write_full(folder, replace(plan, risk=replace(plan.risk, pairs=5)))

    def test_failed_whole_batch_never_resumes_from_partial_rows(self):
        with TemporaryDirectory() as tmp:
            out = Path(tmp)
            plan = runs.texas()
            self.enterContext(patch.object(runs, 'identity', return_value={'tree': 'tree'}))
            self.enterContext(patch.object(parity, 'soffice_version', return_value='LibreOffice stand-in'))
            self.enterContext(patch.object(parity, 'create_profile', return_value=parity.Outcome('done', .1)))
            self.enterContext(patch.object(parity, 'install_profile'))
            called = []

            def launch(profile, entry, env, *, done, started, limit):
                folder = done.parent
                self.assertEqual(limit, 10800)
                self.assertFalse((folder / 'numbers.txt').exists())
                called.append(folder)
                started.write_text('started')
                (folder / 'numbers.txt').write_text('partial')
                if len(called) == 1:
                    return parity.Outcome('timeout', limit, 'interrupted')
                done.write_text('done')
                (folder / 'answered.txt').write_text('1000')
                (folder / 'texts.txt').write_text('answers')
                return parity.Outcome('done', 2.)

            self.enterContext(patch.object(parity, 'run_macro', side_effect=launch))
            check = self.enterContext(patch.object(runs, 'check_full', return_value={'checked': 23}))
            with self.assertRaisesRegex(RuntimeError, 'interrupted'):
                runs.session(out, plan, None)
            check.assert_not_called()
            with self.assertRaises(ValueError):
                runs.session(out, plan, None)
            result = runs.session(out, plan, None, resume=True)
            self.assertEqual(len(called), 2)
            self.assertNotEqual(*called)
            self.assertEqual(result['counts'], {'checked': 23})
            self.assertEqual(result['attempt'], 2)
            self.assertEqual(runs.session(out, plan, None, verify=True), result)
            self.assertEqual(check.call_count, 2)
            self.assertEqual(len(called), 2)
            with patch.object(runs, 'identity', return_value={'tree': 'changed'}), self.assertRaises(ValueError):
                runs.session(out, plan, None, verify=True)
            with patch.object(parity, 'soffice_version', return_value='LibreOffice other'), self.assertRaises(ValueError):
                runs.session(out, plan, None, resume=True)
            for name in ('numbers.txt', 'answered.txt', 'manifest.txt', 'record/inputs.txt', 'started.txt'):
                path = called[-1] / name
                saved = path.read_bytes()
                path.write_bytes(saved + b'changed')
                with self.subTest(name=name), self.assertRaises(ValueError):
                    runs.session(out, plan, None, verify=True)
                path.write_bytes(saved)
            (called[-1] / 'error.txt').write_text('failed')
            with self.assertRaises(ValueError):
                runs.session(out, plan, None, verify=True)
            self.assertEqual(len(called), 2)

    def test_oracle_pins_include_all_rows_and_ranked_funding(self):
        rows, labels = runs.market_full._expected(runs.texas())
        self.assertEqual((len(rows), len(labels)), (281604, 4075))
        self.assertEqual([rows[4, i, 0, 1] for i in (4, 5, 6)], [675, 171, 299])
        self.assertEqual([rows[6, i, 0, 1] for i in (1, 2, 3)], [675, 171, 299])
        self.assertEqual(labels[4, 1, 0, 1], 'Updated 1,000 paired paths and 33 stress cases.')
        self.assertEqual((rows[4, 2, 0, 1], rows[4, 3, 0, 1]), (1000, 2026))
        self.assertEqual([rows[2, i, 0, 1] for i in range(1, 2034)], list(range(1, 2014))
                         + list(range(2101, 2114)) + list(range(2201, 2208)))


class Blocks(TestCase):
    def test_pair_aligned_execution_and_exact_stress_population(self):
        with self.assertRaises(ValueError):
            runs.jobs(0)
        with self.assertRaises(ValueError):
            runs.jobs(21)
        codes = []
        ranks = []
        for number in range(1, 21):
            job, *audits = runs.jobs(number)
            self.assertEqual(job.start, 1 + len(codes))
            self.assertEqual(len(job.codes), 102 if number < 20 else 95)
            codes.extend(job.codes)
            for audit in audits:
                self.assertEqual(len(audit.codes), 1)
                code, = audit.codes
                self.assertIn(code, job.codes)
                self.assertEqual(audit.start, 2 * code - 1)
                ranks.append(code)
        expected = [c for i in range(1, 1001) for c in (i, 1000 + i)]
        expected.extend([*range(2001, 2014), *range(2101, 2114), *range(2201, 2208)])
        self.assertEqual(codes, expected)
        self.assertCountEqual(ranks, (675, 171, 299))
        self.assertEqual(sum(runs.length(code) for code in codes + ranks), 122185)

    def test_manifest_and_true_stress_years(self):
        with TemporaryDirectory() as tmp:
            folder = Path(tmp)
            job, = runs.jobs(20)
            plan = runs.texas()
            runs.write_record(folder, plan, job)
            receipt = runs.fixture.read_manifest(folder, runs.RECORD_FIELDS)
            self.assertEqual((receipt.mode, receipt.counts), ('record', {'start': 1939, 'paths': 95}))
            self.assertFalse((folder / 'returns.txt').exists())
            self.assertEqual(tuple(map(int, (folder / 'codes.txt').read_text().splitlines())), job.codes)
            with self.assertRaises(ValueError):
                runs.write_record(folder, plan, replace(job, codes=job.codes[::-1]))
            with self.assertRaises(ValueError):
                runs.write_record(folder, replace(plan, values={**plan.values, 53: 126}), job)

    def test_changed_sign_missing_year_or_duplicate_never_pass(self):
        job = runs.jobs(4)[1]
        plan = runs.texas()
        lengths, audit, trial = runs.scenario_audit(plan, job.codes, pairs=1000)
        with TemporaryDirectory() as tmp, patch.object(runs, 'scenario_audit', return_value=(lengths, audit, trial)):
            folder = Path(tmp)
            runs.fixture.write_ledger(folder / 'trial.txt', trial)
            runs.fixture.write_ledger(folder / 'path_audit.txt', audit)
            correct = runs.check_record(folder, plan, job)
            self.assertEqual((correct['years'], correct['audit'], correct['rows']), (60, 2400, 1))
            target = folder / 'path_audit.txt'
            key = next(k for k, x in audit.items() if x == 0)
            for change in ({**audit, key: -audit[key]}, {k: v for k, v in audit.items() if k[2] != 60}):
                runs.fixture.write_ledger(target, change)
                with self.assertRaises(AssertionError):
                    runs.check_record(folder, plan, job)
            runs.fixture.write_ledger(target, audit)
            with target.open('a') as stream:
                stream.write(runs.fixture.ledger_line(key, audit[key]))
            with self.assertRaises(AssertionError):
                runs.check_record(folder, plan, job)

    def test_missing_block_duplicate_or_host_change_voids_aggregate(self):
        records = [dict(binding={'block': i, 'commit': 'one'}, host='LibreOffice one',
                        status='passed', counts=runs.block_counts(i), macro_s=1.) for i in range(1, 21)]
        self.assertEqual(runs.aggregate(records), {'counts': runs.POPULATION, 'macro_s': 20.,
                                                   'blocks': 20, 'suggested_full_s': 30})
        self.assertEqual(sum(item['counts']['audit'] for item in records), 4887400)
        for invalid in (records[:19], records[:19] + records[:1],
                        records[:19] + [dict(records[-1], host='LibreOffice two')],
                        records[:19] + [dict(records[-1], status='failed')],
                        records[:19] + [dict(records[-1], counts={})]):
            with self.assertRaises(ValueError):
                runs.aggregate(invalid)

    def test_replay_is_mandatory_and_shares_the_block_limit(self):
        main, rank = runs.jobs(4)
        counts = runs.block_counts(4)
        additional = dict(rows=1, ranked=1, years=60, trial=134, audit=2400, blanks=149, metadata=2)
        primary = {key: value - additional.get(key, 0) for key, value in counts.items()}
        with TemporaryDirectory() as tmp, patch.object(runs, 'one') as launch:
            launch.side_effect = [(primary, 580.), (additional, 3.)]
            actual = runs.capture(Path(tmp), object(), 4, 600, replay=False)
            self.assertEqual(actual, (counts, 583.))
            self.assertEqual([call.args[2:] for call in launch.call_args_list], [(main, 600.), (rank, 20.)])
            launch.side_effect = [(primary, 600.)]
            with self.assertRaisesRegex(runs.HostStopped, 'timeout'):
                runs.capture(Path(tmp), object(), 4, 600, replay=False)
            launch.side_effect = [(primary, 580.), ({}, 3.)]
            with self.assertRaisesRegex(ValueError, 'Changed market block'):
                runs.capture(Path(tmp), object(), 4, 600, replay=False)
