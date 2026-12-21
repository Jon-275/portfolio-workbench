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
        self.assertEqual((len(rows), len(labels)), (281601, 4075))
        self.assertEqual([rows[6, i, 0, 1] for i in (1, 2, 3)], [675, 171, 299])
        self.assertEqual(labels[4, 1, 0, 1], 'Updated 1,000 paired paths and 33 stress cases.')
        self.assertEqual((rows[4, 2, 0, 1], rows[4, 3, 0, 1]), (1000, 2026))
        self.assertEqual([rows[2, i, 0, 1] for i in range(1, 2034)], list(range(1, 2014))
                         + list(range(2101, 2114)) + list(range(2201, 2208)))
