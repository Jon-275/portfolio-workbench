"""Faults for the native-only receipt gates. These tests never launch a workbook application."""

from copy import deepcopy
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, call, patch

from test_native_isolation import observations

import native_base_plan as base
import native_product_receipts as receipts


def probes() -> list[dict[str, str]]:
    """Independent expected witnesses for the original balance and its two neighbours."""
    return [dict(formula=f'formula|{step}|invalid|#N/A|0', literal=f'literal|{step}|invalid|#N/A|0',
                 outcome='failed|Calculation stopped. Enter at most 15 significant digits at Plan Inputs!D23',
                 after=f'literal|{step}|invalid|#N/A|0', restored='current') for step in (-1, 1)]


class NativeProducts(unittest.TestCase):
    def test_two_real_seventeen_digit_edits_without_copy_or_popups(self) -> None:
        trial = Mock(pid='321')
        observations = probes()
        trial.call.side_effect = [item[k] for item in observations for k in ('formula', 'literal', 'after', 'restored')]
        trial.run.return_value = observations[0]['outcome']
        self.assertEqual(base.transfers(trial, 20000), observations)
        self.assertEqual(trial.run.call_args_list, [call(0, 0, 'failed', 'Plan Inputs!D23')] * 2)
        for offset, ticks in [(0, '-1'), (4, '1')]:
            self.assertEqual(trial.call.call_args_list[offset:offset + 3],
                             [call('precision-transfer', '321', stage, ticks)
                              for stage in ('formula', 'literal', 'after')])
        script = base.native.SCRIPT.read_text('ascii').split('if actionName is "precision-transfer" then')[1]
        block = script.split('if actionName is "precision" then')[0]
        for required in ['has formula', 'value2', 'pgrep', 'input-check.xlsm', 'L39', '274877906944']:
            self.assertIn(required, block)
        for forbidden in ['clipboard', 'calculate\n', 'display alerts', 'run VB macro', 'set automation security']:
            self.assertNotIn(forbidden, block)

    def test_missing_or_mistyped_transfer_never_passes(self) -> None:
        record = dict(statuses=['current', 'stale'] + ['invalid', 'stale'] * 4 + ['current'], transfers=probes())
        receipts.precision(record)
        for field in ('statuses', 'transfers'):
            for i in range(len(record[field])):
                bad = deepcopy(record)
                del bad[field][i]
                with self.assertRaises(ValueError):
                    receipts.precision(bad)
        for field, old, new in [('literal', 'literal', 'formula'), ('after', '-1', '1'),
                                ('formula', 'invalid', 'stale'), ('outcome', 'D23', 'D230'),
                                ('outcome', 'failed', 'done'), ('after', '#N/A', 'error'),
                                ('restored', 'current', 'stale')]:
            bad = deepcopy(record)
            bad['transfers'][0][field] = bad['transfers'][0][field].replace(old, new)
            with self.subTest(field=field), self.assertRaises(ValueError):
                receipts.precision(bad)

    def test_reopened_is_a_strict_extension_of_the_base_observations(self) -> None:
        captures = {tag: {'before': f'{status}|{rows}|dirty', 'after': f'{status}|{rows}|saved'}
                    for tag, (status, rows) in base.STATES.items()}
        opened = {tag: {**item, 'reopened': item['before']} for tag, item in captures.items()}
        records = dict(observations=opened, source='same')
        receipts.reopens(dict(observations=captures, source='same'), records)
        for tag in opened:
            for phase in ('before', 'after', 'reopened'):
                wrong = deepcopy(records)
                wrong['observations'][tag][phase] = 'current|62|saved'
                with self.assertRaises(ValueError):
                    receipts.reopens(dict(observations=captures, source='same'), wrong)
        with self.assertRaises(ValueError):
            receipts.reopens(dict(observations=captures, source='other'), records)

    def test_duplicate_fields_and_wrong_identity(self) -> None:
        with TemporaryDirectory() as d:
            path = Path(d) / 'receipt.json'
            path.write_text('{"source":"bad","source":"ok"}')
            with self.assertRaises(ValueError):
                receipts.read(path, {'source': 'ok'})
            path.write_text('{"source":"ok","driver":"old"}')
            with self.assertRaises(ValueError):
                receipts.read(path, {'source': 'ok', 'driver': 'new'})

    def test_reject_cross_candidate_or_bad_sentinel_even_with_passed_header(self) -> None:
        identity = dict(source='a' * 64, script='b' * 64, driver='c' * 64, commit='d' * 40)
        with TemporaryDirectory() as d, patch.object(receipts.isolation, 'identity', return_value={
                k: v for k, v in identity.items() if k != 'source'}):
            folder = Path(d)
            start = dict(**identity, modes=['manual', 'automatic'])
            (folder / 'started.json').write_text(json.dumps(start))
            (folder / 'passed.json').write_text(json.dumps(dict(**start, build='16.118.1', macos='26.1',
                                                               not_checked=base.native.NOT_CHECKED)))
            for mode in start['modes']:
                data = dict(control='e' * 64, source=identity['source'], lines=observations(mode), stderr='', returncode=0)
                (folder / f'{mode}.json').write_text(json.dumps(data))
            expected = dict(**identity, build='16.118.1', macos='26.1')
            receipts.isolation_modes(folder, expected)
            for change in ({'source': 'f' * 64}, {'build': '16.118.2'}, {'commit': 'e' * 40}):
                with self.assertRaises(ValueError):
                    receipts.isolation_modes(folder, {**expected, **change})
            data['lines'][1] = data['lines'][1].replace('22|22', '22|23')
            (folder / 'automatic.json').write_text(json.dumps(data))
            with self.assertRaises(ValueError):
                receipts.isolation_modes(folder, expected)

    def test_precision_stops_on_a_lost_low_bit_before_running_the_model(self) -> None:
        trial = Mock(pid='321')
        trial.call.side_effect = ['formula|-1|invalid|#N/A|0', 'literal|0|invalid|#N/A|0']
        with self.assertRaises(ValueError):
            base.transfers(trial, 20000)
        trial.run.assert_not_called()
