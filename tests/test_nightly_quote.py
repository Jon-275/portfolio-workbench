"""Offline controls for the two live quote shards. No office process is needed here."""

from dataclasses import asdict
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import engine_fixture as fixture
import engine_parity as parity
import engine_quote_fixture as quote
import nightly_parity as nightly
import nightly_quote as adapter
import test_engine_quote_parity as contract


class NightlyQuote(unittest.TestCase):
    def setUp(self) -> None:
        """One fresh, two-request answer folder with a status, signed value and repeated request."""
        scratch = TemporaryDirectory()
        self.addCleanup(scratch.cleanup)
        self.folder = Path(scratch.name)
        self.values = {(1, 0, 1, 1): 7., (1, 0, 10, 1): 0., (1, 0, 10, 2): -0.}
        self.again = {key: value for key, value in self.values.items() if key[2] == 10}
        self.write('expected', self.values)
        self.write('actual', self.values)
        self.write('again', self.again)
        (self.folder / 'purity.txt').write_text('1 1\n')
        (self.folder / 'names.txt').write_text('households/tx-single 2027 #0\n')

    def write(self, name: str, rows: dict[fixture.Key, float]) -> None:
        """Write exactly the four-integer wire format used by Calc."""
        fixture.write_ledger(self.folder / f'{name}.txt', rows)

    def read(self, *, chained: bool = False) -> nightly.Measured:
        """Run the comparator without constructing an office profile."""
        result = nightly.Measured()
        adapter.measure_folder(result, self.folder, chained=chained)
        return result

    def test_answer_replay_and_purity_are_separate(self) -> None:
        found = self.read()
        self.assertEqual(found.compared, 6)
        self.assertEqual(found.refused_python, {'DrawAboveCapacity': 1})
        self.assertEqual(found.refused_vba, found.refused_python)
        self.assertEqual(nightly.shard_state(asdict(found))[0], 'pass')
        self.write('actual', {**self.values, (1, 0, 10, 2): 0., (1, 0, 1, 1): 17.})
        self.write('again', {(1, 0, 10, 1): 0.})
        (self.folder / 'purity.txt').write_text('1 0\n1 1\n')
        changed = self.read()
        self.assertEqual((changed.differing, changed.missing, changed.repeated), (3, 1, 1))
        self.assertEqual(changed.refused_vba, {'NotPorted': 1})
        self.assertIn('2027', {diff['year'] for diff in changed.first})
        self.assertIn('-0x0.0p+0', {diff['expected'] for diff in changed.first})
        self.assertEqual(nightly.shard_state(asdict(changed))[0], 'differ')

    def test_missing_extra_repeated_and_vector(self) -> None:
        self.write('actual', {**self.again, (1, 0, 2, 1): 7.})
        with (self.folder / 'again.txt').open('a') as handle:
            handle.write(fixture.ledger_line((1, 0, 10, 2), -0.))
        self.write('vector_expected', {(1, 0, 1, 0): 1.})
        self.write('vector', {(1, 0, 1, 0): 1.0000000000000002})
        found = self.read(chained=True)
        self.assertEqual((found.differing, found.missing, found.extra, found.repeated), (1, 1, 1, 1))
        self.assertEqual(found.refused_vba, found.refused_python)
        self.assertTrue(found.named)
        self.assertEqual(nightly.shard_state(asdict(found))[0], 'differ')

    def test_decimal_rows_are_exact_and_complete(self) -> None:
        for stem, row in [('percents', '1 56'), ('digits', '1 245 -3')]:
            (self.folder / f'{stem}_expected.txt').write_text(row + '\n')
            (self.folder / f'{stem}_actual.txt').write_text(row + '\n')
        found = nightly.Measured()
        adapter.decimals(found, self.folder)
        self.assertEqual(found.compared, 2)
        (self.folder / 'digits_actual.txt').write_text('1 245 -4\n1 245 -3\n')
        (self.folder / 'percents_actual.txt').write_text('')
        found = nightly.Measured()
        adapter.decimals(found, self.folder)
        self.assertEqual((found.differing, found.missing, found.repeated), (1, 1, 1))

    def test_caps_preserve_the_whole_amount_and_name_failures(self) -> None:
        inputs = fixture.fixture_households()[fixture.REFUSAL_HOUSEHOLD]
        expected = adapter.cap_fixture(self.folder, inputs)
        folder = self.folder / 'refusals'
        self.assertEqual((len(expected), sum(v != 'none' for v in expected.values())), (9, 5))
        lines = (folder / 'cases.txt').read_text().splitlines()
        values = []
        for line in lines:
            label, file, _, block, row, bits = line.split()
            blocks = fixture.read_blocks(folder / file)
            if block == '1':
                self.assertEqual((row, bits), ('12', '2146959360'))
            elif 'one_offs' in label:
                values.append(blocks['OneOffs'][0][1])
            else:
                values.append(blocks['Plan'][11][0])
        self.assertCountEqual(values, [1e12, -1e12, 1e12 + 1, -1e12 - 1, 8e12, -8e12, 8e12 + 1, -8e12 - 1])
        path = folder / 'actual.txt'
        path.write_text(''.join(f'{label}: {text}\n' for label, text in expected.items()))
        original = nightly.Measured()
        adapter.measure_caps(original, self.folder, expected)
        self.assertEqual(original.refused_python, {'InputAboveCap': 5})
        self.assertEqual(original.refused_vba, original.refused_python)
        path.write_text(path.read_text().replace('none', next(v for v in expected.values() if v != 'none'), 1))
        changed = nightly.Measured()
        adapter.measure_caps(changed, self.folder, expected)
        self.assertEqual(changed.differing, 1)
        self.assertIn('PlanInputs.values[12]', changed.first[0]['path'])

    def test_host_failure_or_missing_marker_cannot_pass(self) -> None:
        for state, target in [('failed', 'error'), ('timeout', 'timeout'), ('missing', 'missing-host')]:
            with patch.object(parity, 'create_profile', return_value=parity.Outcome(state, 0., 'fixture')) as host:
                self.assertEqual(adapter.run(1, 2, 30).state, target)
                host.assert_called_once()
        (self.folder / 'manifest.txt').write_text('tools_tree ' + quote.tools_tree() + '\n')
        for name in ('started', 'done'):
            (self.folder / f'{name}.txt').write_text(name)
        (self.folder / 'answered.txt').write_text('1')
        with patch.object(parity, 'run_macro', return_value=parity.Outcome('done', 0., '')) as macro:
            with self.assertRaisesRegex(ValueError, 'Incomplete'):
                adapter.launch(self.folder / 'profile', self.folder, 10., requests=2)
            self.assertEqual(adapter.launch(self.folder, self.folder, 0., requests=2).status, 'timeout')
            macro.assert_called_once()

    def test_primary_oracle_is_immutable(self) -> None:
        def overwrite(*args: object, **kwargs: object) -> parity.Outcome:
            (self.folder / 'expected.txt').write_text('')
            return parity.Outcome('done', 1., '')

        (self.folder / 'manifest.txt').write_text('tools_tree ' + quote.tools_tree() + '\n')
        for name in ('started', 'done'):
            (self.folder / f'{name}.txt').write_text(name)
        (self.folder / 'answered.txt').write_text('2')
        with patch.object(parity, 'run_macro', side_effect=overwrite):
            with self.assertRaisesRegex(ValueError, 'Changed quote fixture'):
                adapter.launch(self.folder / 'profile', self.folder, 10., requests=2)

    def test_partition_and_contract(self) -> None:
        for pair in ((0, 2), (3, 2), (1, 1), (2, 3)):
            with self.assertRaises(ValueError):
                adapter.run(*pair, 100.)
        self.assertEqual(adapter.PINS['compared'], 4_120_193)
        self.assertEqual(adapter.PINS['requests'], contract.END_STATE_COUNTS['requests'] + contract.END_STATE_CHAINED['requests'])
        self.assertEqual(adapter.PINS['values'], contract.END_STATE_COUNTS['values'] + contract.END_STATE_CHAINED['values'])
        self.assertEqual(adapter.PINS['refused'], 14_163)
        self.assertEqual(adapter.PINS['places'], 479029)
        self.assertEqual(adapter.PINS['again_values'], 287178)
        self.assertEqual(adapter.PINS['replayed'], 13926)
        self.assertEqual(quote.FIELD['status'], 1)
