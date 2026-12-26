"""A valid California plan can reach the step budget without a fault hook."""
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
import kernel_review as probe
import engine_fixture as fixture


class NaturalReview(TestCase):
    def test_one_of_five_paths_stops_and_the_last_path_repeats(self) -> None:
        with TemporaryDirectory() as tmp:
            folder = Path(tmp)
            expected = probe.prepare(folder)
            self.assertEqual([sum(k[0] == i for k in expected) for i in range(1, 6)],
                             [1182, 1182, 722, 1182, 1182])
            decision = {probe.rows.NAMES[j - 1]: value for (path, _, row, j), value in expected.items()
                        if path == 3 and row == probe.ledger_view.FIRST_ROW + 1
                        and probe.rows.FIELDS[j - 1].sheet == 'Funding_Detail'}
            self.assertEqual(decision, {'funding_detail.year': 2152., 'funding_detail.status': 3.,
                                        'funding_detail.conversion_pass': 0., 'funding_detail.review_rule': 2.,
                                        'funding_detail.review_piece': 600., 'funding_detail.review_detail': 7.})
            self.assertNotIn('cannot_post', (folder / 'manifest.txt').read_text())
            self.assertEqual((folder / 'returns.txt').read_text().splitlines()[0], 'count 5')
            self.assertFalse((folder / 'expected.txt').exists())
            file = folder / 'actual_ledger.txt'
            year_count = folder / 'answered.txt'
            year_count.write_text('9')
            fixture.write_ledger(file, expected)
            self.assertEqual(probe.verify(folder, expected), len(expected))
            for bad in (8, 10):
                year_count.write_text(str(bad))
                with self.assertRaises(ValueError):
                    probe.verify(folder, expected)
            year_count.write_text('9')
            for replace_with in (1, 2, 4, 5):
                other = {k: v for k, v in expected.items() if k[0] != 3}
                other.update({(3, *k[1:]): v for k, v in expected.items() if k[0] == replace_with})
                fixture.write_ledger(file, other)
                with self.assertRaises(ValueError):
                    probe.verify(folder, expected)
            fixture.write_ledger(file, expected)
            file.write_bytes(file.read_bytes() * 2)
            with self.assertRaises(ValueError):
                probe.verify(folder, expected)

            for path in range(1, 6):
                marker = next(key for key in expected if key[0] == path)
                for mode in ('changed', 'omitted', 'extra'):
                    broken = expected.copy()
                    if mode == 'changed':
                        broken[marker] += 1.
                    elif mode == 'omitted':
                        del broken[marker]
                    else:
                        broken[(path, 1, 7, marker[-1])] = 0.
                    fixture.write_ledger(file, broken)
                    with self.subTest(path=path, mode=mode), self.assertRaises(ValueError):
                        probe.verify(folder, expected)
