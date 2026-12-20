"""Joined reader and publication evidence for the example and twelve state cases."""

from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import base_population as population
from engine_fixture import encode_cell


class Population(unittest.TestCase):
    def test_coverage(self) -> None:
        """No substituted or duplicated case may stand in for a missing state/profile."""
        self.assertEqual(set(population.cases()), {'texas-example'} | {
            state + '-' + profile for state in ('ca', 'tx', 'fl', 'ks', 'mo', 'or') for profile in ('single', 'joint')})

    def test_checked_cells(self) -> None:
        """Check types as well as amounts and read every blank and every trailing element."""
        keys = [('Example', 5, 'A'), ('Example', 5, 'B'), ('Example', 5, 'C')]
        expected = dict(zip(keys, (0., '0', None), strict=True))
        good = [encode_cell(v) for v in expected.values()]
        with TemporaryDirectory() as temp:
            file = Path(temp) / 'sample.txt'
            file.write_text('\n'.join(good) + '\n')
            self.assertEqual(population.rectangle(file, keys, expected), expected)
            for spoiled in (good[::-1], good[:-1], good + ['b'], [good[1], good[0], 'b'],
                            [encode_cell(-0.), good[1], 'b']):
                file.write_text('\n'.join(spoiled) + '\n')
                with self.assertRaises(ValueError):
                    population.rectangle(file, keys, expected)

    def test_whole_copy(self) -> None:
        """Formula caches may change. Changed formulas, unrelated values and new cells must fail."""
        key = ('Other', 'Z9')
        original = {key: (12., 'A1+1'), ('Other', 'A1'): (11., None)}
        cached = {**original, key: (42., 'A1+1')}
        self.assertEqual(population.unchanged(original, cached, set()), 2)
        for after in ({**cached, key: (12., 'A1+2')}, {**cached, ('Other', 'A1'): (11.5, None)},
                      {**cached, ('Other', 'X3'): (2., None)}, {}):
            with self.assertRaises(ValueError):
                population.unchanged(original, after, set())
