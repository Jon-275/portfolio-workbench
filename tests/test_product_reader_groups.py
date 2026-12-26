"""Run a quarter of the live input refusals on a fresh candidate copy."""
from __future__ import annotations

import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import engine_candidate_workbook
import reader_refusal_census_live as live


def probes(group: str) -> tuple[live.Probe, ...]:
    """Pin the logical opening edit to the first position of the first group."""
    if group not in ('0', '1', '2', '3'):
        raise ValueError('ENGINE_READER_GROUP must be 0, 1, 2 or 3.')
    return tuple(live.PROBES[int(group)::4])


class Partition(unittest.TestCase):
    def test_exactly_one_host_per_probe(self) -> None:
        groups = [probes(str(i)) for i in range(4)]
        self.assertIs(groups[0][0], live.PROBES[0])
        names = [p.name for group in groups for p in group]
        self.assertEqual(len(names), 61)
        self.assertEqual(len(set(names)), len(names))
        self.assertCountEqual(names, [p.name for p in live.PROBES])
        for invalid in ('', '-1', '4', ' 1', '00', 'all'):
            with self.subTest(group=invalid), self.assertRaises(ValueError):
                probes(invalid)


class ReaderGroup(unittest.TestCase):
    def test_production_reader(self) -> None:
        group = os.environ['ENGINE_READER_GROUP']
        cases = probes(group)
        book = engine_candidate_workbook.candidate()
        with TemporaryDirectory(prefix='reader-') as scratch:
            root = Path(os.environ.get('ENGINE_READER_EVIDENCE', scratch)).resolve()
            live.exercise(book, root / f'group-{group}', cases=cases)
        print(f'Reader group {group}: {len(cases)} edits and restores verified.')


if __name__ == '__main__':
    unittest.main()
