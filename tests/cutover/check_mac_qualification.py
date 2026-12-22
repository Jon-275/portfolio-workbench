"""Offline controls for the product's first-open and restore evidence."""
from copy import deepcopy
from unittest import TestCase


class MacQualification(TestCase):
    """Mutate the required observations without driving Excel."""

    def test_mac_qualification_receipt(self) -> None:
        """An empty optional analysis must not mask stale inputs or a prior result."""
        from mac_qualification import first_open, verify_open
        shape = [[''], [''], [61], [35], [95]]
        blocks = [['name', 'plan'], ['name', 'plan']]
        raw = [shape, blocks, [[''] * 7], [[''] * 22 for _ in range(55)], [[True], [False]]]
        good = first_open('current|none|none|none|0', raw)
        verify_open(good, ['name', 'plan'])
        for key in good:
            with self.subTest(missing=key), self.assertRaises(ValueError):
                verify_open({k: v for k, v in good.items() if k != key}, ['name', 'plan'])
        with self.assertRaisesRegex(ValueError, 'block 2, character 3'):
            verify_open(good | {'stored': ['name', 'plAn']}, ['name', 'plan'])
        for field, value in [('base', 'stale'), ('comparison', 'current'), ('market', 'missing'),
                             ('live', ['name']), ('shape', [None, None, 60, 35, 95])]:
            with self.subTest(field=field), self.assertRaises(ValueError):
                verify_open(good | {field: value}, ['name', 'plan'])
        for block, row, col in [(2, 0, 6), (3, 54, 21), (4, 0, 0)]:
            bad = deepcopy(raw)
            bad[block][row][col] = 0
            with self.assertRaises(ValueError):
                first_open('current|none|none|none|0', bad)
