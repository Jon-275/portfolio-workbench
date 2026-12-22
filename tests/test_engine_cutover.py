"""Check the first-open workbook on the platform that built it."""
from copy import deepcopy
from unittest import TestCase

from cutover.shipped_ledger import inspect_example
from fresh_risk_fixture import fresh_risk_workbook


class Cutover(TestCase):
    """Acceptance for the shipped plan and its initial calculation state."""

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

    def test_shipped_values_equal_python(self) -> None:
        """Read the full saved opening, active years and unused tail against entered inputs."""
        receipt = inspect_example(fresh_risk_workbook())
        self.assertEqual((receipt['positions'], receipt['differences']), (52_164, 0))
        self.assertEqual((receipt['base'], receipt['market'], receipt['conversion']), ('current', 'none', 'none'))
        self.assertEqual(receipt['last_age'] - receipt['first_age'], receipt['years'])

    def test_reconciled_runs_from_the_mac_evidence(self) -> None:
        """The site must count one audited Example and the twelve ordered Mac market cases."""
        from cutover.check_site_runs import check_site_runs

        check_site_runs(self)
