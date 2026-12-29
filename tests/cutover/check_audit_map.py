"""Focused checks of the cutover ledger address map, without any workbook host."""
from __future__ import annotations

from copy import deepcopy
import unittest

from cutover.audit_map import address_map, household


class AuditMap(unittest.TestCase):
    """Use the first posting, a shifted column, and a separately recorded summary."""

    def test_address(self) -> None:
        """The first plan year follows the opening and the old letter selects the Python field."""
        fields = [{'name': 'test', 'sheet': 'Projection', 'column': 'AB', 'v170_column': 'AA'}]
        self.assertEqual(address_map(fields, {'Projection': {'AA': '0x0.0p+0'}}),
                         [('Projection', 'AA', 'test')])
        for changed in ([], fields * 2, [dict(fields[0], v170_column='AB')]):
            with self.assertRaises(ValueError):
                address_map(changed, {'Projection': {'AA': '0x0.0p+0'}})

    def test_posting(self) -> None:
        """Do not silently shift a missing, reordered or wrong-household ledger."""
        name = 'audit-age-base'
        case = {'id': 'age/base', 'checks': [{'cell': 'Summary!B8', 'v170': 'Original', 'status': 'control'},
                                             {'cell': 'Projection!AA6', 'v170': 1, 'status': 'fixed'}]}
        meta = {'household': name, 'kind': 'audit', 'key': case['id']}
        years = [{'year': 2027, 'audit': {'Projection': {'AA': '0x1.0p+0'}}}]
        model = dict(meta, ledger={'years': years})
        ledger = dict(meta, first_row=5, cells={'Projection': {'B': [2026, 2027], 'AA': [0, 1]}})
        fields = [('Projection', 'AA', 'test')]
        row = household(case, model, ledger, fields)
        self.assertEqual(row['mapped'], 1)
        self.assertEqual(row['checks'][1]['path'], 'ledger.years[0].audit.Projection.AA')
        self.assertIsNone(row['checks'][0]['path'])
        self.assertEqual(row['values'], [[float(1).hex()]])
        for changed in (dict(ledger, key='wrong'), dict(ledger, first_row=6), deepcopy(ledger)):
            if changed == ledger:
                changed['cells']['Projection']['B'][1] += 1
            with self.assertRaises(ValueError):
                household(case, model, changed, fields)
