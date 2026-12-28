"""Synthetic full-size ledger inputs for the I7 perturbation reader."""
from __future__ import annotations

import json
from unittest import TestCase

from cutover.host_fields import compare
from risk_engine import ledger


def blank() -> dict:
    """Build a blank view from the engine's generated coordinate constants."""
    return {(sheet, row, field.column): None for sheet, fields in ledger.COLUMNS.items()
            for field in fields for row in range(ledger.FIRST_ROW, ledger.LAST_ROW + 1)}


class HostFields(TestCase):
    """The reader must neither lose a coordinate nor silently equate unlike types."""

    def test_exact_fields(self) -> None:
        """Retain one-ulp changes, both zero signs, blank, text and Boolean distinctions."""
        original = blank()
        changed = dict(reversed(original.items()))
        for col, old, new in [('A', 1., 1.0000000000000002), ('B', 0., -0.), ('C', False, 0),
                              ('D', None, ''), ('E', 1, '1'), ('F', 2., 2)]:
            original['Projection', 5, col] = old
            changed['Projection', 5, col] = new
        changed['Projection', 130, 'A'] = 1.
        changed['Funding_Detail', 130, 'A'] = 5.
        report = compare(original, changed)
        self.assertEqual(json.loads(json.dumps(report, allow_nan=False)), report)
        self.assertEqual(report['positions'], 58968)
        self.assertEqual(report['changed'], 7)
        self.assertEqual(report['fields'], ['Funding_Detail!A', *('Projection!' + c for c in 'ABCDE')])
        self.assertEqual([entry['cell'] for entry in report['first']], [f'Projection!{c}5' for c in 'ABCDE'])
        self.assertEqual(report['first'][0]['changed'], {'kind': 'number', 'value': '0x1.0000000000001p+0'})
        self.assertEqual(report['first'][1]['changed']['value'], '-0x0.0p+0')
        self.assertEqual(report['first'][2]['baseline'], {'kind': 'bool', 'value': False})
        self.assertEqual(report['first'][3]['baseline'], {'kind': 'blank', 'value': None})
        self.assertEqual(compare(original, original), dict(positions=58968, changed=0, fields=[], first=[]))

    def test_exact_coverage(self) -> None:
        """Reject identical omissions and count-preserving substitutions on either side."""
        full = blank()
        short = full.copy()
        del short['Cash_Flow', 130, 'A']
        with self.assertRaises(ValueError):
            compare(short, short)
        for key in [('Cash_Flow', 131, 'A'), ('Cash_Flow', 130., 'A'), ('Summary', 130, 'A')]:
            with self.subTest(key=key), self.assertRaises(ValueError):
                compare(full, {**short, key: None})
        with self.assertRaises(ValueError):
            compare({**full, ('Projection', 4, 'A'): None}, full)

    def test_invalid_values(self) -> None:
        """Refuse malformed numbers and unknown cell types even at identical positions."""
        view = blank()
        for value in (float('inf'), float('-inf'), float('nan'), 2**53 + 1, ['1']):
            view['Projection', 5, 'A'] = value
            with self.subTest(value=value), self.assertRaisesRegex(ValueError, 'Projection!A5'):
                compare(view, view)
