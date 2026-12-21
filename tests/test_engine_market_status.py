"""Candidate-only market freshness. Exercise dependencies separately from batch pricing."""
from __future__ import annotations

from unittest import TestCase

from openpyxl import Workbook, load_workbook

import engine_market_layout as layout
import engine_market_status as status
import native_results
import test_engine_status_formulas as calc

RANKS = ('Z12=1', 'Z13=2', 'Z14=2')
KEY = 'native-risk-v6|' + 'a' * 15200 + 'Plan'


def prior() -> dict[str, str]:
    """Read precisely the prior status and completeness rules before any candidate transformations."""
    entries: dict[str, str] = {}
    native_results._status(lambda cell, formula, style: entries.update({cell: formula[1:]}))
    return entries


class Binding(TestCase):
    def test_candidate_replaces_the_decision_only(self) -> None:
        """Check the exact set, helper size and all 26 original literal addresses."""
        old = prior()
        formulas = status.formulas(old['Z1'], RANKS)
        self.assertEqual(set(formulas), {'Z1', *(f'Z{r}' for r in range(15, 45))})
        self.assertTrue(all(0 < len(f) <= 800 for f in formulas.values()))
        self.assertEqual(len(set(layout.SETTING_ROWS)), 26)
        for row, source in enumerate(layout.SETTING_ROWS, 15):
            rule = formulas[f'Z{row}']
            address = f'Risk_Settings!$B${source}'
            self.assertIn(f'ISNUMBER({address})', rule)
            self.assertIn(f'ISFORMULA({address})', rule)
            self.assertIn(f'SIGN({address}-TEXT({address}', rule)
        self.assertIn('Engine_BaseStatus', formulas['Z1'])
        self.assertIn('Z5', formulas['Z44'])
        self.assertNotIn('Risk_Trials!', formulas['Z1'])
        with self.assertRaises(ValueError):
            status.formulas(old['Z1'] + '+0', RANKS)
        with self.assertRaises(ValueError):
            status.formulas(old['Z1'], RANKS[:-1])


class Live(calc.CalcTestCase):
    def test_precedence_and_invalid_equal_value_edits(self) -> None:
        """Recalculate a long context and every independent cause of noncurrent results."""
        book = Workbook()
        paths = book.active
        paths.title = 'Market_Paths'
        paths['BB3'], paths['AL3'] = KEY, 'OK'
        audits = book.create_sheet('Funding_Path_Data')
        for row in range(8, 11):
            audits[f'B{row}'], audits[f'GBH{row}'], audits[f'C{row}'] = KEY, KEY, 1
        values = {r: (r - 14) / 100 if 14 <= r <= 26 else 1 for r in layout.SETTING_ROWS}
        values.update({29: 2, 30: 137})
        cases = [('current', {}), ('stale', {'Y1': 'stale'}), ('stale', {'Y1': 'review'}),
                 ('stale', {'Y1': 'none'}), ('invalid', {'Y1': 'invalid'}), ('stale', {'Z8': KEY.lower()}),
                 ('incomplete', {'Z5': 'incomplete'}), ('incomplete', {'Z12': 2}),
                 ('missing', {'Z6': None}), ('missing', {'Y1': 'none', 'Z6': None}),
                 *((x, {'Y1': 'invalid', 'Z6': x}) for x in ('running', 'failed', 'cancelled')),
                 ('invalid', {'B30': True}), ('invalid', {'B30': '137'}), ('invalid', {'B30': None}),
                 ('invalid', {'B30': '=1/0'}), ('invalid', {'B24': -1}),
                 *(('invalid', {f'B{row}': f'={values[row]}'}) for row in layout.SETTING_ROWS)]
        rules = status.formulas(prior()['Z1'], RANKS)
        for i, (_, changes) in enumerate(cases):
            sheet = book.create_sheet(f'Trial{i}')
            settings = book.create_sheet(f'Assumptions{i}')
            for row, literal in values.items():
                settings[f'B{row}'] = literal
            for key, value in {'Y1': 'current', 'Z5': 'current', 'Z6': 'complete', 'Z8': KEY,
                               'Z10': 2, 'Z11': 137, 'Z12': 1, 'Z13': 2, 'Z14': 2, **changes}.items():
                (settings if key.startswith('B') else sheet)[key] = value
            for key, rule in rules.items():
                sheet[key] = '=' + rule.replace('Risk_Settings!', settings.title + '!').replace('Engine_BaseStatus', '$Y$1')
        path = self.scratch / 'market-status.xlsx'
        book.save(path)
        read = load_workbook(self.recalculated(path), data_only=True)
        for i, (expected, changes) in enumerate(cases):
            with self.subTest(case=i, edits=list(changes)):
                self.assertEqual(read[f'Trial{i}']['Z1'].value, expected)
