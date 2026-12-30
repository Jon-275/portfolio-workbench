"""Separate boolean publication from Calc's numeric formula import."""
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

import conversion_transaction_flags as flags
import engine_state_mac as native
import python_baseline as baseline
from workbook_formulas import FormulaView


class Flags(TestCase):
    def test_six_raw_logical_cells_preserve_boolean_type(self):
        self.assertEqual(set(flags.CASES), {f'{a}-{b}' for a in ('B5', 'B21', 'B36') for b in ('true', 'false')})
        with TemporaryDirectory() as tmp:
            for name, (address, expected) in flags.CASES.items():
                path = Path(tmp) / f'{name}.xlsm'
                flags.prepare(baseline.published_workbook(), path, address, expected)
                with FormulaView(path) as view:
                    cell = view.cell('Income_Targeting', address)
                    self.assertIs(cell.value, expected)
                    self.assertFalse(cell.is_formula)

    def test_native_literal_and_both_contexts_required(self):
        for address, value in flags.CASES.values():
            actual = flags.native_answer(address, value)
            self.assertIn(f'vl{int(value)}|', actual)
            self.assertTrue(actual.endswith({'B5': '1:1', 'B21': '4:2', 'B36': '2:4'}[address]))
            self.assertNotEqual(actual, flags.native_answer(address, not value))
        script = flags.reader(native.SCRIPT.read_text())
        part = script.split('if actionName is "comparison-flag" then')[1].split('if actionName is "close" then')[0]
        for check in ('considering case', 'item 4 of argv', 'has formula', 'boolean', 'H104', 'H105', 'G58', 'H58'):
            self.assertIn(check, part)
        self.assertNotIn('save ', part)
        self.assertNotIn('set value', part)
        with self.assertRaises(ValueError):
            flags.reader('')

    def test_calc_cannot_receive_credit_for_a_coerced_number(self):
        for address, value in flags.CASES.values():
            result = f'call CalculatePlan -> failed|The base plan was retained. Comparison stopped. Check Income_Targeting!{address}'
            seen = flags.calc_import(address, value)
            flags.require_refusal(result, seen, address, value)
            for bad in (result.replace('failed', 'done'), result.replace(address, 'B7'), result.replace('Check', 'Wrong')):
                with self.assertRaises(ValueError):
                    flags.require_refusal(bad, seen, address, value)
            with self.assertRaises(ValueError):
                flags.require_refusal(result, flags.calc_import(address, not value), address, value)
