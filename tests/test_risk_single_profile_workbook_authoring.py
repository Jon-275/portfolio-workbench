"""Check the household profile input of the draft: its cells, its checks, its validation and protection."""

import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest

from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tools'))

import filing_profile
import input_order
import input_validation
import model_plan
import workbook_protection


class SingleProfileWorkbookAuthoring(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        """Compile the one draft the build starts from."""
        with TemporaryDirectory() as folder:
            output = Path(folder) / 'plan.json'
            result = subprocess.run([sys.executable, str(ROOT / 'tools/model_plan.py'), model_plan.OPTION,
                                     str(ROOT / 'workbook/build-template.xlsx'), str(output)],
                                    capture_output=True, text=True)
            if result.returncode:
                raise AssertionError(result.stderr)
            cls.plan = json.loads(output.read_text())['cells']

    def test_household_and_tax_filing_use_separate_annual_cells(self) -> None:
        """The household profile is its own input with its own checks, and its own column on Projection.

        The engine writes the column; the draft holds its header over blank rows.
        """
        inputs = self.plan['Inputs']
        self.assertEqual([inputs[f'{column}137'] for column in 'DEF'], [input_order.relay(f'{column}137') for column in 'DEF'])
        self.assertEqual(inputs['B137'], '=INDEX($D$137:$F$137,1,$B$4)')
        self.assertIn('EXACT(B137,"Joint")', inputs['B71'])
        self.assertIn('EXACT(B137,"Single")', inputs['B71'])
        self.assertIn("ISFORMULA('Plan Inputs'!$D$10)", inputs['B71'])
        self.assertIn('B97<>1', inputs['B71'])
        self.assertIn('B121<>1', inputs['B71'])
        annual = self.plan['Projection']
        self.assertEqual(annual['CH4'], filing_profile.HOUSEHOLD_LABEL)
        self.assertEqual([annual[address] for address in ('CH5', 'CH6', 'F5', 'D6', 'N6', 'AW6')], [''] * 6)

    def test_input_profile_validation_and_protection_are_opt_in(self):
        namespace = workbook_protection.X
        root = etree.Element(namespace + 'worksheet')
        data = etree.SubElement(root, namespace + 'sheetData')
        row = etree.SubElement(data, namespace + 'row', r='137')
        cell = etree.SubElement(row, namespace + 'c', r='B137')
        etree.SubElement(cell, namespace + 'f').text = 'INDEX($D$137:$F$137,1,$B$4)'
        self.assertTrue({'D137', 'E137', 'F137'} <= workbook_protection._entry_cells('Inputs', root))
        self.assertNotIn('B137', workbook_protection._entry_cells('Inputs', root))
        input_validation.apply('Inputs', root, with_single_filing_profile=True)
        rule = root.find(f'.//{namespace}dataValidation[@sqref="D137:F137"]')
        self.assertIsNotNone(rule)
        self.assertEqual(rule.get('errorStyle'), 'stop')
        self.assertIn('ISFORMULA(D137)', rule.findtext(namespace + 'formula1'))


if __name__ == '__main__':
    unittest.main()
