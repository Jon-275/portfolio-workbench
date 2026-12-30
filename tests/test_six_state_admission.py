"""The plain engine admits every state of the shared state tax table, and nothing else.

The admission gate (Inputs!B129), the annual-trial gate (Market_Paths!AL4) and the state
dropdown read the table's header (Tax_Tables!B282:G282), so a state is selectable exactly
when the table has its column. A plan whose first cash year precedes the selected state's
first priced year is refused by name, never priced as 0.
"""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from lxml import etree as ET

import input_validation
import ordered_input_layout
import state_tax_table as table
from state_policy import WORKBOOK_JURISDICTION_ROW


ROOT = Path(__file__).resolve().parents[1]
PLAIN = '--test-ordered-state-catalog-runtime'
STATE = f'$B${WORKBOOK_JURISDICTION_ROW}'


def plan(option: str = PLAIN) -> dict[str, dict[str, object]]:
    """Compile one build mode and return its cells."""
    with TemporaryDirectory(prefix='six-state-admission-') as folder:
        path = Path(folder) / 'plan.json'
        subprocess.run([sys.executable, '-W', 'ignore', 'tools/model_plan.py', option,
                        str(ROOT / 'workbook' / 'build-template.xlsx'), str(path)],
                       cwd=ROOT, check=True, capture_output=True, env={'PYTHONPATH': 'tools', 'PATH': '/usr/bin:/bin'})
        return json.loads(path.read_text())['cells']


def state_rule(**flags: bool) -> ET._Element:
    """Return the dropdown rule that input_validation writes on the Inputs state row."""
    root = ET.Element(input_validation.X + 'worksheet')
    input_validation.apply('Inputs', root, with_state_policy=True, with_multi_state_policy=True,
                           with_state_filing=True, **flags)
    return next(rule for rule in root.iter(input_validation.X + 'dataValidation')
                if rule.get('sqref') == f'D{WORKBOOK_JURISDICTION_ROW}:F{WORKBOOK_JURISDICTION_ROW}')


class AdmissionFromTheTableTests(TestCase):
    """The gate, the trial gate and the dropdown all name the table's states."""

    @classmethod
    def setUpClass(cls) -> None:
        """Compile the plain engine once."""
        cls.cells = plan()

    def test_header_holds_the_six_states_in_dispatch_order(self) -> None:
        """The range the gates read is exactly the table's state header."""
        written: dict[str, object] = {}
        table.configure(lambda sheet, address, value, style: written.__setitem__(address, value))
        self.assertEqual(table.state_codes(), 'Tax_Tables!$B$282:$G$282')
        self.assertEqual([written[f'{column}{table.HEADER_ROW}'] for column in 'BCDEFG'],
                         ['CA', 'FL', 'TX', 'KS', 'OR', 'MO'])

    def test_input_gate_reads_the_table(self) -> None:
        """B129 tests membership of the table header and names the first priced year."""
        gate = self.cells['Inputs']['B129']
        self.assertIn(table.admitted(STATE), gate)
        self.assertNotIn(f'EXACT({STATE},"CA")', gate)
        self.assertIn(table.unpriced_plan('$B$130'), gate)
        self.assertIn(table.unpriced_message(), gate)
        self.assertEqual(self.cells['Inputs'][f'G{WORKBOOK_JURISDICTION_ROW}'],
                         'Choose CA, FL, TX, KS, OR or MO for a full-year resident.')

    def test_trial_gate_reads_the_table(self) -> None:
        """AL4 admits the same states as B129."""
        gate = self.cells['Market_Paths']['AL4']
        self.assertIn(table.admitted(f'Inputs!{STATE}'), gate)
        self.assertNotIn('EXACT(Inputs!$B$136,"CA")', gate)

    def test_dropdown_lists_the_table_header(self) -> None:
        """The plain engine's state list points at the table."""
        rule = state_rule(with_state_catalog=True)
        self.assertEqual(rule.findtext(input_validation.X + 'formula1'), table.state_codes())
        self.assertEqual(rule.get('error'), table.admission_note())

    def test_input_record_names_every_table_state(self) -> None:
        """Summary B132 and B164 name the selected state for every state the table admits."""
        for address in ('B132', 'B164'):
            record = self.cells['Summary'][address]
            with self.subTest(cell=address):
                self.assertIn(table.admitted(f'Inputs!B{WORKBOOK_JURISDICTION_ROW}'), record)
                self.assertIn(table.selected('State name'), record)
                self.assertNotIn(f'EXACT(Inputs!B{WORKBOOK_JURISDICTION_ROW},"CA")', record)

    def test_report_wording_admits_every_table_state(self) -> None:
        """The report's opening line reads the table's wording for every state the table admits."""
        opening = self.cells['Summary']['B6']
        self.assertIn(table.admitted(f'Inputs!{STATE}'), opening)
        self.assertIn(table.selected('Report tax scope'), opening)
        self.assertNotIn(f'EXACT(Inputs!{STATE},"CA")', opening)

    def test_tax_tables_caption_names_no_single_state(self) -> None:
        """The Tax_Tables caption covers federal and state tables, not California alone."""
        self.assertEqual(self.cells['Tax_Tables']['A2'], table.CAPTION)
        self.assertNotIn('California', table.CAPTION)

    def test_ordered_editor_keeps_the_table_reference(self) -> None:
        """Moving the rule to the ordered editor leaves a reference to another sheet unchanged."""
        origin = f'D{WORKBOOK_JURISDICTION_ROW}'
        self.assertEqual(ordered_input_layout._formula(table.state_codes(), origin, origin), table.state_codes())
