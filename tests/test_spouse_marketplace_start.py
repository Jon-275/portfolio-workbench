"""Check the spouse's Marketplace credit start age in the layout, the input check and the assumption record."""

from __future__ import annotations

import json
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase, skipUnless

from lxml import etree as ET

import healthcare
import input_order
import input_validation
from filing_profile import PROFILE_ROW
from fund_overlay import with_classes
from risk_engine.scenario import ScenarioError, _validate_assumptions
from shared_state_baseline import SOFFICE, SPEC, build_source, worker_count
from workbook_recalc import recalculate
from xlsx_acceptance import prepare_xlsx
from workbook_protection import X, _entry_cells
from xlsx_read import Workbook

ROW = input_order.SPOUSE_MARKETPLACE_START_ROW
PLAIN = '--test-ordered-state-catalog-runtime'
Values = dict[str, dict[str, object]]


class SpouseStartLayoutTests(TestCase):
    def test_entry_ends_detailed_healthcare(self) -> None:
        """Add the entry last in Detailed healthcare and relay it to Inputs."""
        self.assertEqual(input_order.ROWS[ROW], input_order.ROWS[62] + 1)
        self.assertEqual(input_order.HEADINGS['Survivor and long-term care'], input_order.ROWS[ROW] + 1)
        self.assertEqual((input_order.ENTRIES['D118'], input_order.ENTRIES['D138']), ('D116', 'D47'))
        self.assertEqual((input_order.ENTRIES['D54'], input_order.ENTRIES['A75']), ('D122', 'A132'))
        self.assertEqual(input_order.relay(f'D{ROW}'), f"=IF(ISBLANK('{input_order.SHEET}'!$D$120),\"\",'{input_order.SHEET}'!$D$120)")

    def test_entry_rule_unlocked_cells_and_joint_only_check(self) -> None:
        """Allow a blank or whole age, unlock it on Inputs, and check it for Joint plans only."""
        rules = [rule for rule in input_validation.RULES['Inputs'] if rule[0] == f'D{ROW}:F{ROW}']
        self.assertEqual(rules, [(f'D{ROW}:F{ROW}', 'whole', 'between', 0, 125,
                                  'Enter a whole age from 0 to 125, or leave blank.', True)])
        self.assertTrue({f'{column}{ROW}' for column in 'DEF'} <= _entry_cells('Inputs', ET.Element(X + 'worksheet')))

        class Model:
            def __init__(self) -> None:
                self.cells: dict[str, object] = {}

            def put(self, sheet: str, address: str, value: object, style: str | None = None) -> None:
                self.cells[f'{sheet}!{address}'] = value

        model = Model()
        healthcare._inputs(model, with_single_filing_profile=True)
        self.assertEqual(model.cells[f'Inputs!A{ROW}'], healthcare.SPOUSE_START_LABEL)
        self.assertEqual(model.cells[f'Inputs!B{ROW}'], healthcare.SPOUSE_START_ACTIVE)
        status = str(model.cells['Inputs!B125'])
        single, joint = status.split('"Single"),', 1)[1].split('),AND(B101=1,', 1)
        self.assertNotIn(healthcare.SPOUSE_START_CHECK, single)
        self.assertIn(healthcare.SPOUSE_START_CHECK, joint)


def _overrides(case: str, start: float | None) -> dict[str, dict[str, object]]:
    """Use a release-spec household with Marketplace credits and the given spouse start age."""
    logical = {sheet: dict(cells) for sheet, cells in json.loads(SPEC.read_text())['cases'][case]['overrides'].items()
               if sheet != 'State Details'}
    logical['Inputs'].update({'F116': 1, 'F117': 1 if case.endswith('joint') else 0, f'F{ROW}': start})
    return with_classes(input_order.route_entries(logical, ordered=True, held=input_order.EXAMPLE_ENTRIES))


def _calculate(source: Path, directory: Path, name: str, overrides: dict[str, dict[str, object]]) -> Values:
    """Recalculate one household's draft and keep its input checks and its assumption record."""
    work = directory / name
    work.mkdir()
    fixture = work / 'input.xlsx'
    prepare_xlsx(source, fixture, overrides, compact=True)
    (work / 'saved').mkdir()
    calculated = recalculate(fixture, work / 'saved', work / 'profile', SOFFICE, 900)
    with Workbook(calculated) as book:
        return {sheet: {cell.coordinate: cell.value for row in book[sheet].iter_rows() for cell in row
                        if cell.value is not None}
                for sheet in ('Inputs', 'Market_Paths')}


@skipUnless(SOFFICE, 'LibreOffice is needed to calculate the input checks')
class SpouseStartCalculationTests(TestCase):
    values: dict[str, Values]

    @classmethod
    def setUpClass(cls) -> None:
        """Build the draft once and calculate Joint and Single with and without the start age."""
        cases = {f'{case}-{start}': (case, start) for case in ('or-joint', 'or-single') for start in (None, 64, 126.5)}
        with TemporaryDirectory(prefix='spouse-marketplace-') as temporary:
            directory = Path(temporary)
            source = build_source(directory / 'build', PLAIN)
            with ThreadPoolExecutor(max_workers=worker_count()) as pool:
                jobs = {name: pool.submit(_calculate, source, directory, name, _overrides(*case))
                        for name, case in cases.items()}
                cls.values = {name: job.result() for name, job in jobs.items()}

    def test_saved_market_results_go_stale_when_only_the_start_age_changes(self) -> None:
        """The assumption record a saved batch must match includes the selected start age."""
        for case in ('or-joint', 'or-single'):
            blank, later = (self.values[f'{case}-{start}']['Market_Paths'] for start in (None, 64))
            drivers = {blank[f'BA{row}']: row for row in range(5, 5000) if f'BA{row}' in blank}
            row = drivers[f'Selected input {ROW}']
            with self.subTest(case=case):
                self.assertIn(blank.get(f'BB{row}'), ('', None))
                self.assertEqual(later[f'BB{row}'], 64)
                self.assertNotEqual(blank['BB3'], later['BB3'])

    def test_reader_judges_the_start_age_only_where_the_workbook_does(self) -> None:
        """An invalid age in an unused Single field passes both checks; a Joint plan fails both."""
        self.assertEqual(self.values['or-single-126.5']['Inputs']['B125'], 'OK')
        self.assertNotEqual(self.values['or-joint-126.5']['Inputs']['B125'], 'OK')
        cells = self.values['or-single-126.5']['Inputs']
        inputs = {int(address[1:]): value for address, value in cells.items()
                  if address[0] == 'B' and address[1:].isdigit()}
        self.assertEqual((inputs[PROFILE_ROW], inputs[101], inputs[ROW]), ('Single', 1, 126.5))
        _validate_assumptions(inputs)
        with self.assertRaisesRegex(ScenarioError, f'Inputs!B{ROW}'):
            _validate_assumptions({**inputs, PROFILE_ROW: 'Joint'})
