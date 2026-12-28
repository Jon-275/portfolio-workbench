"""The annual ledger after the tab cleanup: each check is on Checks alone, and Cash_Flow ends at its unpaid bills.

Cash_Flow of v1.7.0 repeated ten columns of Checks, AD to AM. They are gone, and the ten columns after them moved
left into their place. Invariants, written before the code:

- C1. The registry keeps every v1.7.0 address. A retired one names the field of Checks that holds the same value.
- C2. Each saved cell of a retired address is still compared, with that field, and one changed cell fails.
- C3. A moved column holds its own value, never the value its letter held before.
- C4. Reconciliation says Review when one of the nine checks or the spending obligation is more than a cent off, in
  both engines, and OK at zero and at a cent. The funding calculation and Reconciliation itself are no such check.
- C5. The reader gives the same plan from the v1.7.0 columns and from the present ones, and a blank check is refused.
- C6. The authored workbook shows the moved columns under their headers, and Planning Metrics reads Checks.

No test here starts LibreOffice. The parity modules hold the two engines to the same bits.
"""

from __future__ import annotations

from collections.abc import Mapping
from functools import cache
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from typing import Any
from unittest import TestCase, main
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

import brokerage_movement
import cp4_gate
import ledger_fields
from ledger_layouts import present_layout
import ledger_v170_record
import python_baseline
import python_baseline_model
import test_engine_written_view as written
from fresh_risk_fixture import published_workbook
from risk_engine import ledger, ledger_view, scenario
from xlsx_values import sheet_parts, write_values

ENGINE = Path(__file__).resolve().parents[1] / 'tools' / 'vba' / 'engine'
X = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
FLOW, CHECKS = 'Cash_Flow', 'Checks'
# The nine amounts and the text that Cash_Flow repeated: the v1.7.0 column there and the column of Checks.
ERRORS = {'AD': 'C', 'AE': 'D', 'AF': 'E', 'AG': 'F', 'AH': 'G', 'AI': 'H', 'AJ': 'K', 'AK': 'L', 'AL': 'M'}
RETIRED = {**ERRORS, 'AM': 'J'}
# The columns that moved, by field: the v1.7.0 column and the present one.
MOVED = {
    'pay_after_pre_tax_savings': ('AN', 'AD'), 'social_security': ('AO', 'AE'), 'other_spendable_income': ('AP', 'AF'),
    'outside_cash_interest': ('AQ', 'AG'), 'opening_unpaid_spending': ('AR', 'AH'), 'prior_spending_repaid': ('AS', 'AI'),
    'current_spending_paid': ('AT', 'AJ'), 'newly_unpaid_spending': ('AU', 'AK'),
    'cumulative_newly_unpaid_spending': ('AV', 'AL'), 'spending_obligation_reconciliation': ('AW', 'AM'),
}
CENT = 0.01


def place(sheet: str, column: str, row: int | str = '') -> str:
    """Join a sheet, a column and a row, so that this file writes no coordinate the census would count."""
    return f'{sheet}!{column}{row}'


def with_saved(source: Path, destination: Path, sheet: str, cells: Mapping[str, float | None]) -> None:
    """Copy a workbook with the saved results of some cells of a sheet replaced, or taken out."""
    with ZipFile(source) as original, ZipFile(destination, 'x') as changed:
        part = sheet_parts(original)[sheet]
        for entry in original.infolist():
            payload = original.read(entry)
            if entry.filename == part:
                root = etree.fromstring(payload)
                found = {cell.get('r'): cell for cell in root.iter(X + 'c')}
                for address, value in cells.items():
                    held = found[address].find(X + 'v')
                    if value is None:
                        found[address].remove(held)
                    else:
                        held.text = repr(value)
                payload = etree.tostring(root, encoding='UTF-8', xml_declaration=True)
            changed.writestr(entry, payload)


@cache
def reconciler() -> Any:
    """Load the engine's own ledger module in the VBA interpreter, with one entry that checks a row of one amount."""
    from pyopenvba.interpreter import Interpreter

    probe = '''
Public Function ProbeReconciliation(ByVal place As Long, ByVal amount As Double, ByVal status As Double) As Double
    Dim grid() As Double
    ReDim grid(5 To 6, 1 To LEDGER_WIDTH)
    grid(6, PROJECTION_INFLATION_INDEX) = 1
    grid(6, FLOW_AT + CASH_FLOW_FUNDING_STATUS) = status
    If place > 0 Then grid(6, place) = amount
    SharedRow 6, grid
    ProbeReconciliation = grid(6, CHECKS_AT + CHECKS_RECONCILIATION)
End Function
'''
    plan = '''Option Explicit
Public Function EnginePlan_Has(ByVal r As Double) As Boolean
    EnginePlan_Has = True
End Function
Public Function EnginePlan_Number(ByVal r As Double) As Double
    EnginePlan_Number = 1
End Function
'''
    facts = '''Option Explicit
Public Sub EngineFacts_StartAge(ByRef lawAge As Double, ByRef usedAge As Double, ByRef basis As Double)
    lawAge = 73
    usedAge = 73
    basis = 1
End Sub
'''
    vm = Interpreter()
    for module in ('EngineTypes', 'EngineMath', 'EngineQuote', 'EngineLedgerFields'):
        vm.add_module((ENGINE / f'{module}.bas').read_text('ascii'), name=module)
    vm.add_module(plan, name='EnginePlan')
    vm.add_module(facts, name='EngineFacts')
    vm.add_module((ENGINE / 'EngineLedger.bas').read_text('ascii') + probe, name='EngineLedger')
    vm.initialise()
    return vm


class Registry(TestCase):
    """C1: what the registry holds of v1.7.0."""

    def test_the_ten_repeated_columns_are_retired(self) -> None:
        """Each retired address names the field of Checks with the same header, unit and type, and no live field has its name."""
        found = {item.v170_column: item for item in ledger_fields.retired()}
        self.assertEqual({column: item.now for column, item in found.items()},
                         {old: next(field.name for field in ledger.COLUMNS[CHECKS] if field.column == new)
                          for old, new in RETIRED.items()})
        for item in found.values():
            now = ledger.BY_NAME[item.now]
            self.assertEqual((item.sheet, item.header, item.unit, item.type), (FLOW, now.header, now.unit, now.type))
            self.assertEqual(item.name.removeprefix('cash_flow.'), now.name.removeprefix('checks.'))
            self.assertNotIn(item.name, ledger.BY_NAME)

    def test_the_later_columns_moved_left(self) -> None:
        """Cash_Flow has 39 columns, the first 29 where they were and the last ten in their new place."""
        fields = ledger.COLUMNS[FLOW]
        self.assertEqual([field.column for field in fields], [get_column_letter(i) for i in range(1, 40)])
        self.assertEqual([field.v170_column for field in fields[:29]], [field.column for field in fields[:29]])
        self.assertEqual({field.name.removeprefix('cash_flow.'): (field.v170_column, field.column) for field in fields[29:]}, MOVED)
        for sheet, others in ledger.COLUMNS.items():
            if sheet != FLOW:
                self.assertEqual([field.name for field in others if field.v170_column not in ('', field.column)], [])

    def test_every_v170_address_is_still_known(self) -> None:
        """The 222 addresses of v1.7.0 come in their old order, each with the field that holds its value today."""
        frozen = ledger_fields.v170()
        self.assertEqual(len(frozen), 222)
        self.assertEqual(len({(item.sheet, item.column) for item in frozen}), 222)
        self.assertEqual([item.column for item in frozen if item.sheet == FLOW], [get_column_letter(i) for i in range(1, 50)])
        for item in frozen:
            own = item.sheet == FLOW and item.column in RETIRED
            self.assertEqual((item.field.sheet, item.name == item.field.name), (CHECKS, False) if own else (item.sheet, True))


class SavedCells(TestCase):
    """C2: the saved v1.7.0 cells of the ten retired addresses."""

    def test_every_frozen_cell_equals_its_twin_on_checks(self) -> None:
        """In each of the 52 saved ledgers the two copies are the same value, bit by bit, so either may stand for both."""
        compared = 0
        for household in python_baseline.households():
            saved = ledger_v170_record.saved(ledger_v170_record.read(household.name))
            for old, new in RETIRED.items():
                for row in range(ledger.FIRST_ROW, ledger.LAST_ROW + 1):
                    first, second = saved.get((FLOW, row, old)), saved.get((CHECKS, row, new))
                    self.assertEqual(python_baseline.cell(first), python_baseline.cell(second), (household.name, old, row))
                    compared += first is not None
        self.assertEqual(compared, 22210)

    def test_a_changed_saved_cell_fails_the_comparison(self) -> None:
        """The comparison of the Texas Example is red when one saved cell of any retired or moved address differs."""
        case = written.TexasExampleTests('test_new_fields_equal_the_v170_formulas')
        case.debug()
        model, view, prefix, saved = written.texas()
        row = ledger.FIRST_ROW + 2
        for column in (*RETIRED, 'AN', 'AO', 'AP', 'AQ'):
            changed = 'Review' if column == 'AM' else saved[FLOW, row, column] + 1
            with self.subTest(column=column), \
                    patch.object(written, 'texas', lambda: (model, view, prefix, {**saved, (FLOW, row, column): changed})), \
                    self.assertRaises(AssertionError):
                case.debug()


class PythonLedger(TestCase):
    """C3 and C4 in Python."""

    def test_the_moved_columns_hold_their_own_values(self) -> None:
        """Ten distinct amounts of one year come out under their own fields and at their own letters."""
        model = python_baseline_model.model(python_baseline.read('texas-example'))
        year = model.run(model.baseline_returns, audit=True).years[0]
        audit = {sheet: dict(values) for sheet, values in year.audit.items()}
        audit[FLOW].update(AR=101.25, AS=102.5, AT=103.75, AU=104.125, AV=105.375, AW=0.0078125)
        audit['Projection'].update(J=5.0, K=7.0)
        facts = {('Projection', 'I'): 1000.0, ('Projection', 'N'): 2000.0, ('Projection', 'O'): 3000.0,
                 ('Projection', 'AG'): 4000.0}
        real = ledger_view.saved_rows

        def planted(inputs: Any) -> tuple[Any, Any]:
            """Give the first plan year four incomes."""
            opening, rows = real(inputs)
            return opening, [{**rows[0], **facts}, *rows[1:]]

        with patch.object(ledger_view, 'saved_rows', planted):
            plan = ledger_view._Plan(model)
            values = ledger_view.kernel_values(model, [written._replaced(year, audit)])
        expected = {
            'pay_after_pre_tax_savings': 988.0, 'social_security': 2000.0, 'other_spendable_income': 3000.0 * plan.b(86),
            'outside_cash_interest': 4000.0 * plan.b(89), 'opening_unpaid_spending': 101.25, 'prior_spending_repaid': 102.5,
            'current_spending_paid': 103.75, 'newly_unpaid_spending': 104.125, 'cumulative_newly_unpaid_spending': 105.375,
            'spending_obligation_reconciliation': 0.0078125}
        self.assertEqual(len(set(expected.values()) - {0.0}), 10)
        row = ledger.FIRST_ROW + 1
        self.assertEqual({name: values[FLOW, row, new] for name, (_, new) in MOVED.items()}, expected)
        for name, amount in expected.items():
            self.assertEqual(values[FLOW, row, ledger.BY_NAME[f'cash_flow.{name}'].column], amount)

    def test_an_audited_field_keeps_its_source(self) -> None:
        """The six moved audited columns still come from the audit, and no field of Checks does."""
        self.assertEqual([name for name in MOVED if ledger_view.field_source(f'cash_flow.{name}') == 'audit'], list(MOVED)[4:])
        self.assertEqual({ledger_view.field_source(field.name) for field in ledger.COLUMNS[CHECKS]}, {'formula'})

    def test_each_check_turns_reconciliation_to_review(self) -> None:
        """More than a cent off, either way, in any of the nine checks or the spending obligation says Review."""
        zero = dict.fromkeys(ERRORS.values(), 0.0)

        def said(changed: Mapping[str, float], obligation: float = 0.0, status: str = 'Funded') -> object:
            """Return Reconciliation for a row with these checks."""
            row = ledger_view._checks(2026.0, 60.0, status, obligation, {**zero, **changed})
            self.assertEqual({column: row[column] for column in zero}, {**zero, **changed})
            self.assertEqual((row['A'], row['B'], row['I']), (2026.0, 60.0, status))
            return row['J']

        self.assertEqual(said({}), 'OK')
        self.assertEqual(said({}, status='Unfunded'), 'OK')
        self.assertEqual(said({}, status='Check funding convergence'), 'Review')
        for column in zero:
            for amount, text in ((CENT, 'OK'), (-CENT, 'OK'), (0.0101, 'Review'), (-0.0101, 'Review')):
                with self.subTest(column=column, amount=amount):
                    self.assertEqual(said({column: amount}), text)
        for amount, text in ((CENT, 'OK'), (-CENT, 'OK'), (0.0101, 'Review'), (-0.0101, 'Review')):
            self.assertEqual(said({}, obligation=amount), text)

    def test_the_brokerage_comparison_reads_the_v170_letters(self) -> None:
        """Its amounts come from the audit, so a moved field is asked for by its v1.7.0 column."""
        self.assertEqual(brokerage_movement.OPENING[-1], f'ledger.{FLOW}.AR')
        self.assertEqual(brokerage_movement.audited(ledger.CASH_FLOW_SPENDING_OBLIGATION_RECONCILIATION), f'ledger.{FLOW}.AW')


class VbaLedger(TestCase):
    """C4 in VBA: the engine's own procedure, run in the interpreter."""

    def test_each_check_turns_reconciliation_to_review(self) -> None:
        """The same rule as Python's. A large code of the funding calculation is no difference."""
        starts = {'Projection': 0, FLOW: len(ledger.COLUMNS['Projection']),
                  CHECKS: sum(len(ledger.COLUMNS[sheet]) for sheet in ('Projection', FLOW, 'Healthcare', 'Roth_Access'))}

        def said(field: ledger.Field | None, amount: float, status: float = 1.0) -> float:
            """Return the code of Reconciliation for a row with one amount: 1 is OK and 2 is Review."""
            at = 0 if field is None else starts[field.sheet] + field.index
            return float(reconciler().run('ProbeReconciliation', [at, amount, status], module='EngineLedger'))

        for status in (1.0, 2.0, 3.0):
            self.assertEqual(said(None, 0.0, status), 1.0)
        checks = [field for field in ledger.COLUMNS[CHECKS]
                  if field.column in ERRORS.values() and field is not ledger.CHECKS_NEGATIVE_ACCOUNT_BALANCE]
        self.assertEqual(len(checks), 8)
        for field in (*checks, ledger.CASH_FLOW_SPENDING_OBLIGATION_RECONCILIATION):
            for amount, code in ((0.0, 1.0), (CENT, 1.0), (-CENT, 1.0), (0.0101, 2.0), (-0.0101, 2.0)):
                with self.subTest(field=field.name, amount=amount):
                    self.assertEqual(said(field, amount), code)
        # The ninth is worked out in the same procedure, from the four balances.
        for field in (ledger.PROJECTION_TAXABLE_BALANCE, ledger.PROJECTION_TRADITIONAL_BALANCE,
                      ledger.PROJECTION_ROTH_BALANCE, ledger.PROJECTION_HSA_BALANCE):
            for amount, code in ((0.0, 1.0), (500.0, 1.0), (-CENT, 1.0), (-0.0101, 2.0)):
                with self.subTest(field=field.name, amount=amount):
                    self.assertEqual(said(field, amount), code)


class Reader(TestCase):
    """C5: a saved plan read from either layout."""

    folder: Path
    old: Path
    new: Path

    @classmethod
    def setUpClass(cls) -> None:
        """Give one year of the published example distinct amounts in the moved columns, and write both layouts."""
        temporary = TemporaryDirectory(prefix='ledger-layouts-')
        cls.addClassCleanup(temporary.cleanup)
        cls.folder = Path(temporary.name)
        cls.old, cls.new = cls.folder / 'old.xlsm', cls.folder / 'new.xlsm'
        with_saved(published_workbook(), cls.old, FLOW,
                   {f'{old}12': 1000.0 + place for place, (old, _) in enumerate(MOVED.values())})
        present_layout(cls.old, cls.new)

    def test_one_plan_from_both_layouts(self) -> None:
        """Every saved year is the same under the same v1.7.0 letters, the moved columns and the checks among them."""
        old, new = scenario.load_scenario(self.old), scenario.load_scenario(self.new)
        self.assertEqual(new.years, old.years)
        self.assertEqual(new.digest, old.digest)
        self.assertEqual(dict(new.opening_cash), dict(old.opening_cash))
        self.assertEqual(list(new.years[0].cash), [get_column_letter(i) for i in range(1, 50)])
        year = next(year for year in new.years if year.row == 12)
        self.assertEqual([year.cash[old] for old, _ in MOVED.values()], [1000.0 + place for place in range(10)])

    def test_the_readers_map_is_the_registrys(self) -> None:
        """The reader may not import the registry. Its own map says where each v1.7.0 column of Cash_Flow is now."""
        self.assertEqual({item.column: scenario._CASH_NOW.get(item.column, (FLOW, item.column))
                          for item in ledger_fields.v170() if item.sheet == FLOW},
                         {item.column: (item.field.sheet, item.field.column) for item in ledger_fields.v170() if item.sheet == FLOW})
        self.assertEqual(len(scenario._CASH_NOW), 20)

    def test_a_blank_is_refused_at_its_present_cell(self) -> None:
        """A missing result of a moved column or of any check is named by the cell it stands in."""
        cells = [(CHECKS, column) for column in RETIRED.values()] + [(FLOW, new) for _, new in MOVED.values()]
        for sheet, column in cells:
            with self.subTest(sheet=sheet, column=column), TemporaryDirectory() as folder:
                blank = Path(folder) / 'blank.xlsm'
                with_saved(self.new, blank, sheet, {f'{column}12': None})
                with self.assertRaisesRegex(scenario.ScenarioError, f'^{place(sheet, column, 12)}: missing saved calculation'):
                    scenario.load_scenario(blank)

    def test_another_layout_is_refused(self) -> None:
        """A workbook with the header of the unpaid bills in neither place is no layout this reader knows."""
        with TemporaryDirectory() as folder:
            lost = Path(folder) / 'lost.xlsm'
            write_values(self.new, lost, {FLOW: {'AH4': 'Something else'}})
            with self.assertRaisesRegex(scenario.ScenarioError, f'^{place(FLOW, "AR", 4)}: workbook layout is incompatible'):
                scenario.load_scenario(lost)

    def test_the_old_columns_in_an_engine_workbook_are_refused(self) -> None:
        """An earlier build of this release has the engine's sheet and the v1.7.0 columns. Its columns are never read as the present ones."""
        with TemporaryDirectory() as folder:
            earlier = Path(folder) / 'earlier.xlsm'
            with ZipFile(self.old) as original, ZipFile(earlier, 'x') as changed:
                for entry in original.infolist():
                    payload = original.read(entry)
                    if entry.filename == 'xl/workbook.xml':
                        self.assertEqual(payload.count(b'name="Trial_Funding_Calc"'), 1)
                        payload = payload.replace(b'name="Trial_Funding_Calc"', b'name="Engine_State"')
                    changed.writestr(entry, payload)
            with self.assertRaisesRegex(scenario.ScenarioError, f'^{place(FLOW, "AH", 4)}: workbook layout is incompatible'):
                scenario.load_scenario(earlier)


class Authored(TestCase):
    """C6: the workbook this tree authors."""

    def test_the_cash_flow_sheet(self) -> None:
        """AD to AM are shown under their headers with their titles and links, and nothing stands to the right."""
        book = load_workbook(cp4_gate.authored())
        sheet = book[FLOW]
        self.assertEqual(sheet.max_column, 39)
        hidden = {column for name, held in sheet.column_dimensions.items() if held.hidden
                  for column in range(held.min or 0, (held.max or 0) + 1)}
        self.assertEqual(hidden, set())
        self.assertEqual([sheet[f'{new}4'].value for _, new in MOVED.values()],
                         [ledger.BY_NAME[f'cash_flow.{name}'].header for name in MOVED])
        self.assertEqual((sheet['AD1'].value, sheet['AH1'].value), ('Cash income sources', 'Unpaid required spending'))
        self.assertIn('Income sources start in AD; unpaid bills start in AH.', sheet['A2'].value)
        self.assertEqual(sorted(str(area) for area in sheet.merged_cells.ranges), ['A2:I2', 'AD1:AG1', 'AD2:AG2', 'AH1:AM1', 'AH2:AM2'])
        self.assertEqual((sheet['A3'].hyperlink.location, sheet['AD3'].hyperlink.location), (place(FLOW, 'AD', 1), place(FLOW, 'A', 1)))
        self.assertEqual(book.defined_names['Engine_Out_Cash_Flow'].attr_text.replace('$', ''), f'{FLOW}!A5:AM130')

    def test_planning_metrics_reads_checks(self) -> None:
        """The verdict counts the OK texts of Checks, whose column J holds them, and no formula reads AD to AM of Cash_Flow."""
        from test_new_fields_inactive import formulas
        from workbook_formulas import FormulaView, references

        with FormulaView(cp4_gate.authored()) as view:
            verdict = view.cell('Planning Metrics', 'B25').formula or ''
            self.assertEqual(re.findall(r'COUNTIF\(([^,]*),"OK"\)', verdict), [place(CHECKS, '$J$5:$J$130')])
            readers = [(sheet, where) for sheet, where, text in formulas(view)
                       if any(area.sheet == FLOW and area.max_col >= 30 for area in references(text, sheet, view))]
        self.assertEqual(readers, [])


if __name__ == '__main__':
    main()
