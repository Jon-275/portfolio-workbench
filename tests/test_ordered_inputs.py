"""Hold the visible order of Plan Inputs, its two layout versions and the input rows that no rule reads yet.

Invariants:

- I1. The current map is one to one: each entry cell of ``Inputs`` has one visible cell, and keeps its address.
- I2. The v1 map is the one the tracked v1.7.0 workbook holds.
- I3. A workbook is read through the map its own marker names. An unknown marker, or one that is not the map of
  the workbook's links, is refused.
- I4. No input is on a row number that both engines use for an investment return measure.
- I5. A workbook or record with no cell for a staged input stands for that input's carry value, and so does the
  dormant spouse of a Single plan.
- I6. A staged input is placed and unwired: no value of it reaches ``PlanInputs`` or its digest.

The CP4 gate (``test_cp4_gate``) holds that nothing else in the workbook moved. It does not hold that a visible
label is on the row whose entry feeds the input of that name, which ``Build`` does.
"""

from __future__ import annotations

from collections.abc import Mapping
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from typing import Any
from unittest import TestCase, main
from zipfile import ZipFile

from lxml import etree

import cp4_gate
import engine_context
import engine_denominators
import input_order
import python_baseline as baseline
import saved_ledger
from risk_engine.plan_inputs import PlanInputs, load_plan_inputs
from risk_engine.scenario import SCENARIO_INPUT_ROWS, ScenarioError
from workbook_formulas import FormulaView
from workbook_privacy import audit_fixture
from xlsx_read import Workbook
from xlsx_values import X, sheet_parts, write_values

ROOT = Path(__file__).resolve().parents[1]
READER = ROOT / 'tools' / 'vba' / 'engine' / 'EngineSheetRead.bas'
V1, V2 = input_order.V1_VERSION, input_order.NATIVE_VERSION
STAGED_ROWS = tuple(range(143, 154))
RELAY = re.compile(r"=?IF\(ISBLANK\('Plan Inputs'!\$([A-F])\$(\d+)\),\"\",'Plan Inputs'!\$\1\$\2\)")


def text_of(cells: Mapping[str, str], address: str) -> str | None:
    """A recorded literal text without its quotes, or none for an empty cell."""
    held = cells.get(address)
    return None if held is None else held.strip('"')


def on_return_keys(rows: tuple[int, ...]) -> list[int]:
    """The rows that both engines already use for an investment return measure."""
    return [row for row in rows if row in input_order.RETURN_MEASURE_ROWS]


def with_values(source: Path, target: Path, cells: Mapping[str, Mapping[str, Any]]) -> Path:
    """Copy a workbook with some entered values replaced."""
    write_values(source, target, {sheet: dict(values) for sheet, values in cells.items()})
    return target


class Maps(TestCase):
    """I1, I2 and I4: the two layout maps."""

    def test_v2_is_one_to_one(self) -> None:
        """Each entry has its own visible cell: 109 a scenario and 355 in all, with 33 for the staged rows."""
        entries = input_order.ENTRIES
        self.assertIs(input_order.LAYOUTS[V2], entries)
        self.assertEqual((len(entries), len(set(entries.values()))), (355, 355))
        for column in 'DEF':
            self.assertEqual(sum(source[0] == column for source in entries), 109)
        self.assertTrue(all(source[0] == visible[0] for source, visible in entries.items()))
        self.assertEqual({source for source in entries if int(source[1:]) in STAGED_ROWS},
                         {f'{column}{row}' for row in STAGED_ROWS for column in 'DEF'})
        self.assertEqual(tuple(staged.row for staged in input_order.STAGED), STAGED_ROWS)

    def test_v1_is_the_tracked_workbook(self) -> None:
        """The frozen map is the 322 links the tracked workbook holds, and its marker is v1."""
        with FormulaView(baseline.WORKBOOK) as view:
            self.assertEqual(view.cell('Inputs', input_order.MARKER).value, V1)
            found = {address: found[1] + found[2] for address, cell in view.sheet('Inputs').items()
                     if cell.is_formula and (found := RELAY.fullmatch(cell.formula or ''))}
        self.assertEqual(len(found), 322)
        self.assertEqual(found, input_order.V1_ENTRIES)

    def test_existing_entries_keep_their_logical_cells(self) -> None:
        """Every v1 entry keeps its Inputs cell, label and unit. Only these rows go to another section."""
        self.assertEqual(set(input_order.ENTRIES) - set(input_order.V1_ENTRIES), set(input_order.CARRY))
        self.assertLess(set(input_order.V1_ENTRIES), set(input_order.ENTRIES))
        was, now = (build['literals']['Inputs'] for build in (cp4_gate.recorded_build(), cp4_gate.found_build()))
        for row in input_order.ROWS.keys() - set(STAGED_ROWS):
            for column in 'AC':
                self.assertEqual(now.get(f'{column}{row}'), was.get(f'{column}{row}'), row)
        section = {row: name for name, rows in input_order.SECTIONS for row in rows}
        self.assertEqual({section[row] for row in (138, 139, 140, 141, 122, 123)}, {'Spending and healthcare'})
        self.assertEqual((section[121], section[124]), ('Savings and contributions', 'Survivor and long-term care'))

    def test_no_staged_row_on_a_return_key(self) -> None:
        """No entry is on a return measure's row, and a planted input on row 17 is named."""
        self.assertEqual(on_return_keys(tuple(input_order.ROWS)), [])
        self.assertEqual(on_return_keys((17, *STAGED_ROWS)), [17])


class Version(TestCase):
    """I3: the marker chooses the map at every reader."""

    def test_marker_and_sites(self) -> None:
        """The build is v2, and each reader refuses an unknown marker and a marker that is not of its links."""
        build = cp4_gate.authored()
        with FormulaView(build) as view:
            self.assertEqual(view.cell('Inputs', input_order.MARKER).value, V2)
        self.assertEqual(input_order.layout_of(SimpleNamespace(parts={'Inputs': 'xl/worksheets/sheet1.xml'})), {'ordered': False, 'version': V2})
        for marker in (None, 1, 'ordered-inputs-native-v3'):
            with self.subTest(marker=marker), self.assertRaisesRegex(ValueError, 'unknown layout version'):
                input_order.known_version(marker)
        for marker, row in ((V1, 105), (V2, 49)):
            self.assertEqual(input_order.entry_checks('ISFORMULA(Inputs!D122)', marker), f"ISFORMULA('Plan Inputs'!$D${row})")
        with TemporaryDirectory() as folder:
            for name, source, marker, said in (('v1 marker on v2 links', build, V1, 'calculation link'),
                                               ('v2 marker on v1 links', baseline.WORKBOOK, V2, 'calculation link'),
                                               ('unknown marker', build, 'ordered-inputs-native-v3', 'layout version')):
                book = with_values(source, Path(folder) / f'{name}{source.suffix}', {'Inputs': {input_order.MARKER: marker}})
                with self.subTest(name), self.assertRaisesRegex(ScenarioError, said):
                    load_plan_inputs(book)
                if marker not in input_order.LAYOUTS:
                    with self.subTest(name, site='writer'), self.assertRaisesRegex(ValueError, 'unknown layout version'):
                        with_values(book, Path(folder) / 'again.xlsx', {'Inputs': {'D25': 1}})
                with self.subTest(name, site='privacy'), Workbook(book) as opened, self.assertRaises(ValueError):
                    audit_fixture(opened, state_filing_candidate=True)

    def test_an_edit_goes_to_the_cell_of_the_files_own_layout(self) -> None:
        """One edit of Inputs!D25 is written at D22 of the tracked workbook and at D28 of a new build."""
        with TemporaryDirectory() as folder:
            for source, visible in ((baseline.WORKBOOK, 'D22'), (cp4_gate.authored(), 'D28')):
                book = with_values(source, Path(folder) / f'{visible}{source.suffix}', {'Inputs': {'B4': 1, 'D25': 7654.25}})
                with self.subTest(visible), FormulaView(book) as view:
                    self.assertEqual(view.cell(input_order.SHEET, visible).value, 7654.25)
                    self.assertEqual(load_plan_inputs(book).values[25], 7654.25)
        self.assertEqual(input_order.moved_entries({'D22': 1, 'C128': 2}, V1, V2), {'D28': 1, 'C139': 2})

    def test_tracked_workbook_reads_as_before(self) -> None:
        """The recorded households load from the tracked v1 workbook to their recorded entries and v6 digests."""
        for household in baseline.households():
            record = baseline.read(household.name)
            with self.subTest(household.name):
                inputs = saved_ledger.plan_inputs(record)
                self.assertEqual(dict(inputs.values), saved_ledger.entered_rows(record))
                self.assertEqual(inputs.digest, record['input_digest'])


class Carry(TestCase):
    """I5: what a staged input stands for where there is no cell for it."""

    def test_defaults(self) -> None:
        """A v1 workbook and a saved record give the carry values, and a Single plan ignores spouse cells."""
        carried = {143: '', 144: 0, 145: 0, 146: 0, 147: 67, 148: '', 149: '', 150: '', 151: '', 152: '', 153: ''}
        with FormulaView(baseline.WORKBOOK) as view:
            entered = {int(source[1:]): view.cell(input_order.SHEET, visible).value
                       for source, visible in input_order.LAYOUTS[V1].items() if source[0] == 'E'}
        saved = saved_ledger.entered_rows(baseline.read(baseline.EXAMPLE))
        for name, rows in (('v1 workbook', entered), ('saved record', saved)):
            for joint in (True, False):
                with self.subTest(name, joint=joint):
                    self.assertEqual(input_order.staged_values(rows, joint=joint), carried)
        given: dict[int, object] = {143: 2, 144: .5, 145: .25, 146: 9000, 147: 63, 148: 1, 149: 2, 150: 4, 151: 9, 152: 0, 153: 700}
        self.assertEqual(input_order.staged_values(given, joint=True), given)
        self.assertEqual(input_order.staged_values(given, joint=False), given | {146: 0, 147: 67, 149: '', 151: '', 153: ''})

    def test_the_build_holds_the_carry_values(self) -> None:
        """Every scenario of a new build starts from them, so the example is the one the older workbook held."""
        with FormulaView(cp4_gate.authored()) as view:
            for source, value in input_order.CARRY.items():
                found = view.cell(input_order.SHEET, input_order.ENTRIES[source]).value
                self.assertEqual('' if found is None else found, value, source)


class Scenarios(TestCase):
    """The scenario selector reads each scenario's own column."""

    def test_three_scenarios_and_the_selector(self) -> None:
        """Three scenarios with one title keep their own values through 1, 2, 3 and back to 1."""
        column = {1: 'D', 2: 'E', 3: 'F'}
        cells = {f'{letter}{row}': value for number, letter in column.items()
                 for row, value in ((7, 'Same title'), (25, 1000. * number), (124, number / 10), (44, 100. * number))}
        cells |= {f'{letter}{row}': number for number, letter in column.items() for row in (143, 150)}
        with TemporaryDirectory() as folder:
            found: list[PlanInputs] = []
            for step, selected in enumerate((1, 2, 3, 1)):
                book = with_values(cp4_gate.authored(), Path(folder) / f'{step}.xlsx', {'Inputs': {'B4': selected, **cells}})
                inputs = load_plan_inputs(book)
                found.append(inputs)
                with self.subTest(selected=selected):
                    self.assertEqual([inputs.values[row] for row in (25, 124, 44)],
                                     [1000. * selected, selected / 10, 100. * selected])
                with FormulaView(book) as view:
                    for source, value in cells.items():
                        self.assertEqual(view.cell(input_order.SHEET, input_order.ENTRIES[source]).value, value, source)
        self.assertEqual(found[0], found[3])
        self.assertEqual(len({inputs.digest for inputs in found}), 3)


class Build(TestCase):
    """I6, and the pairing of each visible label with the input its row feeds."""

    def test_rows_are_placed_and_unwired(self) -> None:
        """Each staged row has its label, unit, note, links and active cell, and row 154 is empty."""
        build = cp4_gate.found_build()
        texts, formulas = build['literals'], build['sheets']
        for staged in input_order.STAGED:
            with self.subTest(staged.key):
                visible, row = input_order.ROWS[staged.row], staged.row
                for column, text in (('A', staged.label), ('C', staged.unit), ('G', staged.note)):
                    self.assertEqual(text_of(texts['Inputs'], f'{column}{row}'), text)
                    self.assertEqual(text_of(texts[input_order.SHEET], f'{column}{visible}'), text)
                self.assertEqual(formulas['Inputs'][f'B{row}'], f'INDEX($D{row}:$F{row},1,$B$4)')
                self.assertEqual(formulas[input_order.SHEET][f'B{visible}'], f'Inputs!B{row}')
                for column in 'DEF':
                    self.assertEqual(formulas['Inputs'][f'{column}{row}'], input_order.relay(f'{column}{row}')[1:])
        for cells in (texts['Inputs'], formulas['Inputs']):
            self.assertEqual([address for address in cells if re.fullmatch(r'[A-Z]+(15[4-9]|160)', address)], [])

    def test_each_label_is_on_the_row_that_feeds_its_input(self) -> None:
        """Read through the links alone, every visible label is the one its input has always had."""
        build = cp4_gate.found_build()
        visible = {**build['literals'][input_order.SHEET], **build['sheets'][input_order.SHEET]}
        logical = {**build['literals']['Inputs'], **build['sheets']['Inputs']}
        older = {**cp4_gate.recorded_build()['literals'][input_order.SHEET], **cp4_gate.recorded_build()['sheets'][input_order.SHEET]}
        staged = {entry.row: entry.label for entry in input_order.STAGED}
        paired = 0
        for source, formula in build['sheets']['Inputs'].items():
            found = RELAY.fullmatch(formula)
            row = int(source[1:])
            if found is None or source == 'B4' or row in range(75, 83):
                continue
            label = text_of(visible, f'A{found[2]}')
            with self.subTest(source=source, label=label):
                if row in staged:
                    self.assertEqual(label, staged[row])
                else:
                    self.assertEqual(label, text_of(older, f'A{input_order.V1_ENTRIES[source][1:]}'))
                    self.assertIn(label, (text_of(logical, f'A{row}'), input_order.LABELS.get(row)))
                if source[0] != 'B':
                    self.assertRegex(visible[f'B{found[2]}'], rf'\bInputs!B{row}\b')
            paired += 1
        self.assertEqual(paired, 355 - 1 - 24)

    def test_a_long_note_has_a_taller_row(self) -> None:
        """A note that needs a third line has room for it, and no other entry row changes height."""
        texts = cp4_gate.found_build()['literals'][input_order.SHEET]
        with ZipFile(cp4_gate.authored()) as archive:
            root = etree.fromstring(archive.read(sheet_parts(archive)[input_order.SHEET]))
        heights = {int(row.get('r')): float(row.get('ht')) for row in root.iter(X + 'row')}
        tall = {row for row in input_order.ROWS.values() if len(text_of(texts, f'G{row}') or '') > 100}
        self.assertEqual(tall, {23, 24, 47, 49, 50, 52, 120})
        self.assertEqual({row: heights[row] for row in input_order.ROWS.values()},
                         {row: 44. if row in tall else 31. for row in input_order.ROWS.values()})

    def test_no_value_reaches_the_reader(self) -> None:
        """No reader list names a staged row, and a value in every staged cell leaves the inputs and digest equal."""
        self.assertEqual(set(STAGED_ROWS) & (set(SCENARIO_INPUT_ROWS) | set(engine_context.plan_rows())), set())
        build = cp4_gate.authored()
        plain = load_plan_inputs(build)
        filled = {input_order.ENTRIES[source]: 1 for source in input_order.CARRY}
        for scenario in (1, 2, 3):
            with self.subTest(scenario=scenario):
                chosen = {input_order.SHEET: {'B4': scenario}}
                changed = {input_order.SHEET: {'B4': scenario, **filled}}
                self.assertEqual(load_plan_inputs(build, overrides=changed), load_plan_inputs(build, overrides=chosen))
        self.assertEqual(plain.digest, load_plan_inputs(build, overrides={input_order.SHEET: filled}).digest)

    def test_messages_name_current_rows(self) -> None:
        """Every visible row a message names is where the layout map puts that entry."""
        rate, reference = input_order.ROWS[41], input_order.ROWS[62]
        source = READER.read_text(encoding='utf-8')
        named = re.findall(r'(safe withdrawal rate|Marketplace income reference) on Plan Inputs row (\d+)',
                           ' '.join((source, engine_denominators._RATE, engine_denominators._REFERENCE)))
        self.assertEqual({(what, int(row)) for what, row in named},
                         {('safe withdrawal rate', rate), ('Marketplace income reference', reference)})
        self.assertEqual(len(named), len(re.findall(r'Plan Inputs row \d+', source)) + 2)


if __name__ == '__main__':
    main()
