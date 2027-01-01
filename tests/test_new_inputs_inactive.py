"""Hold that both engines read the inputs v1.8.0 adds, and that one a plan has no use for changes nothing but the fingerprint.

A row with a rule keeps its reader, its check and its part of the digest here; ``test_policy_c1`` holds what the HSA shares do,
``test_policy_h4_4`` last year's wages, and ``test_policy_h1_2`` and ``test_policy_h1_3`` the benefits.

``test_policy_h7_a.Movement`` holds this on the example: a value of each input in a Single and a Joint plan, and every
figure of the base plan. ``test_ordered_inputs.Status`` holds that the workbook
says so beside each one. Here is the rest:

- W1. Both readers take the staged rows of the selected scenario. ``test_ordered_inputs.Reader`` holds the lists.
- W2. A blank stays blank, neither 0 nor the value an earlier workbook stands for. Both engines refuse exactly what
  ``Inputs!B154`` refuses, in the words of the row.
- W3. A Single plan holds the dormant values in the spouse rows, whatever their cells hold.
- W5. On the new layout each value has its own digest, of schema v8 since cp4-l2b, and the saved context has a segment for each
  entry cell. A workbook of the v1.7.0 layout keeps its v6 digest.
- W6. No rule module names a staged input or its row, but for the facts of both engines, which name the two shares.
- W7. Every recorded kind of household keeps every figure under birth months that no rule needs there.
- N2. The Social Security benefit a person already enters is read as entered. The engine applies the claim factor (cp5-h1-3).
"""

from __future__ import annotations

import ast
from collections.abc import Callable, Mapping
from contextlib import closing
import json
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from typing import Any
from unittest import TestCase, main, mock
from zipfile import ZIP_DEFLATED, ZipFile

import cp4_gate
import engine_context
import engine_fixture as fixture
from base_population import with_new_name
from filing_profile import SINGLE_DORMANT_INPUTS
import fund_overlay
import input_order
import ledger_layouts
import law_sources
from openpyxl import load_workbook
import python_baseline as baseline
import python_baseline_model
import saved_ledger
import shared_state_baseline
import tab_cleanup
from risk_engine import scenario as reader
from risk_engine.facts import plan_facts
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.plan_inputs import PlanInputs, _Book, load_plan_inputs
from risk_engine.scenario import ScenarioError
from test_ordered_inputs import JOINT_ONLY, VALUES, said_of
from vba_modules import ENGINE

COLUMN = {1: 'D', 2: 'E', 3: 'F'}
SINGLE, JOINT = 1, 2
STAGED = {staged.row: staged for staged in input_order.STAGED}
# A joint, a single and a survivor household, one with Medicare and detailed healthcare, and an owner of a health
# savings account who works past 65.
HOUSEHOLDS = ('mo-joint', 'ca-single', 'x-mo-joint-survivor-sales', 'or-joint', 'x-fl-joint-hsa-limit-aca')
# Every row has a rule since cp5-h1-4. The birth months count only in a plan that needs one, and none of ``HOUSEHOLDS`` does.
FILLED = {row: VALUES[row][0][-1] for row in input_order.BIRTH_MONTH_ROWS}
TOOLS = Path(__file__).resolve().parents[1] / 'tools'
ROW = r'1(?:4[3-9]|5[0-3])'
# Where a VBA text names a row: an argument or an item of a list, a case, a loop bound, a variable named a row, or a cell
# of column B.
VBA_ROW = re.compile(rf'(?:[,(]|\bCase\b|\bTo\b|\bFor \w+ =|\w+Row =)\s*({ROW})(?![\d.#&])|(?<!\w)\$?B\$?({ROW})(?!\d)')


def read(book: Path, scenario: int, entered: Mapping[str, Any]) -> PlanInputs:
    """Read one scenario of a workbook with some cells of ``Plan Inputs`` replaced."""
    return load_plan_inputs(book, overrides={input_order.SHEET: {'B4': scenario, **entered}})


def staged(scenario: int, values: Mapping[int, Any]) -> PlanInputs:
    """Read a scenario of this tree's build with values in some staged rows."""
    return read(cp4_gate.authored(), scenario, {
        input_order.ENTRIES[f'{COLUMN[scenario]}{row}']: value for row, value in values.items()})


def household(name: str, values: Mapping[int, Any]) -> PlanInputs:
    """Enter a recorded household on this tree's build, with values in some staged rows of its scenario."""
    found = next(item for item in baseline.households() if item.name == name)
    if found.kind == 'state':
        cells = next(case for case in shared_state_baseline.CASES if case.name == found.key).overrides(input_order.NATIVE_VERSION, confirmed=True)
        filled_in = input_order.ENTRIES[f'F{input_order.START_AGE_ROW}']
        if cells[input_order.SHEET].get(filled_in) == python_baseline_model.OLD_START_AGE:
            cells[input_order.SHEET][filled_in] = None  # as python_baseline_model.inputs reads it
    else:
        confirmed = saved_ledger.confirmed_rows(baseline.read(name))  # A past return it needs is entered with an income of 0.
        inputs = dict(baseline.CONSTRUCTED[found.key]) | {f'D{row}': value for row, value in confirmed.items()}
        cells = fund_overlay.with_classes(input_order.route_entries({'Inputs': inputs}, ordered=True, held=input_order.EXAMPLE_ENTRIES))
    cells = {sheet: dict(entries) for sheet, entries in cells.items()}
    column = COLUMN[int(load_plan_inputs(cp4_gate.authored(), overrides=cells).values[4])]
    cells[input_order.SHEET] |= {input_order.ENTRIES[f'{column}{row}']: value for row, value in values.items()}
    return load_plan_inputs(cp4_gate.authored(), overrides=cells)


def figures(inputs: PlanInputs) -> object:
    """Price a plan and return every audited figure and funding result, each number as hex."""
    model = NativeAnnualModel.from_facts(inputs, plan_facts(inputs))
    assert isinstance(model, NativeAnnualModel)
    return baseline.computed(model)


def moved(name: str) -> bool:
    """Whether birth months change a figure of a recorded household."""
    return figures(household(name, FILLED)) != figures(household(name, {}))


def digests(row: int, values: tuple[Any, ...]) -> list[str]:
    """The digests of the Joint example with each value held in a staged row, past the check of what the row accepts."""
    entries, found = reader.staged_entries, []
    for value in values:
        def held(*arguments: Any, value: Any = value) -> dict[int, Any]:
            """Read the staged rows, and put the value in one of them."""
            return {**entries(*arguments), row: value}

        with mock.patch.object(reader, 'staged_entries', held):
            found.append(staged(JOINT, {}).digest)
    return found


def payload_of(load: Callable[[], PlanInputs]) -> dict[str, Any]:
    """What a read hashes into its digest."""
    with mock.patch.object(reader.json, 'dumps', wraps=json.dumps) as dumps:
        load()
    (payload,), _ = dumps.call_args
    return payload


def source_of(name: str) -> str:
    """The text of one engine module."""
    return next(module.path for module in ENGINE if module.name == name).read_text(encoding='ascii')


def named_by_python(text: str) -> set[object]:
    """The staged keys, the names of the staged list and the staged rows, as an index, in a pair or one of a call's first two arguments."""
    keys = {staged.key for staged in input_order.STAGED}
    found: set[object] = set()
    for node in ast.walk(ast.parse(text)):
        if isinstance(node, ast.Constant) and node.value in keys:
            found.add(node.value)
        elif isinstance(node, ast.ImportFrom) and node.module == 'input_order':
            # The registry of ledger fields has a STAGED of its own, so those two names count with their module.
            found |= {name.name for name in node.names} & {'STAGED', 'CARRY'}
        elif isinstance(node, ast.Attribute) and isinstance(node.value, ast.Name) and node.value.id == 'input_order':
            found |= {node.attr} & {'STAGED', 'CARRY', 'staged_values'}
        elif isinstance(node, (ast.Name, ast.Attribute)):
            found |= {node.id if isinstance(node, ast.Name) else node.attr} & {'staged_values', 'staged_entries', 'staged_part'}
        places = ([node.slice] if isinstance(node, ast.Subscript) else node.args[:2] if isinstance(node, ast.Call)
                  else node.elts if isinstance(node, ast.Tuple) and len(node.elts) == 2 else [])
        found |= {place.value for place in places
                  if isinstance(place, ast.Constant) and type(place.value) is int and place.value in STAGED}
    return found


def named_by_vba(text: str) -> set[str]:
    """The staged rows that a VBA module names as an argument, an index, a case, a loop bound or a cell such as ``B143``.

    ``RowFor`` takes rows of the tax tables, so its calls are left out. A text scan cannot see a row that is computed
    (``base + 3``, a loop that starts below 143 and ends above 153) or held in a constant or in a variable not named a row.
    """
    code = '\n'.join(line.split("'", 1)[0] for line in text.splitlines())
    return {argument or cell for argument, cell in VBA_ROW.findall(re.sub(r'\bRowFor\([^()]*\)', '', code))}


class Placed(TestCase):
    """N2: what a person already enters."""

    def test_an_existing_benefit_is_not_converted(self) -> None:
        """The household benefit is read as it is entered, whatever the basis rows and the spouse rows say."""
        for basis in (1, 2):
            with self.subTest(basis=basis):
                self.assertEqual(staged(JOINT, {44: 31000, 148: basis, 149: basis, 146: 9000}).values[44], 31000)


class Wired(TestCase):
    """W2 to W7 on the build of this tree."""

    def test_every_value_keeps_every_figure(self) -> None:
        """Five recorded households, each with a birth month it has no use for, keep every figure by hex."""
        for name in HOUSEHOLDS:
            with self.subTest(name):
                plain = household(name, {})
                self.assertEqual({row: value for row, value in plain.values.items() if row not in STAGED},
                                 {row: value for row, value in with_new_name(python_inputs(name).values).items() if row not in STAGED})
                self.assertNotEqual(household(name, FILLED).digest, plain.digest)
                self.assertFalse(moved(name))
        kinds = {name: household(name, {}).values for name in HOUSEHOLDS}
        self.assertEqual([kinds[name][137] for name in HOUSEHOLDS], ['Joint', 'Single', 'Joint', 'Joint', 'Joint'])
        self.assertLess(kinds[HOUSEHOLDS[2]][54], kinds[HOUSEHOLDS[2]][53])
        self.assertEqual((kinds[HOUSEHOLDS[3]][101], kinds[HOUSEHOLDS[3]][104]), (1, 65))
        self.assertTrue(kinds[HOUSEHOLDS[4]][34] > 0 and kinds[HOUSEHOLDS[4]][10] > 65)

    def test_every_value_moves_the_fingerprint(self) -> None:
        """Blank, 0 and another value of a row have three digests, 1 and 1.0 have one, and every entry has a segment."""
        for row in STAGED:
            with self.subTest(row=row):
                blank, zero, default, whole, real = digests(row, (None, 0, 67, 1, 1.0))
                self.assertEqual(len({blank, zero, default, whole}), 4)
                self.assertEqual(whole, real)
        state = cp4_gate.found_build()['literals'][engine_context.STATE_SHEET]
        context = [text.strip('"') for cell, text in state.items() if cell.startswith(engine_context.SEGMENT_SOURCE_COLUMN)]
        places = [f'{input_order.SHEET}!{input_order.ENTRIES[source]}' for source in input_order.CARRY]
        self.assertEqual([context.count(place) for place in places], [1] * 33)

    def test_identity_versions(self) -> None:
        """The tracked workbook hashes its v6 payload to the recorded digest, and a new build has the parts of v7 to v9."""
        record = baseline.read(baseline.EXAMPLE)
        self.assertEqual(load_plan_inputs(baseline.published_workbook()).digest, record['input_digest'])
        older, newer = payload_of(lambda: load_plan_inputs(baseline.published_workbook())), payload_of(lambda: load_plan_inputs(
            cp4_gate.authored(), overrides=fund_overlay.with_classes({input_order.SHEET: {'B4': SINGLE}})))
        self.assertEqual((older['schema'], newer['schema']), ('risk-scenario-v6', 'risk-scenario-v9'))
        self.assertFalse({'staged', 'sources', 'early_loss', 'state_exempt'} & set(older))
        # The build holds the five asset classes as funds, and which of them the early-loss tests lower is new.
        self.assertEqual(newer.pop('early_loss'), tuple(flag == 'Y' for flag in fund_overlay.SHOCKED))
        self.assertEqual(newer.pop('state_exempt'), (False,) * len(fund_overlay.TICKERS))
        # The law figures (cp4-l2b); test_new_fields_inactive holds their values.
        self.assertEqual(list(newer.pop('sources')), list(law_sources.FIGURES))
        carried = {entry.key: None if entry.optional else float(entry.carry) for entry in input_order.STAGED}
        # The example's benefit is an amount at the claim age, and the older workbook has no cell that says so (cp5-h1-3).
        self.assertEqual(newer.pop('staged'), carried | {'primary_benefit_basis': 1.0})
        # The start age of required withdrawals is blank in a new build, and v1.7.0 filled in 75 (cp5-h7-a).
        before, after = older.pop('inputs'), newer.pop('inputs')
        self.assertEqual({row: (before[row], after[row]) for row in before if before[row] != after[row]}, {67: (75.0, None)})
        # The tab cleanup cleared 39 numbers that no rule reads, and with them the yearly sums of the older surcharge table.
        gone = older['tax'].keys() - newer['tax'].keys()
        self.assertEqual(gone, {cell for cell, value in tab_cleanup.cleared_values().items() if type(value) in (int, float)})
        self.assertEqual(len(gone), 39)
        for cell in gone:
            del older['tax'][cell]
        self.assertEqual({**newer, 'schema': 'risk-scenario-v6'}, older)

    def test_blank_is_not_zero(self) -> None:
        """A blank is ``None`` in Python and a blank cell in the block VBA loads, and 0 is 0 in both."""
        optional = [row for row in STAGED if STAGED[row].optional]
        self.assertEqual(optional, [row for row, (valid, _) in VALUES.items() if None in valid])
        for entered, value in ((None, None), ('', None)):
            inputs = staged(JOINT, {44: 0, **dict.fromkeys(optional, entered)})  # A benefit needs its basis.
            self.assertEqual([inputs.values[row] for row in optional], [value] * 7)
        blocks = fixture.plan_blocks(staged(JOINT, {152: 0}), (0.03,))
        self.assertEqual([blocks['Plan'][row - 1][0] for row in (143, 144, 147, 152, 153)], [None, 0.0, 67.0, 0.0, None])
        back = fixture.load_blocks(blocks)[0].values
        self.assertEqual([back[row] for row in STAGED], [None, 0, 0, 0, 67, 1, None, None, None, 0, None])
        taken = re.search(r'If PlanBlank\(r\) And ExpenseBlank\(held\(r, 1\)\) Then\n +held\(r, 1\) = Empty\n',
                          source_of('EngineSheetRead'))
        self.assertIsNotNone(taken)

    def test_refusals_agree(self) -> None:
        """Every value the plan status refuses is refused with its text and cell, and no value it accepts is."""
        chain = cp4_gate.whole_formulas(cp4_gate.found_build()['sheets'], 'Inputs')
        for row, (valid, refused) in VALUES.items():
            self.assertIn(f'"{said_of(row)}"', chain[f'I{row}'])
            # A blank basis goes with an amount of 0, and an amount with a basis. test_policy_h1_3 holds the other pairs.
            none = {148: {44: 0}, 146: {149: 1}}.get(row, {})
            for value in valid:
                with self.subTest(row=row, value=value):
                    self.assertEqual(staged(JOINT, {**none, row: value}).values[row], value)
            for value in (*refused, True):
                with self.subTest(row=row, value=value), self.assertRaises(ScenarioError) as stopped:
                    staged(JOINT, {row: value})
                self.assertEqual(str(stopped.exception), f'Plan Inputs!E{input_order.ROWS[row]}: {said_of(row).removesuffix(".")}.')
        # VBA has no check of its own: it stops with the text of the status cell, before its general message.
        body = source_of('EngineSheetRead').split('Public Function EngineSheetRead_PrepareBase(', 1)[1].split('End Function', 1)[0]
        stop = body.split('If ready = 0 Then', 1)[1].split('If ready < 1', 1)[0]
        self.assertRegex(stop, rf'ready = ThisWorkbook\.Worksheets\("Inputs"\)\.Range\("B{input_order.STAGED_STATUS_ROW}"\)\.Value2\n'
                               r' +If VarType\(ready\) = vbString Then\n +If ready <> "OK" Then Refuse ready\n +End If\n'
                               r' +Refuse "Check the active plan inputs\."')

        # The first wrong row is named, and a birth year before any of them.
        wrong = {143: VALUES[143][1][0], 147: VALUES[147][1][0]}
        for entered, said in ((wrong, f'Plan Inputs!E{input_order.ROWS[143]}: {said_of(143)}.'),
                              ({8: 1700, **wrong}, f"Plan Inputs!{input_order.ENTRIES['E8']}: enter a whole birth year")):
            with self.subTest(entered=entered), self.assertRaises(ScenarioError) as stopped:
                staged(JOINT, entered)
            self.assertTrue(str(stopped.exception).startswith(said), stopped.exception)

    def test_a_row_added_to_the_blanks_is_blank_in_both_engines(self) -> None:
        """The one list serves the rows in use too: a blank in a listed row is ``None``, and VBA's list has the row."""
        self.assertEqual(input_order.OPTIONAL_BLANKS[0], 67)
        self.assertIsNotNone(staged(JOINT, {102: None}).values[102])
        with self.assertRaises(ScenarioError):
            staged(JOINT, {102: ''})
        with mock.patch.object(input_order, 'OPTIONAL_BLANKS', (102, *input_order.OPTIONAL_BLANKS)):
            read_blank = [staged(JOINT, {102: blank}) for blank in (None, '')]
            self.assertIn('        Case 102, 67, 122, ', engine_context.reader_mapping())
            entered = [staged(JOINT, {102: value}).digest for value in (1, 2)]
        self.assertEqual([inputs.values[102] for inputs in read_blank], [None, None])
        self.assertEqual(len({*entered, *(inputs.digest for inputs in read_blank)}), 3)

    def test_a_saved_value_that_differs_is_refused(self) -> None:
        """A saved workbook whose active cell differs from its entry is refused, but for a spouse row of a Single plan."""
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        # The build has the shorter Cash_Flow, so the saved cells are put in its columns.
        example = Path(temporary.name) / 'example.xlsm'
        ledger_layouts.present_layout(baseline.published_workbook(), example)
        with (closing(load_workbook(cp4_gate.authored(), read_only=True)) as entries,
              closing(load_workbook(example, read_only=True, data_only=True)) as saved):
            def load(entered: Mapping[str, Any], active: Mapping[int, Any]) -> dict[int, Any]:
                """Read the example as a saved workbook with some entries and some active cells replaced."""
                cells = {'B67': '', 'B144': 0, 'B145': 0, 'B146': 0, 'B147': 67, 'B148': 1, **{f'B{row}': value for row, value in active.items()}}
                # The saved cells are the five asset classes', so the build holds those as funds.
                held = fund_overlay.with_classes({input_order.SHEET: dict(entered)})
                scenario = reader._read(_Book(entries, held), _Book(saved, {'Inputs': cells}),
                                        '0' * 64, native_state_runtime=True)
                return dict(scenario.inputs)

            coverage = {input_order.ENTRIES['D143']: 2}
            self.assertEqual(load(coverage, {143: 2})[143], 2)
            self.assertIsNone(load({}, {143: ''})[143])
            for entered, active in ((coverage, {143: 1}), ({}, {143: 1})):
                with self.subTest(active=active), self.assertRaisesRegex(ScenarioError, r'Inputs!B143: saved calculation differs'):
                    load(entered, active)
            self.assertEqual(load({}, {146: 5})[146], 0)

    def test_single_plans_use_dormant_values(self) -> None:
        """A Single plan holds the dormant values whatever a spouse cell holds, a value the row refuses included."""
        plain, dormant = staged(SINGLE, {}), {146: 0, 147: 67, 149: None, 151: None, 153: None}
        self.assertEqual(tuple(dormant), JOINT_ONLY)
        for row, value in dormant.items():
            for entered in (*VALUES[row][0], *VALUES[row][1]):
                with self.subTest(row=row, entered=entered):
                    self.assertEqual(staged(SINGLE, {row: entered}), plain)
            self.assertEqual(plain.values[row], value)
            text = 'Empty' if value is None else f'{value}#'
            self.assertIn(f'    held({row}, 1) = {text}\n', source_of('EngineSheetRead'))
        self.assertEqual(set(dormant) & set(SINGLE_DORMANT_INPUTS), set())

    def test_no_rule_reads_a_staged_input(self) -> None:
        """Only the two readers name a staged input in Python, and only the sheet reader names a row in VBA. The facts name the
        eleven rows in use, six of them by the names of ``input_order``."""
        python = {path.name: named_by_python(path.read_text(encoding='utf-8'))
                  for path in sorted((TOOLS / 'risk_engine').glob('*.py'))}
        vba = {module.name: named_by_vba(module.path.read_text(encoding='ascii')) for module in ENGINE}
        print(f'scanned {len(python)} Python and {len(vba)} VBA modules')
        self.assertEqual([staged.row for staged in input_order.STAGED if staged.used], list(range(143, 154)))
        self.assertEqual(python.pop('facts.py'), {143, 144, 145, 152, 153})
        self.assertEqual({name for name, found in python.items() if found}, {'plan_inputs.py', 'scenario.py'})
        # EnginePlan has the length of its block and the rows of the money cap.
        self.assertEqual({name: found for name, found in vba.items() if found}, {
            'EngineFacts': {'143', '144', '145', '152', '153'}, 'EngineSheetRead': {str(row) for row in STAGED}, 'EnginePlan': {'146', '152', '153'}})

    def test_replaced_caches_load_the_same(self) -> None:
        """A saved value of a formula cell is never read: the draft, which has none, loads the same with one in each."""
        entered = {input_order.SHEET: {'B4': JOINT, input_order.ENTRIES['E152']: 700}}
        with TemporaryDirectory() as folder:
            book, count = Path(folder) / 'caches.xlsx', 0
            with ZipFile(cp4_gate.authored()) as source, ZipFile(book, 'x', ZIP_DEFLATED) as output:
                for item in source.infolist():
                    data = source.read(item)
                    if item.filename.startswith('xl/worksheets/sheet'):
                        count += data.count(b'</f>')
                        data = data.replace(b'</f>', b'</f><v>5</v>')
                    output.writestr(item, data)
            self.assertGreater(count, 28_000 + sum(tab_cleanup.FORMULAS.values()))
            self.assertEqual(load_plan_inputs(book, overrides=entered), load_plan_inputs(cp4_gate.authored(), overrides=entered))


def python_inputs(name: str) -> PlanInputs:
    """A recorded household's inputs, read from the tracked workbook as this release enters them."""
    return python_baseline_model.inputs(baseline.read(name))


class Controls(TestCase):
    """The checks above can fail."""

    def test_a_value_that_reaches_a_rule_is_seen(self) -> None:
        """A reader that adds a birth month to a benefit moves a figure."""
        entries = reader.staged_entries

        def leaking(sheet: Any, column: str, profile: object) -> dict[int, Any]:
            """Read the staged rows and, planted, the benefit with the birth month in it."""
            found = entries(sheet, column, profile)
            return {**found, 44: sheet[f'{column}44'].value + (found[150] or 0)}

        with mock.patch.object(reader, 'staged_entries', leaking):
            self.assertTrue(moved(HOUSEHOLDS[0]))

    def test_a_blank_read_as_zero_is_seen(self) -> None:
        """A payload that takes a blank as 0 gives the two one digest."""
        part = reader.staged_part
        with mock.patch.object(reader, 'staged_part', lambda *given: {key: value or 0 for key, value in (part(*given) or {}).items()}):
            blank, zero = digests(152, (None, 0))
        self.assertEqual(blank, zero)

    def test_a_key_left_out_is_seen(self) -> None:
        """A payload without a row gives all its values one digest."""
        part = reader.staged_part
        with mock.patch.object(reader, 'staged_part', lambda *given: {
                key: value for key, value in (part(*given) or {}).items() if key != 'hsa_coverage'}):
            self.assertEqual(len(set(digests(143, (None, 0, 1)))), 1)

    def test_a_rule_that_names_a_row_is_seen(self) -> None:
        """The scans find a staged key, a row as an index, in a pair or as an argument, and pass a row of a tax table."""
        for text in ('inputs.values[146]', '_number(inputs, 152)', "staged['hsa_coverage']", 'input_order.STAGED',
                     'from input_order import STAGED', 'reader.staged_entries(sheet)'):
            self.assertTrue(named_by_python(text), text)
        self.assertEqual(named_by_python('rows = (144, 7, 8)\nledger.STAGED'), set())
        self.assertEqual(named_by_python('budget, share = (42, 144)'), {144})
        self.assertEqual(named_by_vba('shareRow = 144'), {'144'})
        for text in ("x = EnginePlan_Number(146) ' EnginePlan_Has(150)", 'x = Range("B146").Value2', 'x = Range("$B$146").Value2',
                     'x = Pick(held, 146)', 'Case 146', 'Case 7, 146', 'For r = 146 To 200', 'For r = 1 To 146'):
            self.assertEqual(named_by_vba(text), {'146'}, text)
        self.assertEqual(named_by_vba('RowFor(singleFiler, 144, 6)'), set())


if __name__ == '__main__':
    main()
