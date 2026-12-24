"""The CP4 no-movement gate: every figure, formula and engine module is CP3's while L05 stages its structures.

Milestone L05 adds 17 staged inputs, 60 blank ledger fields and 6 law source blocks. None is used by a rule,
so none may change a result. This module is written before any of them and holds each L05 task to that.

States of a staged item (an input, a ledger field or a source block):

- absent: not in the tree. Every item at L-0.
- placed: in the workbook and the layout maps, read by nothing. Inputs after cp4-l1a1 and cp4-l1a2.
- staged: read by both engines, typed and validated, part of the fingerprint, used by no rule; a field is
  written blank. Inputs after cp4-l1b, fields after cp4-l2a, blocks after cp4-l2b.
- active: a rule uses it. Its CP5 unit moves it there, never L05.

Invariants, after every L05 task:

- N1. Python figures: for the 55 recorded plans every ledger and funding number is the stage LS record's by
  hex, and the market part is that record's by hex on the recording machine and to the cent elsewhere (``Engine``).
- N2. Example figures: in each of the build's three scenarios the inputs read on CP3 keys, the base view of
  the 414 CP3 fields and the market run are the CP3 record's (``Example``).
- N3. Workbook formulas: each formula of the 24 sheets L05 does not touch has its CP3 text at its CP3 address.
  On ``Plan Inputs``, ``Inputs`` and ``Engine_State`` a formula differs only by a declared move. No defined
  name and no literal of ``Inputs`` rows 1 to 142 changes but a declared one (``Build``).
- N4. VBA rules: every engine module is byte for byte CP3's but for a declared module, and in that only the
  declared parts differ (``Engines``).
- N5. Inactive: under each listed value of each staged input and block, N2 holds; the fingerprint is the
  unedited one while the entry is placed and differs for each value once it is staged; a staged field is
  blank in every row of the example and of the 55 plans (``Staged``).
- N6. Identity: the reader's digest of the CP3 parts of what it reads is the recorded v6 digest, and the
  digest of a new build moves only when a task declares the new schema (``Example``).
- N7. Append only: a CP3 input row, law literal and ledger field (name, sheet, column) keeps its address,
  and a new field comes after the last CP3 column of its sheet (``Example``).

The gate has two parts. Frozen: this module, ``cp4_gate`` and ``golden/cp4_gate``, written once at L-0 from
the CP3 tree; a later task that needs one of them changed has a finding for the lead. Declared:
``cp4_declared_inputs`` and ``cp4_declared_fields``, empty at L-0. The gate accepts exactly what they list:
a difference no entry declares fails, and so does an entry that is not what happened.

Not held here, and why. The VBA engine is not run: it runs only in Calc and Excel, so its figures are held by
its unchanged text (N4) and by each task's Calc parity checks. The labels, notes, validations, conditional
formats and links of ``Plan Inputs`` and the staged rows of ``Inputs`` are new work that ``test_ordered_inputs``
and ``test_new_inputs_inactive`` hold. N8 (the workbook, the Python reader and the VBA reader refuse the same
values) needs the refusals, which cp4-l1a2 and cp4-l1b write with their own tests. The test harness modules
under ``tools/vba/harness`` are no part of the product. The workbook read is the draft the tree authors with
no spreadsheet program; it holds the formulas, names and entered values of the build, not its saved results.
"""

from __future__ import annotations

from collections import Counter
from dataclasses import replace
import math
import re
from unittest import TestCase

from cutover import dispositions
import cp4_gate as gate
import input_order
import ls_record
import precision_moves as moves
import precision_record
import python_baseline as baseline
from test_cutover_phase_3 import known_tests
from test_python_baseline import differences

MANIFEST_SHA256 = '0000000000000000000000000000000000000000000000000000000000000000'  # set when the record is written
BY_HEX = baseline.machine() == ls_record.manifest()['machine']
SEEN: Counter[str] = Counter()
# A small module for the controls: two procedures under their comments, and a constant above them.
MODULE = ("Option Explicit\nPrivate Const LIMIT As Long = 3\n\n' Rule: the first.\nPublic Function First() As Long\n"
          "    First = LIMIT\nEnd Function\n\n' Rule: the second.\nPrivate Sub Second()\nEnd Sub\n")


def tearDownModule() -> None:
    """Print what was compared, so that a figure in a description comes from a run."""
    how = 'by hex' if BY_HEX else 'to the cent and none by hex on this machine'
    print(f'\n{gate.GOLDEN.name}: {SEEN["plans"]} base plans by hex ({SEEN["ledger_numbers"]} ledger and '
          f'{SEEN["funding_numbers"]} funding numbers); market of the LS record: {SEEN["by_hex"]} paths by hex and '
          f'{SEEN["to_the_cent"]} to the cent; {SEEN["untouched"]} untouched and {SEEN["moving"]} moving sheets, '
          f'{SEEN["formulas"]} formula cells, {SEEN["names"]} names, {SEEN["literals"]} literals; example: '
          f'{SEEN["scenarios"]} scenarios, {SEEN["input_values"]} input values, {SEEN["law_literals"]} law literals, '
          f'{SEEN["view_cells"]} view cells by hex, {SEEN["example_endings"]} market endings {how}; {SEEN["modules"]} VBA '
          f'modules in {SEEN["module_parts"]} parts; declared entries {SEEN["declared"]}; staged inputs {SEEN["inputs"]}, '
          f'staged fields {SEEN["fields"]}, table blocks {SEEN["blocks"]} ({SEEN["values"]} values entered, '
          f'{SEEN["blank_cells"]} staged cells blank in {SEEN["staged_plans"]} plans). The VBA engine is not run by this gate.')


def nudged(value: str) -> str:
    """Move a stored number to the next double above it."""
    return math.nextafter(float.fromhex(value), math.inf).hex()


class Record(TestCase):
    """The record is the CP3 tree's, pinned, and only that tree may write it, once."""

    def test_manifest_is_pinned_and_lists_the_files(self) -> None:
        """The manifest's hash, the commit and trees it names, its counts, and each file and hash it lists."""
        self.assertEqual(precision_record.digest(gate.RECORD), MANIFEST_SHA256)
        found, build, example = gate.manifest(), gate.recorded_build(), gate.recorded_example()
        self.assertEqual((found['schema'], found['stage'], found['cp3_commit'], found['tools_tree'], found['contracts_tree']),
                         (gate.SCHEMA, gate.STAGE, gate.CP3_COMMIT, gate.TOOLS_TREE, gate.CONTRACTS_TREE))
        on_disk = {path.name for path in gate.GOLDEN.iterdir()}
        self.assertEqual(on_disk, {gate.RECORD.name, *found['files']})
        for name, digest in found['files'].items():
            self.assertEqual(precision_record.digest(gate.GOLDEN / name), digest, name)
        self.assertEqual(found['counts'], gate.counts(build, example))
        self.assertEqual((found['counts']['sheets'], found['counts']['untouched_sheets'], found['counts']['formula_cells'],
                          found['counts']['modules'], found['counts']['fields'], found['counts']['view_cells']),
                         (27, 24, 28235, 31, 414, 414 * 126))
        self.assertEqual(found['sheets'], {sheet: {'formulas': len(cells), 'sha256': gate.cells_digest(cells)}
                                           for sheet, cells in build['sheets'].items()})
        self.assertEqual(found['modules'], {name: module['sha256'] for name, module in build['modules'].items()})
        self.assertEqual(found['digests'], {scenario: held['inputs']['digest']['text']
                                            for scenario, held in example['scenarios'].items()})
        # The record leans on the stage LS record for the engine's figures: that manifest, and the same machine.
        # Scenario 1 is the Example plan of that record, so its market run here is that record's, number for number.
        self.assertEqual((found['ls_manifest_sha256'], found['machine']),
                         (precision_record.digest(ls_record.MANIFEST), ls_record.manifest()['machine']))
        market, first = ls_record.read_market(), example['scenarios']['1']['market']
        self.assertEqual(first, {**market[moves.ENDINGS], **market['stress_codes']})

    def test_recorder_refuses_any_other_tree(self) -> None:
        """Each wrong state is refused by name, and writing here is refused and changes nothing."""
        trees, other = (gate.TOOLS_TREE, gate.CONTRACTS_TREE), ('0' * 40, gate.CONTRACTS_TREE)
        machine = ls_record.manifest()['machine']
        self.assertIsNone(gate.refusal(trees, trees, '', [], machine))
        for state, said in (((other, trees, '', [], machine), 'folders of this checkout'),
                            ((trees[::-1], trees, '', [], machine), 'folders of this checkout'),
                            ((trees, other, '', [], machine), 'folders of commit'),
                            ((trees, ('', ''), '', [], machine), 'folders of commit'),
                            ((trees, trees, ' M tools/input_order.py', [], machine), 'not clean'),
                            ((trees, trees, '?? scratch.txt', [], machine), 'not clean'),
                            ((trees, trees, '', ['RECORD.json'], machine), 'never written over'),
                            ((trees, trees, '', [], 'linux-x86_64'), 'recorded on')):
            with self.subTest(state=state):
                self.assertIn(said, gate.refusal(*state) or '')
        before = {path.name: precision_record.digest(path) for path in gate.GOLDEN.iterdir()}
        with self.assertRaises(SystemExit) as refused:
            gate.write()
        self.assertRegex(str(refused.exception.code), 'never written over|not clean|folders of')
        self.assertEqual({path.name: precision_record.digest(path) for path in gate.GOLDEN.iterdir()}, before)

    def test_declared_lists_hold_only_what_a_task_may_declare(self) -> None:
        """Each entry names a task of L05, a moving sheet and a thing once; a list the gate does not read is refused."""
        found = gate.declared()
        self.assertEqual(gate.declared_problems(found), [])
        SEEN['declared'] = sum(len(getattr(found, name)) for name in found.__dataclass_fields__ if name != 'fingerprint')
        shift = gate.Shift('cp4-l1a1', 'Plan Inputs', ('A', 'G'), (20, 30), 2)
        cells = gate.Cells('cp4-l1a1', 'Inputs', ('J1',), 'changed', 1, 'a', 'b')
        staged = gate.StagedInput('cp4-l1b', 'planted', 143, (None, 1), 'staged')
        for planted, said in ((gate.Declared(shifts=(replace(shift, task='cp3-k9'),)), 'not a task of L05'),
                              (gate.Declared(shifts=(replace(shift, sheet='Summary'),)), 'may move'),
                              (gate.Declared(shifts=(shift, replace(shift, rows=(30, 40)))), 'no other shift moves'),
                              (gate.Declared(literals=(replace(cells, cells=('A143',)),)), 'rows 1 to 142'),
                              (gate.Declared(staged_inputs=(replace(staged, values=(1, 1)),)), 'two different values'),
                              (gate.Declared(staged_inputs=(replace(staged, state='active'),)), 'placed or staged'),
                              (gate.Declared(staged_inputs=(staged, staged)), 'declared 2 times')):
            with self.subTest(said=said):
                self.assertIn(said, ' '.join(gate.declared_problems(planted)))

    def test_the_count_of_tests_closes(self) -> None:
        """The tests of before L05, less those it retired, plus its own and those it added elsewhere, are the tests of now."""
        current, counts = known_tests(), dispositions.STAGING_COUNTS
        own = {test for test in current if test.split('.')[0] in dispositions.STAGING_MODULES}
        added = set(dispositions.STAGING_ADDED)
        retired = {test for row in dispositions.STAGING_TESTS for test in row.tests}
        self.assertEqual((sorted(added - current), sorted(added & own), sorted(retired & current)), ([], [], []))
        for row in dispositions.STAGING_TESTS:
            self.assertTrue(row.tests and row.reason.strip())
            self.assertEqual(sorted(set(row.held_by) - current), [], row.reason)
        self.assertEqual((counts['tests'], counts['added']), (len(retired), len(own | added)))
        # The record follows the closeout's, and the records after the closeout carry the count to now.
        self.assertIs(dispositions.LATER_COUNTS[0], counts)
        self.assertEqual(len(current), dispositions.tests_now())


class Engine(TestCase):
    """N1: the Python engine gives the stage LS record."""

    def test_base_plans_are_the_ls_record(self) -> None:
        """The 55 base plans, every ledger and funding number, by hex."""
        problems, seen = gate.ls_base_plans()
        SEEN.update(seen)
        self.assertEqual(problems[:12], [], f'{len(problems)} figures differ')
        self.assertEqual(seen['plans'], 55)

    def test_market_is_the_ls_record(self) -> None:
        """The endings, stress codes, price paths and tapes by hex where they were recorded; elsewhere to the cent."""
        problems, seen = gate.ls_market(by_hex=BY_HEX)
        SEEN.update(seen)
        self.assertEqual(problems, [])
        self.assertEqual(sum(seen[how] for how in ('by_hex', 'to_the_cent')), 2000 + 33 + 312)


class Build(TestCase):
    """N3 on the workbook this tree authors, against the recorded CP3 build."""

    record: gate.Record
    found: gate.Record
    declared: gate.Declared

    @classmethod
    def setUpClass(cls) -> None:
        """Read the record, author the workbook once and read it, and join the declared lists."""
        cls.record, cls.found, cls.declared = gate.recorded_build(), gate.found_build(), gate.declared()

    def test_untouched_sheets_keep_every_formula(self) -> None:
        """The build holds the 27 sheets in order, and 24 of them each formula of CP3 at its address."""
        self.assertEqual(self.found['order'], self.record['order'])
        pinned = gate.manifest()['sheets']
        for sheet in self.record['order']:
            if sheet not in gate.MOVING:
                with self.subTest(sheet=sheet):
                    self.assertEqual(gate.sheet_findings(self.record['sheets'], self.found['sheets'], sheet, self.declared), [])
                    self.assertEqual(gate.cells_digest(self.found['sheets'][sheet]), pinned[sheet]['sha256'])
                    SEEN.update(untouched=1, formulas=len(self.found['sheets'][sheet]))
        self.assertEqual(SEEN['untouched'], 24)

    def test_moving_sheets_differ_only_as_declared(self) -> None:
        """Plan Inputs, Inputs and Engine_State hold the CP3 formulas with the declared moves, and each relay is the map's."""
        self.assertEqual(gate.shift_findings(self.record['sheets'], self.declared.shifts), [])
        for sheet in gate.MOVING:
            with self.subTest(sheet=sheet):
                self.assertEqual(gate.sheet_findings(self.record['sheets'], self.found['sheets'], sheet, self.declared), [])
                SEEN.update(moving=1, formulas=len(self.found['sheets'][sheet]))
        relays = self.found['sheets']['Inputs']
        self.assertEqual({source: relays.get(source) for source in input_order.ENTRIES},
                         {source: input_order.relay(source)[1:] for source in input_order.ENTRIES})

    def test_names_and_labels(self) -> None:
        """Each defined name, and each label, unit and note of Inputs rows 1 to 142, is CP3's or a declared one."""
        self.assertEqual(gate.name_findings(self.record['names'], self.found['names'], self.declared.names), [])
        self.assertEqual(gate.cell_findings('literal', 'Inputs', self.record['literals'], self.found['literals'],
                                            self.declared.literals), [])
        SEEN.update(names=len(self.found['names']), literals=len(self.found['literals']))


class Example(TestCase):
    """N2, N6 and N7 on the example of the authored workbook, through the Python reader and engine."""

    record: gate.Record
    declared: gate.Declared

    @classmethod
    def setUpClass(cls) -> None:
        """Read the record and join the declared lists."""
        cls.record, cls.declared = gate.recorded_example(), gate.declared()

    def test_inputs_read_are_the_record(self) -> None:
        """In each scenario: the values on CP3 rows, the one-time expenses, law literals, allocation, risk settings and policy."""
        for scenario in gate.SCENARIOS:
            with self.subTest(scenario=scenario):
                was = self.record['scenarios'][str(scenario)]['inputs']
                self.assertEqual(gate.input_findings(was, gate.stored_inputs(gate.example(scenario).inputs), self.declared), [])
                SEEN.update(scenarios=1, input_values=len(was['values']), law_literals=len(was['law']))

    def test_base_view_is_the_record(self) -> None:
        """In each scenario every cell of every CP3 field by hex, each field where it was, and a staged field blank."""
        self.assertEqual(gate.field_findings(self.record['fields'], gate.registry(), self.declared.staged_fields), [])
        for scenario in gate.SCENARIOS:
            with self.subTest(scenario=scenario):
                was = self.record['scenarios'][str(scenario)]['view']
                found = gate.stored_view(gate.example(scenario).view)
                self.assertEqual(gate.view_findings(was, found, self.declared.staged_fields), [])
                SEEN['view_cells'] += sum(map(len, was['values'].values()))

    def test_market_run_is_the_record(self) -> None:
        """In each scenario the 2,000 endings and 33 stress codes: by hex where recorded, elsewhere to the cent."""
        for scenario in gate.SCENARIOS:
            with self.subTest(scenario=scenario):
                was = self.record['scenarios'][str(scenario)]['market']
                self.assertEqual(gate.figure_findings(was, gate.market_figures(gate.example(scenario).inputs), by_hex=BY_HEX), [])
                SEEN['example_endings'] += sum(place.endswith('.end') for place in was)

    def test_cp3_digest_survives(self) -> None:
        """The reader's digest of the CP3 parts is the recorded v6 digest, and the build's own moves only if declared."""
        for scenario in gate.SCENARIOS:
            with self.subTest(scenario=scenario):
                was = self.record['scenarios'][str(scenario)]['inputs']
                inputs = gate.example(scenario).inputs
                self.assertEqual(gate.cp3_digest(gate.authored(), inputs, was), was['digest']['text'])
                self.assertEqual(inputs.digest != was['digest']['text'], self.declared.fingerprint_moved)


class Engines(TestCase):
    """N4 on the VBA engine modules."""

    def test_vba_modules_differ_only_as_declared(self) -> None:
        """Each module is CP3's byte for byte, or declared with exactly the parts that differ."""
        record, texts = gate.recorded_build()['modules'], gate.sources()
        self.assertEqual(gate.module_findings(record, texts, gate.declared().modules), [])
        SEEN.update(modules=len(texts), module_parts=sum(len(gate.module_parts(text)) for text in texts.values()))


class Staged(TestCase):
    """N5 over whatever is staged: nothing at L-0, and the count says so."""

    def test_every_staged_value_keeps_every_figure(self) -> None:
        """Each value of each staged input and block keeps the example's figures, and each staged field is blank."""
        problems, seen = gate.staged_findings(gate.authored(), gate.declared(), by_hex=BY_HEX)
        SEEN.update({**{name: seen[name] for name in ('inputs', 'fields', 'blocks', 'values', 'blank_cells')},
                     'staged_plans': seen['plans']})
        print(f'staged inputs {seen["inputs"]}, staged fields {seen["fields"]}, table blocks {seen["blocks"]}')
        self.assertEqual(problems, [])
        self.assertEqual(seen['plans'], 55 if seen['fields'] else 0)


class Controls(TestCase):
    """The gate can fail: each planted move is seen by the check that holds it, and a declared one is accepted."""

    def test_each_planted_move_is_seen(self) -> None:
        """A double, a reference, a module byte, a move declared and not made, and a staged value in a live row."""
        build, example = gate.recorded_build(), gate.recorded_example()
        sheets, first, nothing = build['sheets'], example['scenarios']['1'], gate.Declared()

        with self.subTest('one double moved in a view, in an input, in a base plan and in an ending'):
            view = first['view']
            name, position = next((name, position) for name, column in view['values'].items()
                                  for position, value in enumerate(column) if baseline.is_hex(value) and float.fromhex(value) > 1)
            column = [nudged(value) if at == position else value for at, value in enumerate(view['values'][name])]
            lines = gate.view_findings(view, {**view, 'values': {**view['values'], name: column}}, ())
            self.assertEqual((len(lines), f'view {name}[{position}]' in lines[0]), (1, True), lines)
            inputs = first['inputs']
            lines = gate.input_findings(inputs, {**inputs, 'values': {**inputs['values'], '14': nudged(inputs['values']['14'])}}, nothing)
            self.assertEqual((len(lines), 'inputs values.14' in lines[0]), (1, True), lines)
            plan = ls_record.read(moves.RECORDED[0], baseline.EXAMPLE)
            place = next(place for place, value in moves.flat(plan) if baseline.is_hex(value) and float.fromhex(value) > 1)
            self.assertEqual(len(differences(plan, moves.shifted(plan, {place: 1}))), 1)
            market = first['market']
            planted = {**market, 'fixed:1.end': nudged(market['fixed:1.end'])}
            self.assertEqual(gate.figure_findings(market, planted, by_hex=True), [f'fixed:1.end: {market["fixed:1.end"]} -> {planted["fixed:1.end"]}'])
            self.assertEqual(gate.figure_findings(market, planted, by_hex=False), [])
            dollar = {**market, 'fixed:1.end': (float.fromhex(market['fixed:1.end']) + 1).hex(), '2011.first_shortfall_age': 99}
            self.assertEqual([line.rsplit(': ', 1)[0] for line in gate.figure_findings(market, dollar, by_hex=False)],
                             ['2011.first_shortfall_age', 'fixed:1.end'])

        with self.subTest('one reference changed in a recorded sheet'):
            for sheet in ('Summary', 'Engine_State'):
                address, text = next((address, text) for address, text in sheets[sheet].items() if re.search(r'\$B\$\d+', text))
                changed = re.sub(r'\$B\$(\d+)', lambda found: f'$B${int(found[1]) + 1}', text, count=1)
                lines = gate.sheet_findings(sheets, {**sheets, sheet: {**sheets[sheet], address: changed}}, sheet, nothing)
                self.assertEqual(len(lines), 1, lines)
                self.assertRegex(lines[0], f'1 formulas of {sheet} differ from CP3 and no task declares them: [A-Z]+[0-9]+: ')
            names = build['names']
            lines = gate.name_findings(names, {**names, 'Engine_In_Plan': 'Inputs!$B$1:$B$159'}, ())
            self.assertEqual(lines, ['the name Engine_In_Plan differs from CP3 and no task declares it: Inputs!$B$1:$B$141 -> Inputs!$B$1:$B$159'])
            literals = build['literals']
            self.assertEqual(len(gate.cell_findings('literal', 'Inputs', literals, {**literals, 'J1': '{"text":"v2"}'}, ())), 1)

        with self.subTest('one undeclared module byte'):
            record, changed = gate.modules_of({'Planted': MODULE}), MODULE.replace('First = LIMIT', 'First = LIMIT + 1')
            self.assertEqual(gate.module_findings(record, {'Planted': MODULE}, ()), [])
            lines = gate.module_findings(record, {'Planted': changed}, ())
            self.assertEqual(lines, ["Planted.bas differs from CP3 and no task declares it: ['First']"])
            entry = gate.Module('cp4-l1a1', 'Planted', ('First',), record['Planted']['sha256'], gate.text_digest(changed))
            self.assertEqual(gate.module_findings(record, {'Planted': changed}, (entry,)), [])
            self.assertEqual(gate.suggested_modules('cp4-l1a1', record, {'Planted': changed}), [entry])
            also = changed.replace('LIMIT As Long = 3', 'LIMIT As Long = 4')
            lines = gate.module_findings(record, {'Planted': also}, (replace(entry, after=gate.text_digest(also)),))
            self.assertEqual(len(lines), 1)
            self.assertIn("the parts that differ from CP3 are ['(declarations)', 'First']", lines[0])
            self.assertEqual(len(gate.module_findings(record, {'Planted': MODULE, 'Other': MODULE}, ())), 1)

        with self.subTest('one declared move that did not happen'):
            shift = gate.Shift('cp4-l1a1', 'Plan Inputs', ('A', 'G'), (12, 121), 3)
            moved = replace(nothing, shifts=(shift,))
            for sheet in gate.MOVING:
                self.assertNotEqual(gate.sheet_findings(sheets, sheets, sheet, moved), [], sheet)
            self.assertEqual(len(gate.shift_findings(sheets, (replace(shift, rows=(500, 600)),))), 1)
            text = sheets['Inputs']['B70']
            entry = gate.Cells('cp4-l1a2', 'Inputs', ('B70',), 'changed', 1, gate.cells_digest({'B70': text}), gate.cells_digest({'B70': text}))
            lines = gate.sheet_findings(sheets, sheets, 'Inputs', replace(nothing, formulas=(entry,)))
            self.assertEqual((len(lines), 'did not change' in lines[0]), (1, True), lines)
            lines = gate.sheet_findings(sheets, sheets, 'Inputs', replace(nothing, formulas=(replace(entry, cells=('B143',), kind='added'),)))
            self.assertEqual((len(lines), '0 in this tree' in lines[0]), (1, True), lines)
            name = gate.Name('cp4-l1b', 'Engine_In_Plan', build['names']['Engine_In_Plan'], 'Inputs!$B$1:$B$159')
            self.assertEqual(len(gate.name_findings(build['names'], build['names'], (name,))), 1)
            record = gate.modules_of({'Planted': MODULE})
            idle = gate.Module('cp4-l1a1', 'Planted', ('First',), record['Planted']['sha256'], record['Planted']['sha256'])
            self.assertEqual(len(gate.module_findings(record, {'Planted': MODULE}, (idle,))), 2)
            self.assertEqual(len(gate.view_findings(first['view'], first['view'], ('projection.senior_deduction',))), 1)
            self.assertEqual(len(gate.field_findings(example['fields'], example['fields'], ('projection.senior_deduction',))), 1)
            self.assertEqual(len(gate.input_findings(first['inputs'], first['inputs'], replace(nothing, reader_fields=('staged',)))), 1)
            self.assertEqual(len(gate.input_findings(first['inputs'], first['inputs'], replace(nothing, fingerprint='risk-scenario-v7'))), 1)

        with self.subTest('one declared move that happened is accepted, and refused without its entry'):
            row = int(re.search(r'\$D\$(\d+)', sheets['Inputs']['D53'])[1])  # where Plan Inputs holds the last plan age
            to = row + 200
            shift = gate.Shift('cp4-l1a1', 'Plan Inputs', ('A', 'G'), (row, row), 200)
            planted: dict[str, dict[str, str]] = {}
            for sheet in gate.MOVING:
                planted[sheet] = {}
                for address, text in gate.whole_formulas(sheets, sheet).items():
                    text = re.sub(rf"((?:'Plan Inputs'!\$[A-G]\$|Plan Inputs![A-G]|Plan Inputs row )){row}(?!\d)", rf'\g<1>{to}', text)
                    if sheet == 'Plan Inputs' and address == f'B{row}':
                        address, text = f'B{to}', text.replace(f'D{row}:F{row}', f'D{to}:F{to}')
                    planted[sheet][address] = text
            moved = {**sheets, **planted}
            self.assertEqual(gate.shift_findings(sheets, (shift,)), [])
            for sheet in gate.MOVING:
                self.assertEqual(gate.sheet_findings(sheets, moved, sheet, replace(nothing, shifts=(shift,))), [], sheet)
                self.assertNotEqual(gate.sheet_findings(sheets, moved, sheet, nothing), [], sheet)
            # The shift and the cells that --declare prints are accepted, and no fewer.
            suggested = gate.suggested_shifts('cp4-l1a1', sheets, moved)
            self.assertEqual([(found.sheet, found.rows[0], found.by) for found in suggested], [('Plan Inputs', row, 200)])
            for sheet in gate.MOVING:
                self.assertEqual(gate.sheet_findings(sheets, moved, sheet, replace(nothing, shifts=tuple(suggested))), [], sheet)
            state = {**sheets['Engine_State'], 'B4': sheets['Engine_State']['B4'] + '&""', 'BZ900': '1+1', 'BZ901': '2+2'}
            changed = {**sheets, 'Engine_State': state}
            entries = gate.suggested_cells('cp4-l1b', 'Engine_State', gate.expected_formulas(sheets, 'Engine_State', ()),
                                           gate.whole_formulas(changed, 'Engine_State'))
            self.assertEqual([(entry.cells, entry.kind, entry.count) for entry in entries],
                             [(('B4',), 'changed', 1), (('BZ900:BZ901',), 'added', 2)])
            self.assertEqual(gate.sheet_findings(sheets, changed, 'Engine_State', replace(nothing, formulas=tuple(entries))), [])
            self.assertEqual(len(gate.sheet_findings(sheets, changed, 'Engine_State', replace(nothing, formulas=tuple(entries[:1])))), 1)
            self.assertEqual(len(gate.sheet_findings(sheets, changed, 'Summary', replace(nothing, formulas=tuple(entries)))), 0)

        with self.subTest('one staged value copied into a live row, and one staged field that holds a value'):
            book, declared = gate.authored(), replace(gate.declared(), staged_inputs=(), staged_blocks=())
            live = gate.StagedInput('cp4-l1b', 'planted_benefit', 44, (0.0, 12345.0), 'staged')
            problems, seen = gate.staged_findings(book, replace(declared, staged_inputs=(live,)), by_hex=BY_HEX, views=())
            self.assertEqual((seen['inputs'], seen['values']), (1, 2))
            self.assertTrue(any('planted_benefit = 12345.0: inputs values.44' in line for line in problems), problems)
            self.assertTrue(any('planted_benefit = 12345.0: view ' in line for line in problems), problems)
            self.assertTrue(any('every staged entry at its last value' in line for line in problems), problems)
            placed = replace(live, state='placed')
            problems, _ = gate.staged_findings(book, replace(declared, staged_inputs=(placed,)), by_hex=BY_HEX,
                                               market=False, views=())
            self.assertTrue(any('a placed entry moves the fingerprint' in line for line in problems), problems)
            block = gate.StagedBlock('cp4-l2b', 'planted_block', 'Tax_Tables!B7', (0.12, 0.5), 'staged')
            problems, seen = gate.staged_findings(book, replace(declared, staged_blocks=(block,)), by_hex=BY_HEX,
                                                  market=False, views=())
            self.assertEqual((seen['blocks'], seen['values']), (1, 2))
            self.assertTrue(any('planted_block = 0.5: inputs law.B7' in line for line in problems), problems)
            self.assertFalse(any('planted_block = 0.12' in line for line in problems), problems)
            absent = replace(declared, staged_inputs=(replace(live, row=400),), staged_fields=())
            problems, _ = gate.staged_findings(book, absent, by_hex=BY_HEX)
            self.assertEqual(problems, ['planted_benefit: Inputs row 400 has no entry cell in the layout map'])
            field = replace(declared, staged_fields=('projection.plan_year_number',))
            problems, seen = gate.staged_findings(book, field, by_hex=BY_HEX, views=[('planted', gate.example(1).view)])
            self.assertEqual((len(problems), seen['plans']), (1, 1))
            self.assertRegex(problems[0], r'^planted: \d+ staged cells hold a value: ')
