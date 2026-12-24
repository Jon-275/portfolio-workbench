"""The CP4 no-movement gate: figures, formulas, literals and engine modules stay CP3's while L05 stages its structures.

Milestone L05 adds staged inputs, blank ledger fields and law source blocks. None is used by a rule,
so none may change a result. This module is written before any of them and holds each L05 task to that.

States of a staged item (an input, a ledger field or a source block):

- absent: not in the tree. Every item at L-0.
- placed: in the workbook and the layout maps, read by nothing. Inputs after cp4-l1a1 and cp4-l1a2.
- staged: read by both engines, typed and validated, part of the fingerprint, used by no rule; a field is
  written blank. Inputs after cp4-l1b, fields after cp4-l2a, blocks after cp4-l2b.
- active: a rule uses it. Its CP5 unit moves it there, never L05.

Invariants, after every L05 task:

- N1. Python figures: for the 55 recorded plans every ledger and funding number is the stage LS record's by
  hex. The market part is that record's by hex on the recording machine; elsewhere its outcomes are equal and
  its endings equal to the cent, and the digests it holds are not compared (``Engine``).
- N2. Example figures: in each of the build's three scenarios, and in scenario 2 with detailed healthcare
  entered, the inputs read on CP3 keys and the base view of the 414 CP3 fields are the CP3 record's by hex. The
  market run is, by the machine rule of N1, for the three scenarios (``Example``).
- N3. Workbook: each formula and each literal cell of the 27 sheets has its CP3 text at its CP3 address, but
  for a declared move; on the 24 sheets L05 does not move no formula may be declared, and each looks as at CP3
  but for a declared element of its part. No defined name changes but a declared one. A new literal of
  ``Tax_Tables`` lies in the cells of a declared source block (``Build``).
- N4. VBA rules: every engine module is byte for byte CP3's but for a declared module, and in that only the
  declared parts differ (``Engines``).
- N5. Inactive (``Staged``). The layout map holds no entry cell but CP3's and the declared staged inputs'. Under
  each listed value of each staged input and block, entered alone in each of the four readings of the example,
  the inputs read and the base view are those of N2. While an entry is placed no value moves the fingerprint
  or what is read; once it is staged each value has its own of both, but in a Single plan for an entry
  declared joint only. The market run is repeated only with every staged entry at its last value at once, in
  scenarios 1 and 2. A staged field is blank in every row of the example and of the 55 plans.
- N6. Identity: the reader's digest of the CP3 parts of what it reads is the recorded v6 digest, and the
  digest of a new build moves only when a task declares the new schema (``Example``).
- N7. Append only: a CP3 input row, law literal and ledger field (name, sheet, column) keeps its address,
  and a new field comes after the last CP3 column of its sheet (``Example``).

The gate has two parts. Frozen: this module, ``cp4_gate`` and ``golden/cp4_gate``, written at L-0 from
the CP3 tree; a later task that needs one of them changed has a finding for the lead. Declared:
``cp4_declared_inputs`` and ``cp4_declared_fields``, empty at L-0. The gate accepts exactly what they list:
a difference no entry declares fails, and so does an entry that is not what happened.

Not held here, and why.

- The VBA engine is not run: it runs only in Calc and Excel, so its figures are held by its unchanged text
  (N4) and by each task's Calc parity checks. The test harness modules under ``tools/vba/harness`` are no part
  of the product.
- The base view is held for the example only. The 55 plans hold the ledger and funding numbers (N1).
- Staged values are entered in the example only. The 55 plans are read from saved records, which have no cell
  for a staged input, so they hold the engine and the blank fields and no staged value.
- How ``Plan Inputs``, ``Inputs`` and ``Engine_State`` look (formats, validations, conditional formats,
  protection, widths, links) is new work that ``test_ordered_inputs`` and ``test_new_inputs_inactive`` hold.
  Workbook-wide settings (calculation mode, opening view, theme) are not held.
- N8 (the workbook, the Python reader and the VBA reader refuse the same values) needs the refusals, which
  cp4-l1a2 and cp4-l1b write with their own tests.
- The workbook read is the draft the tree authors with no spreadsheet program: the formulas, names and
  entered values of the build, not its saved results or its build stamp.
"""

from __future__ import annotations

from collections import Counter
from dataclasses import replace
import atexit
import math
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from typing import Any
from unittest import TestCase
from unittest.mock import patch
from zipfile import ZipFile

from cutover import dispositions
import cp4_gate as gate
import input_order
import ls_record
import precision_moves as moves
import precision_record
import python_baseline as baseline
from test_cutover_phase_3 import known_tests
from test_python_baseline import differences

MANIFEST_SHA256 = '466f513dada4e3b5fdb22a7e1398de883fb9b6a7e2ae23fe032b667c0fa96eaa'
BY_HEX = baseline.machine() == ls_record.manifest()['machine']
SEEN: Counter[str] = Counter()
# A small module for the controls: two procedures under their comments, and a constant above them.
MODULE = ("Option Explicit\nPrivate Const LIMIT As Long = 3\n\n' Rule: the first.\nPublic Function First() As Long\n"
          "    First = LIMIT\nEnd Function\n\n' Rule: the second.\nPrivate Sub Second()\nEnd Sub\n")


def tearDownModule() -> None:
    """Print what was compared, so that a figure in a description comes from a run."""
    how = 'by hex' if BY_HEX else 'to the cent and none by hex on this machine'
    left = '' if BY_HEX else f' Not compared on this machine: {"; ".join(gate.ELSEWHERE)}.'
    print(f'\n{gate.GOLDEN.name}: {SEEN["plans"]} base plans by hex ({SEEN["ledger_numbers"]} ledger and '
          f'{SEEN["funding_numbers"]} funding numbers); market of the LS record: {SEEN["by_hex"]} paths by hex and '
          f'{SEEN["to_the_cent"]} to the cent; {SEEN["untouched"]} untouched and {SEEN["moving"]} moving sheets, '
          f'{SEEN["formulas"]} formula cells, {SEEN["literals"]} literal cells, {SEEN["names"]} names, {SEEN["looks"]} elements of '
          f'how the untouched sheets look; example: {SEEN["readings"]} readings, {SEEN["input_values"]} input values, '
          f'{SEEN["law_literals"]} law literals, {SEEN["view_cells"]} view cells by hex, {SEEN["example_endings"]} market endings '
          f'{how}; {SEEN["modules"]} VBA modules in {SEEN["module_parts"]} parts; declared entries {SEEN["declared"]}; staged inputs '
          f'{SEEN["inputs"]}, staged fields {SEEN["fields"]}, table blocks {SEEN["blocks"]} ({SEEN["values"]} values entered, '
          f'{SEEN["market_figures"]} market figures with every one at its last value, {SEEN["blank_cells"]} staged cells blank in '
          f'{SEEN["staged_plans"]} plans).{left} The VBA engine is not run by this gate.')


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
        self.assertEqual([found['counts'][name] for name in ('sheets', 'untouched_sheets', 'formula_cells', 'literal_cells',
                                                             'modules', 'fields', 'view_cells')],
                         [27, 24, 28235, 10803, 31, 414, 414 * 126])
        self.assertEqual(sorted(example['readings']), sorted(gate.READINGS))
        # The record leans on the stage LS record for the engine's figures: that manifest, and the same machine.
        # Scenario 1 is the Example plan of that record, so its market run here is that record's, number for number.
        self.assertEqual((found['ls_manifest_sha256'], found['machine']),
                         (precision_record.digest(ls_record.MANIFEST), ls_record.manifest()['machine']))
        market, first = ls_record.read_market(), example['readings']['1']['market']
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
        cells = gate.Cells('cp4-l2b', 'Tax_Tables', ('A410:B411',), 'added', 4, None, 'b')
        look = gate.Look('cp4-l2a', 'Projection', ('cols',), 'a', 'b')
        staged = gate.StagedInput('cp4-l1b', 'planted', 143, (None, 0, 1), 'staged')
        block = gate.StagedBlock('cp4-l2b', 'planted_block', 'A410:H420', 'B412', (0, 1), 'staged')
        part = gate.ReaderField('cp4-l1b', 'planted_part', ('planted', 'planted_block'))
        whole = gate.Declared(shifts=(shift,), literals=(cells,), looks=(look,), staged_inputs=(staged,), staged_blocks=(block,),
                              reader_fields=(part,))
        self.assertEqual(gate.declared_problems(whole), [])
        for planted, said in (
                (gate.Declared(shifts=(replace(shift, task='cp3-k9'),)), 'not a task of L05'),
                (gate.Declared(shifts=(replace(shift, sheet='Summary'),)), 'may move'),
                (gate.Declared(shifts=(shift, replace(shift, rows=(30, 40)))), 'no other shift moves'),
                (gate.Declared(literals=(replace(cells, sheet='Sumary'),)), 'not a sheet whose literals'),
                (gate.Declared(looks=(replace(look, sheet='Plan Inputs'),)), 'not a sheet whose look'),
                (gate.Declared(looks=(look, look)), 'look Projection is declared 2 times'),
                (gate.Declared(staged_inputs=(replace(staged, state='active'),)), 'placed or staged'),
                (gate.Declared(staged_inputs=(replace(staged, row=63),)), 'on a row after 142'),
                (gate.Declared(staged_inputs=(staged, staged)), 'declared 2 times'),
                # A law table opens for the cells of a block and no others, and a block is new rows of its own.
                (gate.Declared(literals=(cells,)), 'inside the cells of a declared source block'),
                (replace(whole, literals=(replace(cells, cells=('A420:A421',), count=2),)), 'inside the cells of a declared source block'),
                (replace(whole, literals=(replace(cells, kind='changed'),)), 'inside the cells of a declared source block'),
                (replace(whole, staged_blocks=(replace(block, cells='H6:H6', cell='H6'),)), 'below row 407'),
                (replace(whole, staged_blocks=(replace(block, cell='B421'),)), 'holds its number cell'),
                (replace(whole, staged_blocks=(block, replace(block, key='other', cells='A420:H430', cell='B421'))), 'shares no cell'),
                # A part the reader gains is read from something listed and staged.
                (replace(whole, reader_fields=(replace(part, keys=()),)), 'names the staged inputs or blocks'),
                (replace(whole, staged_inputs=()), 'names the staged inputs or blocks'),
                (replace(whole, staged_inputs=(replace(staged, state='placed'),)), 'names the staged inputs or blocks')):
            with self.subTest(said=said):
                self.assertIn(said, ' '.join(gate.declared_problems(planted)))
        # Values that could not show a read input: one value twice, blank and zero only, or one choice.
        for values, enough in (((1, 1), False), ((0, 0.0, 5), False), ((None, 0), False), ((None, 0.0), False), ((0, False), False),
                               ((None, 'Yes'), False), (('Yes', 'No'), True), ((True, False), True), ((None, 5000.0), True)):
            with self.subTest(values=values):
                found_ones = gate.declared_problems(gate.Declared(staged_inputs=(replace(staged, values=values),)))
                self.assertEqual([line.split(': ')[1][:33] for line in found_ones], [] if enough else ['a staged entry is placed or staged'[:33]])

    def test_the_count_of_tests_closes(self) -> None:
        """The record of each task of L05 is what it did to the tests, and the records together give the tests of now."""
        current, records = known_tests(), dispositions.LATER_COUNTS
        self.assertEqual([record.task for record in records[:1 + len(gate.TASKS)]], ['cp4-l0', *gate.TASKS])
        gone = {test for record in records for row in record.retired for test in row.tests}
        self.assertEqual(sorted(gone & current), [])
        for record in records:
            with self.subTest(task=record.task):
                elsewhere = {test for other in records if other is not record for test in other.tests}
                own = {test for test in current | gone if test.split('.')[0] in record.modules} - elsewhere
                self.assertEqual((sorted(set(record.tests) - current - gone), sorted(own & set(record.tests))), ([], []))
                self.assertEqual((record.added, record.gone),
                                 (len(own) + len(record.tests), sum(len(row.tests) for row in record.retired)))
                for row in record.retired:
                    self.assertTrue(row.tests and row.reason.strip())
                    self.assertEqual(sorted(set(row.held_by) - current), [], row.reason)
        self.assertEqual(len(current), dispositions.tests_now())
        # Two records that each add tests carry the count in turn; one that does not fit the chain is refused.
        first = records[0]
        more = tuple(first._replace(task=task, added=added, modules=(f'test_{task}',)) for task, added in (('one', 2), ('two', 3)))
        with patch.object(dispositions, 'LATER_COUNTS', (*records, *more)):
            self.assertEqual(dispositions.tests_now(), len(current) + 5)
        for name, value, said in (('LATER_COUNTS', (*records, first), 'Two count records name'),
                                  ('LATER_COUNTS', (*records, more[0]._replace(modules=first.modules)), 'Two count records name'),
                                  ('LATER_COUNTS', (*records, more[0]._replace(gone=10 ** 6)), 'retires 1000000 tests'),
                                  ('LATER_BEFORE', dispositions.LATER_BEFORE + 1, 'the closeout leaves')):
            with self.subTest(said=said), patch.object(dispositions, name, value), self.assertRaisesRegex(ValueError, said):
                dispositions.tests_now()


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
        """The build holds the 27 sheets in order, and 24 of them each formula and literal of CP3 and its look."""
        self.assertEqual(self.found['order'], self.record['order'])
        for sheet in self.record['order']:
            if sheet not in gate.MOVING:
                with self.subTest(sheet=sheet):
                    self.assertEqual(gate.sheet_findings(self.record, self.found, sheet, self.declared), [])
                    looks = self.record['looks'][sheet], self.found['looks'][sheet]
                    self.assertEqual(gate.look_findings(*looks, sheet, self.declared.looks), [])
                    SEEN.update(untouched=1, formulas=len(self.found['sheets'][sheet]), literals=len(self.found['literals'][sheet]),
                                looks=len(looks[1]))
        self.assertEqual(SEEN['untouched'], 24)

    def test_moving_sheets_differ_only_as_declared(self) -> None:
        """Plan Inputs, Inputs and Engine_State hold the CP3 cells with the declared moves, and each relay is the map's."""
        self.assertEqual(gate.shift_findings(self.record, self.declared.shifts), [])
        for sheet in gate.MOVING:
            with self.subTest(sheet=sheet):
                self.assertEqual(gate.sheet_findings(self.record, self.found, sheet, self.declared), [])
                SEEN.update(moving=1, formulas=len(self.found['sheets'][sheet]), literals=len(self.found['literals'][sheet]))
        relays = self.found['sheets']['Inputs']
        self.assertEqual({source: relays.get(source) for source in input_order.ENTRIES},
                         {source: input_order.relay(source)[1:] for source in input_order.ENTRIES})

    def test_names_and_labels(self) -> None:
        """Each defined name is CP3's or a declared one."""
        self.assertEqual(gate.name_findings(self.record['names'], self.found['names'], self.declared.names), [])
        SEEN.update(names=len(self.found['names']))


class Example(TestCase):
    """N2, N6 and N7 on the example of the authored workbook, through the Python reader and engine."""

    record: gate.Record
    declared: gate.Declared

    @classmethod
    def setUpClass(cls) -> None:
        """Read the record and join the declared lists."""
        cls.record, cls.declared = gate.recorded_example(), gate.declared()

    def test_inputs_read_are_the_record(self) -> None:
        """In each reading: the values on CP3 rows, the one-time expenses, law literals, allocation, risk settings and policy."""
        for name in gate.READINGS:
            with self.subTest(reading=name):
                was = self.record['readings'][name]['inputs']
                self.assertEqual(gate.input_findings(was, gate.stored_inputs(gate.example(name).inputs), self.declared), [])
                SEEN.update(readings=1, input_values=len(was['values']), law_literals=len(was['law']))

    def test_base_view_is_the_record(self) -> None:
        """In each reading every cell of every CP3 field by hex, each field where it was, and a staged field blank."""
        self.assertEqual(gate.field_findings(self.record['fields'], gate.registry(), self.declared.staged_fields), [])
        for name in gate.READINGS:
            with self.subTest(reading=name):
                was = self.record['readings'][name]['view']
                found = gate.stored_view(gate.example(name).view)
                self.assertEqual(gate.view_findings(was, found, self.declared.staged_fields), [])
                SEEN['view_cells'] += sum(map(len, was['values'].values()))

    def test_market_run_is_the_record(self) -> None:
        """In each scenario the 2,000 endings and 33 stress codes: by hex where recorded, elsewhere to the cent."""
        for name in map(str, gate.SCENARIOS):
            with self.subTest(reading=name):
                was = self.record['readings'][name]['market']
                self.assertEqual(gate.figure_findings(was, gate.market_figures(gate.example(name).inputs), by_hex=BY_HEX), [])
                SEEN['example_endings'] += sum(place.endswith('.end') for place in was)

    def test_cp3_digest_survives(self) -> None:
        """The reader's digest of the CP3 parts is the recorded v6 digest, and the build's own moves only if declared."""
        for name in gate.READINGS:
            with self.subTest(reading=name):
                was = self.record['readings'][name]['inputs']
                inputs = gate.example(name).inputs
                self.assertEqual(gate.cp3_digest(gate.authored(), inputs, was), was['digest']['text'])
                self.assertEqual(inputs.digest != was['digest']['text'], self.declared.fingerprint_moved)


class Engines(TestCase):
    """N4 on the VBA engine modules."""

    def test_vba_modules_differ_only_as_declared(self) -> None:
        """Each module is CP3's byte for byte, or declared with exactly the parts that differ."""
        texts = gate.sources()
        self.assertEqual(gate.engine_findings(), [])
        SEEN.update(modules=len(texts), module_parts=sum(len(gate.module_parts(text)) for text in texts.values()))


class Staged(TestCase):
    """N5 over whatever is staged: nothing at L-0, and the count says so."""

    def test_every_staged_value_keeps_every_figure(self) -> None:
        """Each value of each staged input and block keeps the example's figures, and each staged field is blank."""
        problems, seen = gate.staged_findings(gate.declared(), by_hex=BY_HEX)
        SEEN.update({**{name: seen[name] for name in ('inputs', 'fields', 'blocks', 'values', 'market_figures', 'blank_cells')},
                     'staged_plans': seen['plans']})
        print(f'staged inputs {seen["inputs"]}, staged fields {seen["fields"]}, table blocks {seen["blocks"]}')
        self.assertEqual(problems, [])
        self.assertEqual(seen['plans'], 55 if seen['fields'] else 0)


def rewritten_book(part: str, old: str, new: str) -> Path:
    """Copy the authored workbook with one text of one part replaced."""
    folder = TemporaryDirectory(prefix='cp4-control-')
    atexit.register(folder.cleanup)
    book = Path(folder.name) / 'planted.xlsx'
    with ZipFile(gate.authored()) as source, ZipFile(book, 'x') as output:
        for item in source.infolist():
            data = source.read(item).decode()
            if item.filename == part:
                data, count = re.subn(old, new, data, count=1)
                if count != 1:
                    raise ValueError(f'{part} does not hold {old}.')
            output.writestr(item, data)
    return book


def cp3_layout() -> dict[str, str]:
    """The layout map of CP3, read from the recorded relays: each entry cell of Inputs and its cell on Plan Inputs."""
    relays = gate.recorded_build()['sheets']['Inputs'].items()
    return {address: found[1] + found[2] for address, text in relays
            if (found := re.match(r"IF\(ISBLANK\('Plan Inputs'!\$([A-Z]+)\$(\d+)\)", text))}


def planned_rows(place: int) -> dict[int, int]:
    """Where cp4-l1a1 puts each CP3 row of Plan Inputs: 11 new rows, and eight rows that move to another section.

    The rows of each list end their section, in order: a number is the Inputs row of a line that is there, ``None``
    a new one. ``place`` is the place row 124 (the long-term-care share) takes in the survivor section, 7 the last.
    """
    seen = {int(address[1:]): int(cell[1:]) for address, cell in cp3_layout().items()}
    labels = gate.recorded_build()['literals']['Plan Inputs']
    heading = {text.strip('"'): int(address[1:]) for address, text in labels.items() if address[0] == 'A' and int(address[1:]) > 6}
    ends: dict[str, tuple[int | None, ...]] = {
        'Savings and contributions': (None,) * 6, 'Spending and healthcare': (121, None, None, None),
        'Review your plan': (None, None, 138, 140, 122, 139, 141, 123)}
    moved = {seen[row] for rows in ends.values() for row in rows if row} | {seen[124]}
    order: list[int | None] = [row for row in range(7, 129) if row not in moved]
    for following, rows in ends.items():
        at = order.index(heading[following])
        order[at:at] = [seen[row] if row else None for row in rows]
    order.insert(order.index(heading['Survivor and long-term care']) + 1 + place, seen[124])
    return {row: 7 + position for position, row in enumerate(order) if row is not None}


class Controls(TestCase):
    """The gate can fail: each planted move is seen by the check that holds it, and a declared one is accepted."""

    def test_each_planted_move_is_seen(self) -> None:
        """Each way a figure, a cell, a look, a module, a declaration or a staged value can move, planted in a copy."""
        build, example = gate.recorded_build(), gate.recorded_example()
        sheets, literals, first, nothing = build['sheets'], build['literals'], example['readings']['1'], gate.Declared()
        # What this tree has already declared of the reader and the ledger stays declared where the tree is read.
        listed, layout = gate.declared(), cp3_layout()
        clean = {name: gate.example(name) for name in gate.READINGS}
        self.assertEqual((len(layout), layout['D124']), (322, 'D109'))

        def with_cells(part: str, sheet: str, cells: dict[str, str | None]) -> gate.Record:
            """Copy the recorded build with cells of a sheet replaced, or taken out where the text is none."""
            changed = {**build[part][sheet], **cells}
            return {**build, part: {**build[part], sheet: {address: text for address, text in changed.items() if text is not None}}}

        with self.subTest('one double moved in a view, in an input, in a base plan and in an ending'):
            view = first['view']
            name, position = next((name, position) for name, column in view['values'].items()
                                  for position, value in enumerate(column) if baseline.is_hex(value) and float.fromhex(value) > 1)
            column = [nudged(value) if at == position else value for at, value in enumerate(view['values'][name])]
            lines = gate.view_findings(view, {**view, 'values': {**view['values'], name: column}}, ())
            self.assertEqual((len(lines), f'view {name}[{position}]' in lines[0]), (1, True), lines)
            # A logical where a whole number was is another value, though Python calls 1 and True equal.
            name, position = next((name, position) for name, column in view['values'].items()
                                  for position, value in enumerate(column) if type(value) is int and value == 1)
            column = [True if at == position else value for at, value in enumerate(view['values'][name])]
            lines = gate.view_findings(view, {**view, 'values': {**view['values'], name: column}}, ())
            self.assertEqual(lines, [f'view {name}[{position}]: 1 -> True'])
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

        with self.subTest('one reference or literal changed in a recorded sheet'):
            for sheet in ('Summary', 'Engine_State'):
                address, text = next((address, text) for address, text in sheets[sheet].items() if re.search(r'\$B\$\d+', text))
                changed = re.sub(r'\$B\$(\d+)', lambda found: f'$B${int(found[1]) + 1}', text, count=1)
                lines = gate.sheet_findings(build, with_cells('sheets', sheet, {address: changed}), sheet, nothing)
                self.assertEqual(len(lines), 1, lines)
                self.assertRegex(lines[0], f'1 formulas of {sheet} differ from CP3 and no task declares them: [A-Z]+[0-9]+: ')
            names = build['names']
            lines = gate.name_findings(names, {**names, 'Engine_In_Plan': 'Inputs!$B$1:$B$159'}, ())
            self.assertEqual(lines, ['the name Engine_In_Plan differs from CP3 and no task declares it: Inputs!$B$1:$B$141 -> Inputs!$B$1:$B$159'])
            # A state's tax figure, an entry no scenario uses, a label, and rows a source block would add.
            for sheet, address, text in (('Tax_Tables', 'E285', '777'), ('Income_Targeting', 'B21', '12345'), ('Asset_Allocation', 'B44', '0.3'),
                                         ('Plan Inputs', 'A13', '"Claim age"'), ('Inputs', 'J1', '"v2"'), ('Tax_Tables', 'B410', '6000'),
                                         ('Tax_Tables', 'E285', None)):
                lines = gate.sheet_findings(build, with_cells('literals', sheet, {address: text}), sheet, nothing)
                self.assertEqual(len(lines), 1, (sheet, address, lines))
                self.assertIn(f'1 literals of {sheet} differ from CP3 and no task declares them: {address}: ', lines[0])

        with self.subTest('one change to how an untouched sheet looks'):
            part = 'xl/worksheets/sheet{}.xml'.format
            looks = gate.looks_of(gate.authored())
            for sheet, element, planted in (
                    ('Tax_Tables', 'sheetData', (part(7), '(<c r="B6" s=")[0-9]+', r'\g<1>0')),
                    ('Tax_Tables', 'sheetProtection', (part(7), '<sheetProtection[^>]*/>', '')),
                    ('Summary', 'conditionalFormatting', (part(3), '(<cfRule [^>]*><formula>)', r'\g<1>NOT(1=1)*')),
                    ('Summary', 'cols', (part(3), '(min="2" max="2" width=")[0-9]+', r'\g<1>1')),
                    ('Risk_Settings', 'dataValidations', (part(12), '<formula1>', '<formula1>1+')),
                    ('Year_Policy', 'visibility', ('xl/workbook.xml', '<sheet name="Year_Policy"', '<sheet name="Year_Policy" state="hidden"')),
                    ('Summary', 'drawing', ('xl/charts/chart1.xml', 'RMChartPortfolioAge', 'RMChartRiskFloor'))):
                found = gate.looks_of(rewritten_book(*planted))
                seen = {name: gate.look_findings(looks[name], found[name], name, ()) for name in looks}
                self.assertEqual({name: lines for name, lines in seen.items() if lines},
                                 {sheet: [f'{sheet} looks other than at CP3 and no task declares it: {element}']})
                entry = gate.suggested_look('cp4-l2a', sheet, looks[sheet], found[sheet])
                self.assertEqual(gate.look_findings(looks[sheet], found[sheet], sheet, (entry,)), [])
                self.assertEqual(len(gate.look_findings(looks[sheet], looks[sheet], sheet, (entry,))), 1)

        with self.subTest('one undeclared module byte'):
            record, changed = gate.modules_of({'Planted': MODULE}), MODULE.replace('First = LIMIT', 'First = LIMIT + 1')
            self.assertEqual(gate.module_findings(record, {'Planted': MODULE}, ()), [])
            lines = gate.module_findings(record, {'Planted': changed}, ())
            self.assertEqual(lines, ["Planted.bas differs from CP3 and no task declares it: ['First']"])
            entry = gate.Module('cp4-l1a1', 'Planted', ('First',), record['Planted']['sha256'], gate.text_digest(changed))
            self.assertEqual(gate.module_findings(record, {'Planted': changed}, (entry,)), [])
            self.assertEqual(gate.suggested_modules('cp4-l1a1', record, gate.modules_of({'Planted': changed})), [entry])
            self.assertEqual(gate.shown_module(entry, MODULE, changed),
                             ['Planted First:', '  @@ -3 +3 @@', '  -    First = LIMIT', '  +    First = LIMIT + 1'])
            also = changed.replace('LIMIT As Long = 3', 'LIMIT As Long = 4')
            lines = gate.module_findings(record, {'Planted': also}, (replace(entry, after=gate.text_digest(also)),))
            self.assertEqual(len(lines), 1)
            self.assertIn("the parts that differ from CP3 are ['(declarations)', 'First']", lines[0])
            self.assertEqual(len(gate.module_findings(record, {'Planted': MODULE, 'Other': MODULE}, ())), 1)
            parts = dict(gate.module_parts(changed))
            turned = parts['(declarations)'] + parts['Second'] + parts['First'].lstrip('\n') + parts['(end)']
            lines = gate.module_findings(record, {'Planted': turned}, (replace(entry, after=gate.text_digest(turned)),))
            self.assertEqual((len(lines), "'(order)'" in lines[0]), (1, True), lines)

        with self.subTest('one declared move that did not happen'):
            shift = gate.Shift('cp4-l1a1', 'Plan Inputs', ('A', 'G'), (12, 121), 3)
            moved = replace(nothing, shifts=(shift,))
            for sheet in gate.MOVING:
                self.assertNotEqual(gate.sheet_findings(build, build, sheet, moved), [], sheet)
            self.assertEqual(len(gate.shift_findings(build, (replace(shift, rows=(500, 600)),))), 1)
            text = sheets['Inputs']['B70']
            entry = gate.Cells('cp4-l1a2', 'Inputs', ('B70',), 'changed', 1, gate.cells_digest({'B70': text}), gate.cells_digest({'B70': text}))
            lines = gate.sheet_findings(build, build, 'Inputs', replace(nothing, formulas=(entry,)))
            self.assertEqual((len(lines), 'did not change' in lines[0]), (1, True), lines)
            lines = gate.sheet_findings(build, build, 'Inputs', replace(nothing, formulas=(replace(entry, cells=('B143',), kind='added'),)))
            self.assertEqual((len(lines), '0 in this tree' in lines[0]), (1, True), lines)
            elsewhere = replace(entry, sheet='Appendix', cells=('ZZ1',), kind='added')
            lines = gate.sheet_findings(build, build, 'Appendix', replace(nothing, literals=(elsewhere,)))
            self.assertEqual((len(lines), 'declares literals Appendix!ZZ1' in lines[0]), (1, True), lines)
            name = gate.Name('cp4-l1b', 'Engine_In_Plan', build['names']['Engine_In_Plan'], 'Inputs!$B$1:$B$159')
            self.assertEqual(len(gate.name_findings(build['names'], build['names'], (name,))), 1)
            record = gate.modules_of({'Planted': MODULE})
            idle = gate.Module('cp4-l1a1', 'Planted', ('First',), record['Planted']['sha256'], record['Planted']['sha256'])
            self.assertEqual(len(gate.module_findings(record, {'Planted': MODULE}, (idle,))), 1)
            self.assertEqual(len(gate.view_findings(first['view'], first['view'], ('projection.senior_deduction',))), 1)
            self.assertEqual(len(gate.field_findings(example['fields'], example['fields'], ('projection.senior_deduction',))), 1)
            part = gate.ReaderField('cp4-l1b', 'staged', ('planted',))
            self.assertEqual(len(gate.input_findings(first['inputs'], first['inputs'], replace(nothing, reader_fields=(part,)))), 1)
            self.assertEqual(len(gate.input_findings(first['inputs'], first['inputs'], replace(nothing, fingerprint='risk-scenario-v7'))), 1)

        with self.subTest('one declared move that happened is accepted, and refused without its entry'):
            row = int(re.search(r'\$D\$(\d+)', sheets['Inputs']['D53'])[1])  # where Plan Inputs holds the last plan age
            to = row + 200
            shift = gate.Shift('cp4-l1a1', 'Plan Inputs', ('A', 'G'), (row, row), 200)
            planted: dict[str, dict[str, dict[str, str]]] = {'sheets': {}, 'literals': {}}
            for part, sheet in ((part, sheet) for part in planted for sheet in gate.MOVING):
                planted[part][sheet] = {}
                for address, text in gate.found_cells(build, sheet, part).items():
                    text = re.sub(rf"((?:'Plan Inputs'!\$[A-G]\$|Plan Inputs![A-G]|Plan Inputs row )){row}(?!\d)", rf'\g<1>{to}', text)
                    if sheet == 'Plan Inputs' and address in [f'{column}{row}' for column in 'ABCDEFG']:
                        address, text = f'{address[0]}{to}', text.replace(f'D{row}:F{row}', f'D{to}:F{to}')
                    planted[part][sheet][address] = text
            after = {**build, **{part: {**build[part], **cells} for part, cells in planted.items()}}
            self.assertEqual(gate.shift_findings(build, (shift,)), [])
            for sheet in gate.MOVING:
                self.assertEqual(gate.sheet_findings(build, after, sheet, replace(nothing, shifts=(shift,))), [], sheet)
                self.assertNotEqual(gate.sheet_findings(build, after, sheet, nothing), [], sheet)
            # The shift and the cells that --declare prints are accepted, and no fewer.
            self.assertEqual(gate.suggested_shifts('cp4-l1a1', build, after), [shift])
            state = {'B4': sheets['Engine_State']['B4'] + '&""', 'BZ900': 'BY900+$B$1', 'BZ901': 'BY901+$B$1', 'BZ902': 'BY902+$B$2'}
            changed = with_cells('sheets', 'Engine_State', state)
            cells = [gate.found_cells(held, 'Engine_State', 'sheets') for held in (build, changed)]
            entries = gate.suggested_cells('cp4-l1b', 'Engine_State', *cells)
            self.assertEqual([(entry.cells, entry.kind, entry.count) for entry in entries],
                             [(('B4',), 'changed', 1), (('BZ900:BZ902',), 'added', 3)])
            self.assertEqual(gate.shown_cells(entries[1], *cells, literal=False), [
                'Engine_State!BZ900: nothing -> BY900+$B$1', 'Engine_State!BZ902: nothing -> BY902+$B$2',
                '3 cells, 2 relative forms:', '  2 from BZ900: nothing -> R[0]C[-1]+R1C2', '  1 from BZ902: nothing -> R[0]C[-1]+R2C2'])
            text = cells[0]['B4']
            self.assertEqual(gate.shown_cells(entries[0], *cells, literal=False),
                             [f'Engine_State!B4: {text} -> {text}&""', f'  after {text[-30:]!r}: \'\' -> \'&""\''])
            self.assertEqual(gate.suggested_cells('cp4-l1b', 'Engine_State', *cells, entries[:1]), entries[1:])
            self.assertEqual(gate.sheet_findings(build, changed, 'Engine_State', replace(nothing, formulas=tuple(entries))), [])
            self.assertEqual(len(gate.sheet_findings(build, changed, 'Engine_State', replace(nothing, formulas=tuple(entries[:1])))), 1)
            self.assertEqual(gate.sheet_findings(build, changed, 'Summary', replace(nothing, formulas=tuple(entries))), [])

        with self.subTest('the planned layout, for each place row 124 may take'):
            for place in range(8):
                goes = planned_rows(place)
                relays = {source: re.sub(r'(?<=[A-Z]\$)\d+', lambda found: str(goes.get(int(found[0]), int(found[0]))), sheets['Inputs'][source])
                          for source in layout}
                labels = {address if address[0] == 'H' else f'{address[0]}{goes.get(int(address[1:]), int(address[1:]))}': text
                          for address, text in literals['Plan Inputs'].items()}
                after = {**build, 'sheets': {**sheets, 'Inputs': {**sheets['Inputs'], **relays}}, 'literals': {**literals, 'Plan Inputs': labels}}
                shifts = tuple(gate.suggested_shifts('cp4-l1a1', build, after))
                self.assertEqual((gate.declared_problems(replace(nothing, shifts=shifts)), gate.shift_findings(build, shifts)), ([], []), place)
                self.assertEqual({source: text for source, text in gate.expected_cells(build, 'Inputs', shifts, 'sheets').items() if source in relays},
                                 relays, place)
                self.assertEqual(gate.expected_cells(build, 'Plan Inputs', shifts, 'literals'), labels, place)
            self.assertEqual([(shift.rows, shift.by) for shift in shifts], [
                ((21, 29), 6), ((30, 34), 10), ((35, 100), 18), ((101, 101), -65), ((102, 102), 17), ((103, 108), -56),
                ((109, 109), 20), ((110, 118), 10), ((119, 128), 11)])

        with self.subTest('one staged value copied into a live row, and one staged field that holds a value'):
            declared = replace(listed, staged_inputs=(), staged_blocks=())
            live = gate.StagedInput('cp4-l1b', 'planted_benefit', 44, (0.0, 12345.0), 'staged')
            problems, seen = gate.staged_findings(replace(declared, staged_inputs=(live,)), by_hex=BY_HEX, markets=(), views=())
            self.assertEqual((seen['inputs'], seen['values']), (1, 8))
            for name in gate.READINGS:
                for said in ('inputs values.44', 'view '):
                    self.assertTrue(any(f'planted_benefit = 12345.0 in reading {name}: {said}' in line for line in problems), problems)
                self.assertTrue(any(f'reading {name}, every staged entry at its last value' in line for line in problems), problems)
            block = gate.StagedBlock('cp4-l2b', 'planted_block', 'B7:B7', 'B7', (0.12, 0.5), 'staged')
            problems, seen = gate.staged_findings(replace(declared, staged_blocks=(block,)), by_hex=BY_HEX, markets=(), views=())
            self.assertEqual((seen['blocks'], seen['values']), (1, 8))
            self.assertTrue(any('planted_block = 0.5 in reading 3: inputs law.B7' in line for line in problems), problems)
            self.assertFalse(any('planted_block = 0.12' in line and 'law.B7' in line for line in problems), problems)
            field = replace(nothing, staged_fields=('projection.plan_year_number',))
            with patch.dict(input_order.ENTRIES, layout, clear=True):
                problems, seen = gate.staged_findings(field, by_hex=BY_HEX, views=[('planted', clean['1'].view)])
            self.assertEqual((len(problems), seen['plans']), (1, 1))
            self.assertRegex(problems[0], r'^planted: \d+ staged cells hold a value: ')

        with self.subTest('one entry cell that no list names, and a list that names no entry cell'):
            relays, entry = sheets['Inputs'], gate.StagedInput('cp4-l1a1', 'planted', 143, (None, 5000.0), 'placed')
            with patch.dict(input_order.ENTRIES, layout, clear=True):
                self.assertEqual(gate.layout_findings(relays, ()), [])
                self.assertEqual(gate.layout_findings(relays, (entry,)), ['planted: Inputs row 143 has no entry cell in the layout map'])
            with patch.dict(input_order.ENTRIES, {**layout, **{f'{column}143': f'{column}200' for column in 'DEF'}}, clear=True):
                self.assertEqual(gate.layout_findings(relays, (entry,)), [])
                self.assertEqual(gate.staged_findings(nothing, by_hex=BY_HEX, views=())[0],
                                 ['Inputs row 143 has new entry cells in the layout map and no staged input lists it'])
                del input_order.ENTRIES['F143']
                self.assertEqual(gate.layout_findings(relays, (entry,)),
                                 ['planted: Inputs row 143 has entry cells in columns DE, not one for each scenario or a shared one'])
                del input_order.ENTRIES['D124']
                self.assertIn('D124 was an entry cell of the layout map at CP3 and is none now', gate.layout_findings(relays, (entry,)))
            inputs, block = first['inputs'], gate.StagedBlock('cp4-l2b', 'planted_block', 'A410:H420', 'B412', (1.0, 2.0), 'staged')
            for place, blocks, said in (('B412', (block,), 0), ('H6', (block,), 1), ('B412', (), 1), ('B412', (replace(block, state='placed'),), 1)):
                lines = gate.input_findings(inputs, {**inputs, 'law': {**inputs['law'], place: 5}}, replace(nothing, staged_blocks=blocks))
                self.assertEqual(len(lines), said, (place, lines))
            for state, said in (('staged', 0), ('placed', 1)):
                lines = gate.input_findings(inputs, {**inputs, 'values': {**inputs['values'], '143': 5}},
                                            replace(nothing, staged_inputs=(replace(entry, state=state),)))
                self.assertEqual(len(lines), said, lines)

        with self.subTest('one staged value that reaches a figure in one reading only, or is read as another'):
            values = (None, 0.0, 300.0, 5000.0)
            entry = gate.StagedInput('cp4-l1b', 'planted', 143, values, 'staged')

            def found_with(entry: gate.StagedInput, *, leak: tuple[str, Any] = ('', None), dormant: bool = False,
                           blank_is_zero: bool = False, ending: float = 0.0) -> list[str]:
                """Run the staged check over a reader that takes row 143 into the values and the fingerprint, with a fault.

                ``ending`` is added to the first market ending of scenario 2, whose market run is otherwise the record's.
                """
                def reads(_: Path, name: str, placed: dict[tuple[str, str], Any]) -> gate.Reading:
                    """Give the example as it is, with the staged value read beside it."""
                    held, value = clean[name], next(iter(placed.values()))
                    read = 0.0 if dormant and name == '1' or blank_is_zero and value is None else value
                    figures = dict(held.view.values)
                    if (name, value) == leak:
                        figures['Projection', 5, 'D'] = 'moved'
                    return gate.Reading(read_as(held, read), replace(held.view, values=figures))

                def read_as(held: gate.Reading, value: Any) -> Any:
                    """Add the staged row to the CP3 parts of the inputs read, and to their digest."""
                    values = {row: value for row, value in held.inputs.values.items() if str(row) in first['inputs']['values']}
                    law = {place: value for place, value in held.inputs.law.items() if place in first['inputs']['law']}
                    return replace(held.inputs, values={**values, 143: value}, law=law,
                                   digest=gate.text_digest(f'{held.inputs.digest}{value}'))

                market = dict(example['readings']['2']['market'])
                market['fixed:1.end'] = (float.fromhex(market['fixed:1.end']) + ending).hex()
                entries = replace(nothing, staged_inputs=(entry,), staged_fields=listed.staged_fields, reader_fields=listed.reader_fields,
                                  fingerprint='risk-scenario-v7')
                with (patch.dict(input_order.ENTRIES, {**layout, **{f'{column}143': f'{column}200' for column in 'DEF'}}, clear=True),
                      patch.object(gate, 'read_example', reads), patch.object(gate, 'market_figures', lambda _: market)):
                    return gate.staged_findings(entries, by_hex=BY_HEX, markets=('2',), views=())[0]

            self.assertEqual(found_with(entry), [])
            self.assertEqual(found_with(replace(entry, joint_only=True), dormant=True), [])
            for name in gate.READINGS:
                lines = found_with(entry, leak=(name, 300.0))
                self.assertEqual((len(lines), f'planted = 300.0 in reading {name}: view ' in lines[0]), (1, True), lines)
            lines = found_with(entry, ending=1.0)
            self.assertEqual((len(lines), 'reading 2, every staged entry at its last value: fixed:1.end' in lines[0]), (1, True), lines)
            lines = found_with(entry, dormant=True)
            self.assertEqual((len(lines), 'reading 1: two values of a staged entry share' in lines[0]), (1, True), lines)
            lines = found_with(replace(entry, joint_only=True))
            self.assertEqual((len(lines), 'a Single plan reads a joint_only entry' in lines[0]), (1, True), lines)
            lines = found_with(replace(entry, joint_only=True), dormant=True, blank_is_zero=True)
            self.assertEqual(len([line for line in lines if 'two values of a staged entry share' in line]), 3, lines)
            lines = found_with(replace(entry, state='placed'))
            self.assertEqual(len([line for line in lines if 'a placed entry moves the fingerprint or what is read' in line]), 4, lines)
