"""Record what CP3 built, once, and compare a later tree with the record: the CP4 no-movement gate.

Milestone L05 (checkpoint CP4) adds input rows, ledger fields and law source blocks that no rule uses yet.
``test_cp4_gate`` holds what CP3 gave while they are added. The Python engine's CP3 figures are already on
disk as the stage LS record (``golden/python_ls``). This file records what was not, in ``golden/cp4_gate/``:

- ``build.json.gz``: every formula and every literal cell (number, text or logical) of the 27 sheets of the
  build by address, the defined names, how each of the 24 sheets L05 does not move looks (a hash for each
  element of its part), and for each VBA engine module its SHA-256 and that of each of its parts;
- ``example.json.gz``: the build's example as the Python reader and engine give it in four readings, its
  three scenarios and scenario 2 with detailed healthcare entered: the inputs read and the base view by field
  name, and for the three scenarios the market run, numbers as hex floats;
- ``RECORD.json``: the manifest. It names the CP3 commit, its ``tools`` and ``contracts`` trees, the
  machine, the stage LS manifest it leans on, the counts and each file's hash. It is not named
  ``MANIFEST.json``: the movement inventory reads a golden folder with that file as a precision stage.

The workbook is authored from the tree with no spreadsheet program (``authored``): the plan, the authored
sheets, the package and the engine draft, which hold the formulas of the build cell for cell. The draft
carries no commit, host or time: the build stamp, ``Engine_State!B12``, is written after it and is empty here.

Not held, by name: how ``Plan Inputs``, ``Inputs`` and ``Engine_State`` look (their formats, validations,
conditional formats, protection, widths and links), the workbook-wide settings (calculation mode, opening
view, theme), saved formula results, and the VBA engine's figures, since nothing here runs it.

Who may write the record: the rule of ``ls_record``. ``--write`` refuses unless the ``tools`` and
``contracts`` folders of this checkout's ``HEAD`` and of ``CP3_COMMIT`` are the named trees, the working
tree is clean, the folder is absent or empty, and this machine is the one the market was recorded on.

What a later task may change is what it declares, and nothing else. The declared lists are
``cp4_declared_inputs`` and ``cp4_declared_fields``, in the classes below. The comparers here take the
record, what this tree gives and the declared lists, and return each difference that is not declared and
each declaration that did not happen, as text. ``--declare TASK`` prints the entries for the differences
no entry covers yet, each under the texts of before and after, ready to paste after they are read.

    PYTHONPATH=tools:tests python tests/cp4_gate.py --write
    PYTHONPATH=tools:tests python tests/cp4_gate.py --declare cp4-l1a1
"""

from __future__ import annotations

import atexit
import difflib
import gzip
import json
import posixpath
import re
import subprocess
import sys
from argparse import ArgumentParser
from collections import Counter
from collections.abc import Callable, Iterable, Iterator, Mapping, Sequence
from dataclasses import dataclass, fields, is_dataclass, replace
from functools import cache, partial
from hashlib import sha256
from pathlib import Path, PurePosixPath
from tempfile import TemporaryDirectory
from typing import Any

from lxml import etree
from openpyxl import load_workbook
from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string, get_column_letter, range_boundaries

import candidate_layout
import engine_candidate
import filing_profile
import formula_split
import input_order
import ledger_fields
import ls_record
import market_record
import older_layout_baseline as older
import precision_moves as moves
import precision_record
import python_baseline as baseline
import python_baseline_model
import saved_ledger
import state_catalog
from risk_engine import annual, ledger_view
from risk_engine import scenario as reader
from risk_engine.facts import assumptions, plan_facts
from risk_engine.market import PathSpec, path_model, path_specs, plan_ages, run_path
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.plan_inputs import PlanInputs, load_plan_inputs
from test_python_baseline import differences
from vba_modules import ENGINE
from workbook_formulas import FormulaView, R, X, split_reference

ROOT = Path(__file__).resolve().parents[1]
GOLDEN = Path(__file__).resolve().parent / 'golden' / 'cp4_gate'
RECORD = GOLDEN / 'RECORD.json'
BUILD = GOLDEN / 'build.json.gz'
EXAMPLE = GOLDEN / 'example.json.gz'
SCHEMA = 2
STAGE = 'CP3'
# The commit that closed the cutover (the merge of task cp3-k9), and the trees the record is of.
CP3_COMMIT = '66b8a596a65f281ca1492d7a81d96927adac175e'
TOOLS_TREE = '78e4e87ee2cc9a43d3126d1984ef6f23b2f7ae6f'
CONTRACTS_TREE = '6f254518e1e18c68ba96592c03213586c99975c4'
# The three sheets whose formulas L05 changes. Every other sheet keeps each formula at its address.
MOVING = ('Plan Inputs', 'Inputs', 'Engine_State')
LAW = 'Tax_Tables'
# The tasks that may declare a move, and the digest schema of a CP3 build.
TASKS = ('cp4-l1a1', 'cp4-l1a2', 'cp4-l1b', 'cp4-l2a', 'cp4-l2b')
CP3_FINGERPRINT = 'risk-scenario-v6'
FINGERPRINTS = (CP3_FINGERPRINT, 'risk-scenario-v7', 'risk-scenario-v8')
SCENARIOS = (1, 2, 3)
# Fictional entries of a couple on detailed healthcare, by Inputs row: cover before and on Medicare, costs an HSA
# can and cannot pay, an HSA, a first death at 84 and four years of care from 80. The example has none of these.
HEALTHCARE = {31: 40000, 34: 4000, 54: 84, 58: 80, 59: 60000, 60: 4, 101: 1, 102: 1, 103: 1, 106: 8000, 107: 7000, 108: 2500,
              109: 2400, 110: 1200, 111: 1100, 112: 900, 113: 800, 114: 400, 115: 300, 116: 1, 117: 1, 118: 15000,
              119: 8000, 120: 7000, 124: 0.5}
# The readings of the example, each a scenario and the entries laid over it. Scenario 1 is a Single plan.
READINGS: dict[str, tuple[int, Mapping[int, Any]]] = {**{str(scenario): (scenario, {}) for scenario in SCENARIOS},
                                                      '2 on detailed healthcare': (2, HEALTHCARE)}
# The readings whose market run is repeated with every staged entry at its last value: a Single and a Joint plan.
STAGED_MARKETS = ('1', '2')
# The parts of what the reader gives at CP3.
READER_FIELDS = ('values', 'one_offs', 'allocation', 'law', 'risk', 'state_policy', 'conventions', 'digest')
LAST_INPUT_ROW = 142
FILING_ROW = filing_profile.PROFILE_ROW
KINDS = {'added': (False, True), 'removed': (True, False), 'changed': (True, True)}
STATES = ('placed', 'staged')
CENT = 0.005
# What the LS record holds of the market as digests, which are compared only on the machine that recorded them.
ELSEWHERE = ('the return and inflation tapes', 'the digests of the 2,000 endings', 'the amounts and path digests of the 312 price paths')
SHOWN = 5
OPTION = '--test-ordered-state-catalog-runtime'
Record = dict[str, Any]
Sheets = Mapping[str, Mapping[str, str]]


@dataclass(frozen=True)
class Shift:
    """A block of one sheet's cells that moves by whole rows. A reference to one of its cells follows it.

    ``columns`` is the first and last column letter and ``rows`` the first and last CP3 row, both inclusive.
    The three moving sheets are compared after every shift is applied to the CP3 record: to where a cell is,
    to each reference to it, and to a mention of it in a text (``Plan Inputs!D12``, ``Plan Inputs row 12``).
    """

    task: str
    sheet: str
    columns: tuple[str, str]
    rows: tuple[int, int]
    by: int


@dataclass(frozen=True)
class Cells:
    """Formula or literal cells of one sheet that are new, gone or other than CP3's once the shifts are applied.

    ``cells`` holds addresses and ranges on this tree (``'D143:F159'``), every one of them such a cell.
    ``kind`` is ``added``, ``removed`` or ``changed``. ``before`` is the digest of the CP3 texts with the
    shifts applied and ``after`` that of this tree's (``cells_digest``); an added cell has no ``before`` and
    a removed one no ``after``.
    """

    task: str
    sheet: str
    cells: tuple[str, ...]
    kind: str
    count: int
    before: str | None
    after: str | None


@dataclass(frozen=True)
class Look:
    """How one of the 24 sheets looks, where it differs from CP3: the elements of its part that do.

    ``parts`` names them as the file does: ``cols``, ``sheetData`` (row heights and each cell's format),
    ``dataValidations``, ``drawing`` (with its charts) and the like, and ``visibility``. ``before`` and
    ``after`` are the digests of their hashes at CP3 and now.
    """

    task: str
    sheet: str
    parts: tuple[str, ...]
    before: str
    after: str


@dataclass(frozen=True)
class Name:
    """A defined name with another text than at CP3. A new name has no ``before``, a removed one no ``after``.

    A name of one sheet is written ``Sheet!Name``.
    """

    task: str
    name: str
    before: str | None
    after: str | None


@dataclass(frozen=True)
class Module:
    """A VBA engine module that differs from CP3, and the parts of it that do.

    ``parts`` names each part that differs, is new or is gone: a procedure by its name (a property as
    ``Get Name``), ``(declarations)`` for the text above the first procedure, ``(end)`` for the text below
    the last, and ``(order)`` where the parts it keeps stand in another order. ``before`` and ``after`` are
    the SHA-256 of the file at CP3 and now.
    """

    task: str
    name: str
    parts: tuple[str, ...]
    before: str | None
    after: str | None


@dataclass(frozen=True)
class StagedInput:
    """A staged input: its key, its ``Inputs`` row, and one value of each class it accepts.

    ``values`` lists the blank (``None``) where the input may be blank, zero, the default and the largest
    valid value, each once: ``0`` and ``0.0`` are one value. One of them is neither blank nor zero; of texts
    or logicals, two are not blank. ``state`` is ``placed`` while no reader reads the row, so no value of it
    changes what is read or the fingerprint, and ``staged`` once both engines read it, so every value changes
    the fingerprint and what the reader gives for it, and no figure. ``joint_only`` marks a row a Single plan
    holds at its dormant value: there every value gives one fingerprint.
    """

    task: str
    key: str
    row: int
    values: tuple[Any, ...]
    state: str
    joint_only: bool = False


@dataclass(frozen=True)
class StagedBlock:
    """A staged law source block of ``Tax_Tables``: its id, its cells, one of its number cells and values for it.

    ``cells`` is the block's whole range, titles and notes included (``'A410:H431'``), below the last CP3 row.
    A new literal of ``Tax_Tables`` must lie in the range of a block. ``values`` follows ``StagedInput``.
    """

    task: str
    key: str
    cells: str
    cell: str
    values: tuple[Any, ...]
    state: str


@dataclass(frozen=True)
class ReaderField:
    """A part the reader's ``PlanInputs`` gains, and the keys of the staged inputs or blocks it is read from."""

    task: str
    name: str
    keys: tuple[str, ...]


@dataclass(frozen=True)
class Declared:
    """Everything the two declared lists hold, joined."""

    shifts: tuple[Shift, ...] = ()
    formulas: tuple[Cells, ...] = ()
    literals: tuple[Cells, ...] = ()
    looks: tuple[Look, ...] = ()
    names: tuple[Name, ...] = ()
    modules: tuple[Module, ...] = ()
    staged_inputs: tuple[StagedInput, ...] = ()
    staged_fields: tuple[str, ...] = ()
    staged_blocks: tuple[StagedBlock, ...] = ()
    reader_fields: tuple[ReaderField, ...] = ()
    fingerprint: str = CP3_FINGERPRINT

    @property
    def fingerprint_moved(self) -> bool:
        """Whether a task has declared a new digest schema for a new build."""
        return self.fingerprint != CP3_FINGERPRINT


# The names each declared list defines, and no other name in capitals.
INPUT_LISTS = ('SHIFTS', 'FORMULAS', 'LITERALS', 'LOOKS', 'NAMES', 'MODULES', 'STAGED_INPUTS', 'READER_FIELDS', 'FINGERPRINT')
FIELD_LISTS = ('SHIFTS', 'FORMULAS', 'LITERALS', 'LOOKS', 'NAMES', 'MODULES', 'STAGED_FIELDS', 'STAGED_BLOCKS', 'READER_FIELDS')


def declared() -> Declared:
    """Join the two declared lists, and refuse a list with a missing or an unknown name."""
    import cp4_declared_fields as later
    import cp4_declared_inputs as first

    for module, names in ((first, INPUT_LISTS), (later, FIELD_LISTS)):
        held = sorted(name for name in vars(module) if name.isupper())
        if held != sorted(names):
            raise ValueError(f'{module.__name__} holds {held}; the gate reads exactly {sorted(names)}.')
    return Declared(first.SHIFTS + later.SHIFTS, first.FORMULAS + later.FORMULAS, first.LITERALS + later.LITERALS,
                    first.LOOKS + later.LOOKS, first.NAMES + later.NAMES, first.MODULES + later.MODULES, first.STAGED_INPUTS,
                    later.STAGED_FIELDS, later.STAGED_BLOCKS, first.READER_FIELDS + later.READER_FIELDS, first.FINGERPRINT)


def split_address(address: str) -> tuple[int, int]:
    """Read an address as its column number and row."""
    column, row = coordinate_from_string(address.replace('$', ''))
    return column_index_from_string(column), row


def addresses(cells: Iterable[str]) -> list[str]:
    """List every address of some addresses and ranges, in the order given."""
    found: list[str] = []
    for text in cells:
        first_column, first_row, last_column, last_row = range_boundaries(text)
        found += [f'{get_column_letter(column)}{row}' for row in range(first_row, last_row + 1)
                  for column in range(first_column, last_column + 1)]
    return found


def tells_values_apart(values: Sequence[Any]) -> bool:
    """Whether a staged entry's values can show that it is read: all different, and one of them a real value.

    Values are compared as Python compares them, so ``0``, ``0.0`` and ``False`` are one. A real value is
    neither blank nor zero; of texts and logicals there must be two that are not blank.
    """
    entered = [value for value in values if value not in (None, '')]
    choices = any(isinstance(value, (str, bool)) for value in entered)
    return len(set(values)) == len(values) and (len(entered) > 1 if choices else any(entered))


def block_problems(blocks: Sequence[StagedBlock]) -> list[str]:
    """Name each source block whose range is not its own: over CP3 rows, over another block or without its number cell."""
    record = recorded_build()
    last = max(split_address(address)[1] for part in ('sheets', 'literals') for address in record[part][LAW])
    problems: list[str] = []
    for block in blocks:
        own = set(addresses((block.cells,)))
        if min(split_address(address)[1] for address in own) <= last or block.cell not in own or any(
                own & set(addresses((other.cells,))) for other in blocks if other is not block):
            problems.append(f'{block}: a block holds its number cell, is below row {last} of {LAW} and shares no cell with another')
    return problems


def declared_problems(found: Declared) -> list[str]:
    """Name each entry of the declared lists that is not a thing a task of L05 may declare."""
    problems = [f'the fingerprint {found.fingerprint} is not one of {FINGERPRINTS}'] * (found.fingerprint not in FINGERPRINTS)
    entries = (*found.shifts, *found.formulas, *found.literals, *found.looks, *found.names, *found.modules, *found.staged_inputs,
               *found.staged_blocks, *found.reader_fields)
    problems += [f'{entry}: {entry.task} is not a task of L05 that may declare a move' for entry in entries
                 if entry.task not in TASKS]
    problems += [f'{entry}: only {", ".join(MOVING)} may move' for entry in (*found.shifts, *found.formulas)
                 if entry.sheet not in MOVING]
    problems += [f'{entry}: {entry.sheet} is not a sheet whose {what} the record holds' for what, listed, sheets in (
        ('literals', found.literals, recorded_build()['literals']), ('look', found.looks, recorded_build()['looks']))
        for entry in listed if entry.sheet not in sheets]
    sourced = {address for block in found.staged_blocks for address in addresses((block.cells,))}
    problems += [f'{entry}: a literal of {LAW} may only be added, inside the cells of a declared source block'
                 for entry in found.literals if entry.sheet == LAW
                 and (entry.kind != 'added' or not sourced.issuperset(addresses(entry.cells)))]
    for shift in found.shifts:
        crossing = [other for other in found.shifts if other is not shift and other.sheet == shift.sheet
                    and other.rows[0] <= shift.rows[1] and shift.rows[0] <= other.rows[1]
                    and column_index_from_string(other.columns[0]) <= column_index_from_string(shift.columns[1])
                    and column_index_from_string(shift.columns[0]) <= column_index_from_string(other.columns[1])]
        if crossing or shift.by == 0 or shift.rows[0] > shift.rows[1]:
            problems.append(f'{shift}: a shift moves a block of rows that no other shift moves, by a number of rows')
    for staged in (*found.staged_inputs, *found.staged_blocks):
        if staged.state not in STATES or not tells_values_apart(staged.values):
            problems.append(f'{staged}: a staged entry is {" or ".join(STATES)} and lists different values, one of them neither '
                            'blank nor zero (of texts or logicals, two that are not blank)')
    problems += [f'{entry}: a staged input is on a row after {LAST_INPUT_ROW}' for entry in found.staged_inputs
                 if entry.row <= LAST_INPUT_ROW]
    problems += block_problems(found.staged_blocks)
    read = {entry.key for entry in (*found.staged_inputs, *found.staged_blocks) if entry.state == 'staged'}
    problems += [f'{field}: a part the reader gains names the staged inputs or blocks it is read from, each listed and in '
                 'the state staged' for field in found.reader_fields if not field.keys or not read.issuperset(field.keys)]
    keys = Counter([*(f'input {entry.key}' for entry in found.staged_inputs), *(f'row {entry.row}' for entry in found.staged_inputs),
                    *(f'block {entry.key}' for entry in found.staged_blocks), *(f'field {name}' for name in found.staged_fields),
                    *(f'reader field {field.name}' for field in found.reader_fields), *(f'name {entry.name}' for entry in found.names),
                    *(f'module {entry.name}' for entry in found.modules), *(f'look {entry.sheet}' for entry in found.looks)])
    problems += [f'{key} is declared {count} times' for key, count in sorted(keys.items()) if count > 1]
    return problems


def stored(value: Any) -> Any:
    """Write a value read or computed in the form the record keeps: a float as hex, a text marked as text."""
    if value is None or isinstance(value, bool) or type(value) is int:
        return value
    if isinstance(value, float):
        return value.hex()
    if isinstance(value, str):
        return {'text': value}
    if is_dataclass(value) and not isinstance(value, type):
        return {field.name: stored(getattr(value, field.name)) for field in fields(value)}
    if isinstance(value, Mapping):
        return {str(key): stored(item) for key, item in value.items()}
    if isinstance(value, (tuple, list)):
        return [stored(item) for item in value]
    raise TypeError(f'The record cannot keep a {type(value).__name__}.')


def packed(contents: Any) -> bytes:
    """Write the record's contents as the bytes it stores."""
    return json.dumps(contents, sort_keys=True, separators=(',', ':'), allow_nan=False).encode()


def text_digest(text: str) -> str:
    """Hash a text."""
    return sha256(text.encode()).hexdigest()


def cells_digest(texts: Mapping[str, str]) -> str:
    """Hash cells: each address and its text on a line, in the order of the addresses as text."""
    return text_digest(''.join(f'{address}\t{texts[address]}\n' for address in sorted(texts)))


def read_gz(path: Path) -> Any:
    """Read one stored file of the record."""
    with gzip.open(path, 'rt', encoding='utf-8') as stream:
        return json.load(stream)


def manifest() -> Record:
    """Read the manifest."""
    found: Record = json.loads(RECORD.read_text(encoding='utf-8'))
    return found


@cache
def recorded_build() -> Record:
    """Read the recorded build and engine modules. Callers never change it."""
    found: Record = read_gz(BUILD)
    return found


@cache
def recorded_example() -> Record:
    """Read the recorded example. Callers never change it."""
    found: Record = read_gz(EXAMPLE)
    return found


@cache
def authored() -> Path:
    """Author the engine draft of this tree once, with no spreadsheet program, and return it.

    The route is the build's own up to the point where it prices the example and asks Calc for the saved
    report values: the plan, the authored sheets, the package, then the engine draft. The draft holds every
    formula, name and entered value of the build.
    """
    folder = TemporaryDirectory(prefix='cp4-gate-')
    atexit.register(folder.cleanup)
    work, template = Path(folder.name), ROOT / 'workbook' / 'build-template.xlsx'
    for tool, *arguments in (('model_plan.py', OPTION, template, work / 'plan.json'),
                             ('author_model.py', work / 'plan.json', work / 'authored.xlsx'),
                             ('package_model.py', template, work / 'plan.json', work / 'authored.xlsx', work / 'draft.xlsx')):
        done = subprocess.run([sys.executable, ROOT / 'tools' / tool, *arguments], capture_output=True, text=True, check=False)
        if done.returncode:
            raise ValueError(f'{tool} could not author the workbook:\n{done.stderr[-2000:]}')
    engine_candidate.build(work / 'draft.xlsx', work / 'engine.xlsx', distinguish_unrun=True)
    return work / 'engine.xlsx'


def looks_of(book: Path) -> dict[str, dict[str, str]]:
    """Hash how each sheet but the moving ones looks, by element of its part, with its cells' contents left out.

    A cell's format, a conditional format and a drawing are numbers that point into other parts, and a new
    style of another sheet can renumber them. So each is replaced by the hash of what it points to.
    """
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True)
    with FormulaView(book) as view:
        archive, held = view.archive, set(view.archive.namelist())

        def text(node: Any) -> str:
            """Write an element in the one canonical form."""
            return etree.tostring(node, method='c14n', exclusive=True, with_tail=False).decode()

        def linked(part: str) -> Any:
            """Read a part with the id of each part it links to replaced by that part's hash."""
            root, path = etree.fromstring(archive.read(part), parser), PurePosixPath(part)
            relations = f'{path.parent}/_rels/{path.name}.rels'
            targets = {node.get('Id'): node.get('Target') if node.get('TargetMode') == 'External'
                       else text_digest(text(linked(posixpath.normpath(f'{path.parent}/{node.get("Target")}'))))
                       for node in (etree.fromstring(archive.read(relations), parser) if relations in held else ())}
            for node in root.iter(etree.Element):
                for name in [name for name in node.attrib if name.startswith(R)]:
                    node.set(name, targets[node.get(name)])
            return root

        styles = etree.fromstring(archive.read('xl/styles.xml'), parser)
        listed = {kind: [text(node) for node in styles.find(X + kind)] for kind in ('fonts', 'fills', 'borders', 'cellStyleXfs', 'dxfs')}
        codes = {node.get('numFmtId'): node.get('formatCode') for node in styles.find(X + 'numFmts')}
        formats: list[str] = []
        for node in styles.find(X + 'cellXfs'):
            for name, kind in (('fontId', 'fonts'), ('fillId', 'fills'), ('borderId', 'borders'), ('xfId', 'cellStyleXfs')):
                node.set(name, listed[kind][int(node.get(name, 0))])
            node.set('numFmtId', codes.get(node.get('numFmtId'), node.get('numFmtId')))
            formats.append(text_digest(text(node)))
        shown = {node.get('name'): node.get('state', 'visible')
                 for node in etree.fromstring(archive.read('xl/workbook.xml'), parser).find(X + 'sheets')}
        looks: dict[str, dict[str, str]] = {}
        for sheet, part in view.parts.items():
            if sheet in MOVING:
                continue
            root = linked(part)
            for tag, name in (('c', 's'), ('row', 's'), ('col', 'style')):
                for node in root.iter(X + tag):
                    node.set(name, formats[int(node.get(name, 0))])
            for node in root.iter(X + 'cfRule'):
                if node.get('dxfId'):
                    node.set('dxfId', listed['dxfs'][int(node.get('dxfId'))])
            for node in root.iter(X + 'c'):
                del node[:]
                node.attrib.pop('t', None)
            elements: dict[str, str] = {}
            for node in root:
                name = etree.QName(node).localname
                elements[name] = elements.get(name, '') + text(node)
            looks[sheet] = {'visibility': shown[sheet], **{name: text_digest(element) for name, element in elements.items()}}
    return looks


def build_of(book: Path) -> Record:
    """Read what the gate holds of a workbook: its formulas, literals and defined names, and how its sheets look."""
    with FormulaView(book) as view:
        cells = {sheet: view.sheet(sheet) for sheet in view.sheetnames}
        names = {**view.names, **{f'{sheet}!{name}': text for (sheet, name), text in view.local_names.items()}}
    return {'order': list(cells), 'names': names, 'looks': looks_of(book),
            'sheets': {sheet: {address: cell.formula for address, cell in own.items() if cell.formula is not None}
                       for sheet, own in cells.items()},
            'literals': {sheet: {address: json.dumps(cell.value, ensure_ascii=False) for address, cell in own.items()
                                 if cell.formula is None and cell.value not in (None, '')} for sheet, own in cells.items()}}


@cache
def found_build() -> Record:
    """Read the build this tree authors. Callers never change it."""
    return build_of(authored())


def whole_formulas(sheets: Sheets, sheet: str) -> dict[str, str]:
    """A sheet's formulas as their generators wrote them: each helper cell's text put back, the helpers left out.

    A long formula is cut into helper cells by its length, so a row that moves can change which cells are
    helpers while every formula says what it said. A helper cell that no formula reads is refused.
    """
    cells = sheets[sheet]
    helpers: set[str] = set()
    if sheet in formula_split.HELPER_CELLS:
        column, first = split_address(formula_split.HELPER_CELLS[sheet])
        helpers = {address for address in cells
                   if split_address(address)[0] == column and split_address(address)[1] >= first}

    def held(reference: str) -> bool:
        """Say whether a reference names a cell that holds a formula."""
        owner, address = split_reference(reference, sheet)
        return address.replace('$', '') in sheets.get(owner, {})

    found = {address: formula_split.whole(text, sheet, lambda cell: cells.get(cell.replace('$', '')), is_formula=held)
             for address, text in cells.items() if address not in helpers}
    read = ''.join(cells.values())
    stray = sorted(address for address in helpers if '${}${}'.format(*coordinate_from_string(address)) not in read)
    if stray:
        raise ValueError(f'{sheet} holds helper cells that no formula reads: {stray[:SHOWN]}')
    return found


def _delta(shifts: Sequence[Shift], sheet: str, column: int | None, row: int) -> int:
    """The rows a cell moves by. With no column, the rows a whole row moves by when every shift of it agrees."""
    found = {shift.by for shift in shifts if shift.sheet == sheet and shift.rows[0] <= row <= shift.rows[1]
             and (column is None or column_index_from_string(shift.columns[0]) <= column <= column_index_from_string(shift.columns[1]))}
    return found.pop() if len(found) == 1 else 0


_REFERENCE = re.compile(r"((?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?")
_CORNER = re.compile(r'(\$?)([A-Z]{1,3})(\$?)(\d+)')


def rewritten(text: str, sheet: str, corner: Callable[[str, re.Match[str]], str], phrase: Callable[[str], str]) -> str:
    """Rewrite a formula of a sheet: each end of each reference by ``corner``, given its sheet, and each text by ``phrase``."""
    tokens = Tokenizer('=' + text)
    if tokens.render() != '=' + text:
        raise ValueError(f'A formula of {sheet} cannot be read back as it is written: {text[:80]}')
    parts: list[str] = []
    for token in tokens.items:
        value = token.value
        if token.type == Token.OPERAND and token.subtype == Token.RANGE and (found := _REFERENCE.fullmatch(value)):
            owner = split_reference(value, sheet)[0]
            ends = [_CORNER.fullmatch(end) for end in found.groups()[1:] if end]
            value = (found[1] or '') + ':'.join(corner(owner, end) for end in ends if end)
        elif token.type == Token.OPERAND and token.subtype == Token.TEXT:
            value = phrase(value)
        parts.append(value)
    return ''.join(parts)


def moved_mentions(text: str, shifts: Sequence[Shift]) -> str:
    """Move each cell or row of a moving sheet that a text names."""
    names = sorted({shift.sheet for shift in shifts}, key=len, reverse=True)
    if not any(name in text for name in names):
        return text

    def moved(found: re.Match[str]) -> str:
        """Move one of them."""
        row = int(found[3])
        by = _delta(shifts, found[1], column_index_from_string(found[2]) if found[2] else None, row)
        return found[0][:found.start(3) - found.start(0)] + str(row + by)

    return re.sub(r"(?<![A-Za-z0-9_'])(" + '|'.join(map(re.escape, names)) + r')(?:!([A-Z]{1,3})| row )(\d+)(?!\d)', moved, text)


def moved_text(text: str, sheet: str, shifts: Sequence[Shift]) -> str:
    """Rewrite a formula of a sheet for the shifts: each reference to a moved cell, and each mention in a message."""
    def corner(owner: str, end: re.Match[str]) -> str:
        """Move one end of a reference."""
        row = int(end[4])
        return f'{end[1]}{end[2]}{end[3]}{row + _delta(shifts, owner, column_index_from_string(end[2]), row)}'

    return rewritten(text, sheet, corner, lambda value: moved_mentions(value, shifts)) if shifts else text


def relative_text(text: str, sheet: str, address: str, *, anchored: bool) -> str:
    """Write a formula's references by their distance from its cell, so that a filled range reads as one text.

    A row or column held by ``$`` stays as it is if ``anchored``, and is written as a distance if not.
    """
    column, row = split_address(address)

    def corner(_: str, end: re.Match[str]) -> str:
        """Write one end of a reference as R1C1 text."""
        across, down = column_index_from_string(end[2]), int(end[4])
        return (f'R{down}' if end[3] and anchored else f'R[{down - row}]') + (f'C{across}' if end[1] and anchored else f'C[{across - column}]')

    return rewritten(text, sheet, corner, str)


def expected_cells(record: Mapping[str, Any], sheet: str, shifts: Sequence[Shift], part: str) -> dict[str, str]:
    """The formulas (``part`` is ``sheets``) or literals the record gives a sheet once the shifts are applied.

    They are keyed by the address of now. Two cells that the shifts put on one address are refused.
    """
    cells = record[part][sheet]
    if part == 'sheets' and sheet in MOVING:
        cells = whole_formulas(record['sheets'], sheet)
    if sheet not in MOVING or not shifts:
        return dict(cells)
    found: dict[str, str] = {}
    for address, text in cells.items():
        column, row = split_address(address)
        target = f'{get_column_letter(column)}{row + _delta(shifts, sheet, column, row)}'
        if target in found:
            raise ValueError(f'The shifts put two cells of {sheet} on {target}.')
        found[target] = moved_text(text, sheet, shifts) if part == 'sheets' else moved_mentions(text, shifts)
    return found


def found_cells(found: Mapping[str, Any], sheet: str, part: str) -> dict[str, str]:
    """This tree's formulas or literals of a sheet, in the form ``expected_cells`` gives the record's."""
    return expected_cells(found, sheet, (), part)


def _short(text: str | None) -> str:
    """Show a text, or the start and length of a long one."""
    return 'nothing' if text is None else text if len(text) <= 120 else f'{text[:110]}... ({len(text)} characters)'


def entry_problem(what: str, entry: Cells, expected: Mapping[str, str], found: Mapping[str, str]) -> str | None:
    """Say how a declared entry is not what happened to its cells, or return nothing."""
    own = addresses(entry.cells)
    label = f'{entry.task} declares {what}s {entry.sheet}!{",".join(entry.cells)} {entry.kind}'
    before = {address: expected[address] for address in own if address in expected}
    after = {address: found[address] for address in own if address in found}
    if entry.kind not in KINDS or len(own) != entry.count or len(set(own)) != len(own):
        return f'{label}: an entry is added, removed or changed, counts its cells and names each cell once'
    if (len(before), len(after)) != tuple(len(own) * held for held in KINDS[entry.kind]):
        return f'{label}: {len(before)} of its {len(own)} cells are in the CP3 record and {len(after)} in this tree'
    if same := [address for address in own if entry.kind == 'changed' and before[address] == after[address]]:
        return f'{label}: {len(same)} of them did not change: {same[:SHOWN]}'
    digests = cells_digest(before) if before else None, cells_digest(after) if after else None
    return None if digests == (entry.before, entry.after) else (
        f'{label}: its texts are not the declared ones (before {digests[0]}, after {digests[1]})')


def cell_findings(what: str, sheet: str, expected: Mapping[str, str], found: Mapping[str, str],
                  entries: Sequence[Cells]) -> list[str]:
    """Name each cell that differs with no declaration, and each declaration that is not what happened."""
    problems = [problem for entry in entries if (problem := entry_problem(what, entry, expected, found))]
    covered = Counter(address for entry in entries for address in addresses(entry.cells))
    if twice := [address for address, count in covered.items() if count > 1]:
        problems.append(f'{len(twice)} {what}s of {sheet} are declared more than once: {twice[:SHOWN]}')
    loose = sorted((address for address in expected.keys() | found.keys()
                    if expected.get(address) != found.get(address) and address not in covered), key=split_address)
    if loose:
        problems.append(f'{len(loose)} {what}s of {sheet} differ from CP3 and no task declares them: ' + '; '.join(
            f'{address}: {_short(expected.get(address))} -> {_short(found.get(address))}' for address in loose[:SHOWN]))
    return problems


def suggested_cells(task: str, sheet: str, expected: Mapping[str, str], found: Mapping[str, str],
                    held: Sequence[Cells] = ()) -> list[Cells]:
    """The entries for every difference of a sheet that no true entry of ``held`` covers, a run of rows of a column each."""
    covered = {address for entry in held if entry_problem('cell', entry, expected, found) is None for address in addresses(entry.cells)}
    runs: list[tuple[str, int, list[int]]] = []
    for address in sorted((expected.keys() | found.keys()) - covered, key=split_address):
        if expected.get(address) == found.get(address):
            continue
        kind = 'added' if address not in expected else 'removed' if address not in found else 'changed'
        column, row = split_address(address)
        if runs and runs[-1][:2] == (kind, column) and runs[-1][2][-1] == row - 1:
            runs[-1][2].append(row)
        else:
            runs.append((kind, column, [row]))
    entries: list[Cells] = []
    for kind, column, rows in runs:
        own = [f'{get_column_letter(column)}{row}' for row in rows]
        before = {address: expected[address] for address in own if address in expected}
        after = {address: found[address] for address in own if address in found}
        entries.append(Cells(task, sheet, (own[0] if len(own) == 1 else f'{own[0]}:{own[-1]}',), kind, len(own),
                             cells_digest(before) if before else None, cells_digest(after) if after else None))
    return entries


def changed_places(was: str, now: str) -> list[str]:
    """Each place where two long texts differ, word by word, after the 30 characters that lead to it."""
    old, new = (re.findall(r'\w+|\W', text) for text in (was, now))
    return [f'  after {"".join(old[:start])[-30:]!r}: {"".join(old[start:end])!r} -> {"".join(new[first:last])!r}'
            for tag, start, end, first, last in difflib.SequenceMatcher(None, old, new, autojunk=False).get_opcodes() if tag != 'equal']


def shown_cells(entry: Cells, expected: Mapping[str, str], found: Mapping[str, str], *, literal: bool) -> list[str]:
    """What an entry's cells held and hold, to be read before it is pasted.

    The first and the last cell are shown whole, and where a long text changed. Of a range, every other text
    is shown once: a formula by its references' distance from the cell, or with those held by ``$`` as they
    are, whichever has fewer forms.
    """
    own = addresses(entry.cells)

    def alike(anchored: bool) -> dict[str, list[str]]:
        """Group the cells by what they held and hold, written relative to each cell."""
        groups: dict[str, list[str]] = {}
        for address in own:
            was, now = (text if text is None or literal else relative_text(text, entry.sheet, address, anchored=anchored)
                        for text in (expected.get(address), found.get(address)))
            groups.setdefault(f'{was or "nothing"} -> {now or "nothing"}', []).append(address)
        return groups

    lines: list[str] = []
    for address in dict.fromkeys((own[0], own[-1])):
        was, now = expected.get(address, 'nothing'), found.get(address, 'nothing')
        lines += [f'{entry.sheet}!{address}: {was} -> {now}', *(changed_places(was, now) if len(was) > 120 else [])]
    if len(own) > 2:
        groups = min(alike(True), alike(False), key=len)
        lines += [f'{len(own)} cells, {len(groups)} relative form{"s" * (len(groups) > 1)}:',
                  *(f'  {len(cells)} from {cells[0]}: {form}' for form, cells in groups.items())]
    return lines


_RELAY = re.compile(r"'Plan Inputs'!\$[A-Z]+\$(\d+)")
# How a relay of Inputs starts: the formula that hands on one entry cell of Plan Inputs.
_RELAYED = "IF(ISBLANK('Plan Inputs'!"


def suggested_shifts(task: str, record: Mapping[str, Any], found: Mapping[str, Any]) -> list[Shift]:
    """The row shifts of ``Plan Inputs`` that the relays of ``Inputs`` show, for a builder to check and declare.

    A relay of ``Inputs`` names one row of ``Plan Inputs``. Where the record's relay and this tree's name
    different rows, the row moved. A row no relay names (a heading) moves with the rows below it if its texts
    are found there, else with the rows above. Neighbouring rows that move by one count are one block; the
    columns are A to G, the entry area of CP3.
    """
    moved: dict[int, int] = {}
    for address, text in record['sheets']['Inputs'].items():
        was, now = set(_RELAY.findall(text)), set(_RELAY.findall(found['sheets']['Inputs'].get(address, '')))
        if len(was) == len(now) == 1:
            row = int(was.pop())
            if moved.setdefault(row, int(now.pop()) - row) != moved[row]:
                raise ValueError(f'Two relays of Inputs place row {row} of Plan Inputs on two rows.')

    def texts(build: Mapping[str, Any], row: int) -> list[str | None]:
        """Read the literals of a row's entry area."""
        return [build['literals']['Plan Inputs'].get(f'{column}{row}') for column in 'ABCDEFG']

    for row in range(max(moved), min(moved), -1):
        if row not in moved:
            below = moved[row + 1]
            above = moved[max(other for other in moved if other < row)]
            moved[row] = below if any(texts(record, row)) and texts(record, row) == texts(found, row + below) else above
    blocks: list[Shift] = []
    for row in sorted(moved):
        if blocks and blocks[-1].rows[1] == row - 1 and blocks[-1].by == moved[row]:
            blocks[-1] = replace(blocks[-1], rows=(blocks[-1].rows[0], row))
        elif moved[row]:
            blocks.append(Shift(task, 'Plan Inputs', ('A', 'G'), (row, row), moved[row]))
    return blocks


def sheet_findings(record: Mapping[str, Any], found: Mapping[str, Any], sheet: str, entries: Declared) -> list[str]:
    """Hold a sheet's formulas and literals to the record, each at its address, but for what the lists declare."""
    if sheet not in record['order'] or sheet not in found['order']:
        return [f'{sheet} is a sheet of {"the CP3 build" if sheet in record["order"] else "this tree"} only']
    return [line for what, part, listed in (('formula', 'sheets', entries.formulas), ('literal', 'literals', entries.literals))
            for line in cell_findings(what, sheet, expected_cells(record, sheet, entries.shifts, part), found_cells(found, sheet, part),
                                      [entry for entry in listed if entry.sheet == sheet])]


def look_findings(record: Mapping[str, str], found: Mapping[str, str], sheet: str, entries: Sequence[Look]) -> list[str]:
    """Hold how a sheet looks to the record, element by element, but for the elements a task declares."""
    differing = suggested_look('', sheet, record, found)
    entry = next((entry for entry in entries if entry.sheet == sheet), None)
    if entry is None:
        return [f'{sheet} looks other than at CP3 and no task declares it: {", ".join(differing.parts)}'] if differing else []
    if differing is None or replace(entry, task='') != differing:
        return [f'{entry.task} declares that {sheet} looks other than at CP3 as {entry}; what happened is {differing}']
    return []


def suggested_look(task: str, sheet: str, record: Mapping[str, str], found: Mapping[str, str]) -> Look | None:
    """The entry for how a sheet looks now, or nothing when it looks as at CP3."""
    parts = tuple(sorted(name for name in record.keys() | found.keys() if record.get(name) != found.get(name)))
    before, after = (cells_digest({name: look.get(name, 'nothing') for name in parts}) for look in (record, found))
    return Look(task, sheet, parts, before, after) if parts else None


def shift_findings(record: Mapping[str, Any], shifts: Sequence[Shift]) -> list[str]:
    """Name each declared shift that moves nothing: no CP3 cell is in the block and no recorded formula refers to it."""
    def moves(shift: Shift) -> bool:
        """Say whether a shift moves a cell or changes a formula."""
        return (any(_delta((shift,), shift.sheet, *split_address(address)) for part in ('sheets', 'literals')
                    for address in record[part][shift.sheet])
                or any(moved_text(text, sheet, (shift,)) != text for sheet in MOVING for text in record['sheets'][sheet].values()))

    return [f'{shift}: no CP3 cell is in the block and no recorded formula refers to it, so the shift moves nothing'
            for shift in shifts if not moves(shift)]


def name_findings(record: Mapping[str, str], found: Mapping[str, str], entries: Sequence[Name]) -> list[str]:
    """Name each defined name that differs with no declaration, and each declaration that is not what happened."""
    by_name = {entry.name: entry for entry in entries}
    problems: list[str] = []
    for name in sorted(record.keys() | found.keys() | by_name.keys()):
        was, now, entry = record.get(name), found.get(name), by_name.get(name)
        if entry is None and was != now:
            problems.append(f'the name {name} differs from CP3 and no task declares it: {was} -> {now}')
        elif entry is not None and (was == now or (entry.before, entry.after) != (was, now)):
            problems.append(f'{entry.task} declares the name {name} as {entry.before} -> {entry.after}; it is {was} -> {now}')
    return problems


_START = re.compile(r'(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:(Sub|Function)|Property\s+(Get|Let|Set))\s+(\w+)')
_END = re.compile(r'End (?:Sub|Function|Property)\b')


def module_parts(text: str) -> list[tuple[str, str]]:
    """Cut a module's text into named parts that join back to it.

    ``(declarations)`` is the text above the first procedure, each procedure is a part under its name with
    the lines between the procedure above and its own ``End`` line (so the comment that heads it is its own),
    and ``(end)`` is what follows the last procedure. The comment lines directly above the first procedure
    belong to that procedure.
    """
    lines = text.splitlines(keepends=True)
    starts = [(index, found) for index, line in enumerate(lines) if (found := _START.match(line))]
    ends = [index for index, line in enumerate(lines) if _END.match(line)]
    if len(starts) != len(ends) or any(start >= end for (start, _), end in zip(starts, ends)):
        raise ValueError('A module does not close each procedure it opens.')
    parts: list[tuple[str, str]] = []
    cut = 0
    if starts:
        cut = starts[0][0]
        while cut and lines[cut - 1].startswith("'"):
            cut -= 1
    parts.append(('(declarations)', ''.join(lines[:cut])))
    for (_, found), end in zip(starts, ends):
        parts.append((f'{found[2]} {found[3]}' if found[2] else found[3], ''.join(lines[cut:end + 1])))
        cut = end + 1
    parts.append(('(end)', ''.join(lines[cut:])))
    labels = [label for label, _ in parts]
    if len(set(labels)) != len(labels) or ''.join(part for _, part in parts) != text:
        raise ValueError('A module holds two procedures of one name, or its parts do not join back to it.')
    return parts


def sources() -> dict[str, str]:
    """Read the VBA engine modules of this tree: every file of the folder, which is the product's module list."""
    folder = ENGINE[0].path.parent
    if sorted(path.name for path in folder.iterdir()) != sorted(module.path.name for module in ENGINE):
        raise ValueError(f'{folder} does not hold exactly the modules of the product.')
    return {module.name: module.path.read_bytes().decode('ascii') for module in ENGINE}


def modules_of(texts: Mapping[str, str]) -> Record:
    """Hash each module and each of its parts, in the form the record keeps."""
    return {name: {'sha256': text_digest(text), 'parts': [[label, text_digest(part)] for label, part in module_parts(text)]}
            for name, text in texts.items()}


def suggested_modules(task: str, record: Mapping[str, Any], found: Mapping[str, Any]) -> list[Module]:
    """The entry of every module that differs from the record, with the parts that differ.

    Where the parts a module keeps stand in another order than at CP3, ``(order)`` is one of its parts.
    """
    nothing: Record = {'sha256': None, 'parts': []}
    entries: list[Module] = []
    for name in sorted(record.keys() | found.keys()):
        was, now = record.get(name, nothing), found.get(name, nothing)
        old, new = dict(map(tuple, was['parts'])), dict(map(tuple, now['parts']))
        parts = sorted(label for label in old.keys() | new.keys() if old.get(label) != new.get(label))
        if [label for label in old if label in new] != [label for label in new if label in old]:
            parts.append('(order)')
        if was['sha256'] != now['sha256']:
            entries.append(Module(task, name, tuple(parts), was['sha256'], now['sha256']))
    return entries


def module_findings(record: Mapping[str, Any], texts: Mapping[str, str], entries: Sequence[Module]) -> list[str]:
    """Name each module that differs with no declaration, and each declaration that is not what happened."""
    differing = {entry.name: entry for entry in suggested_modules('', record, modules_of(texts))}
    declared_ones = {entry.name: entry for entry in entries}
    problems = [f'{name}.bas differs from CP3 and no task declares it: {list(differing[name].parts)}'
                for name in sorted(differing.keys() - declared_ones.keys())]
    for name, entry in sorted(declared_ones.items()):
        happened = differing.get(name)
        if happened is None or replace(entry, task='', parts=tuple(sorted(entry.parts))) != replace(
                happened, parts=tuple(sorted(happened.parts))):
            problems.append(f'{entry.task} declares {name}.bas {list(entry.parts)}, {entry.before} -> {entry.after}; the parts that '
                            + (f'differ from CP3 are {list(happened.parts)}, {happened.before} -> {happened.after}' if happened
                               else 'differ from CP3 are none'))
    return problems


def engine_findings() -> list[str]:
    """Hold this tree's engine modules to the CP3 record but for the parts the declared lists name.

    The engine checks of ``test_cutover_phase_4`` to ``test_cutover_phase_7`` hold it too.
    """
    return module_findings(recorded_build()['modules'], sources(), declared().modules)


def recorded_engine() -> list[str]:
    """The name and SHA-256 of each engine module at CP3, a line each, in the order the product lists its modules."""
    record = recorded_build()['modules']
    return [f'{module.name}\t{record[module.name]["sha256"]}' for module in ENGINE if module.name in record]


def cp3_module(name: str) -> str:
    """Read an engine module as the CP3 commit has it. The record keeps only its hashes, so this needs a full clone."""
    return subprocess.run(('git', 'show', f'{CP3_COMMIT}:tools/vba/engine/{name}.bas'), cwd=ROOT, check=True,
                          capture_output=True).stdout.decode('ascii')


def shown_module(entry: Module, was: str, now: str) -> list[str]:
    """The lines that differ in each declared part of a module, those of CP3 after ``-`` and those of now after ``+``."""
    old, new = dict(module_parts(was)), dict(module_parts(now))
    lines: list[str] = []
    for part in entry.parts:
        changes = difflib.unified_diff(old.get(part, '').splitlines(), new.get(part, '').splitlines(), n=0, lineterm='')
        lines += [f'{entry.name} {part}:', *(f'  {line}' for line in changes if not line.startswith(('---', '+++')))]
    return lines


@dataclass(frozen=True)
class Reading:
    """The example as the Python reader and engine give it for one of ``READINGS``."""

    inputs: PlanInputs
    view: ledger_view.View


def entry_cell(row: int, scenario: int) -> tuple[str, str] | None:
    """The cell a person fills for an ``Inputs`` row in a scenario, shared rows in column B; none if the map has none."""
    address = next((f'{column}{row}' for column in ('DEF'[scenario - 1], 'B') if f'{column}{row}' in input_order.ENTRIES), None)
    return None if address is None else input_order.literal_location(address, ordered=True)


def read_example(book: Path, name: str, placed: Mapping[tuple[str, str], Any] | None = None) -> Reading:
    """Read a workbook's entered inputs in one of ``READINGS``, and price its base plan.

    ``placed`` are values laid over the entered ones, by sheet and address.
    """
    scenario, entered = READINGS[name]
    laid: dict[str, dict[str, Any]] = {input_order.SHEET: {'B4': scenario}}
    for cell, value in [*((entry_cell(row, scenario), value) for row, value in entered.items()), *(placed or {}).items()]:
        if cell is None:
            raise ValueError(f'The layout map has no entry cell for a row of the reading {name}.')
        laid.setdefault(cell[0], {})[cell[1]] = value
    inputs = load_plan_inputs(book, overrides=laid)
    model = annual.AnnualModel.from_facts(inputs, plan_facts(inputs))
    result = model.run(model.baseline_returns, audit=True)
    if len(result.years) != len(model.periods):
        raise ValueError('The base plan of the example did not run to its last year.')
    return Reading(inputs, ledger_view.written_view(model, result.years))


def cp3_digest(book: Path, inputs: PlanInputs, record: Mapping[str, Any]) -> str:
    """The fingerprint the reader's own digest function gives the CP3 parts of what was read.

    ``record`` is the recorded inputs of the scenario: its input rows and law places are the CP3 ones. The
    call is the reader's of CP3, argument for argument, so a staged or a source part has no place in it: a
    task that changes what this returns has moved the v6 digest.
    """
    raw = load_workbook(book, read_only=True, keep_links=False)
    try:
        california = reader._saved_california(raw['Tax_Tables'])
        catalog = raw['Risk_Data']['Z2'].value == state_catalog.NATIVE_SCHEMA
    finally:
        raw.close()
    risk, rows, places = inputs.risk, record['values'], record['law']
    return reader._digest(
        {row: value for row, value in inputs.values.items() if str(row) in rows}, dict(inputs.one_offs),
        {place: value for place, value in inputs.law.items() if type(value) in (int, float) and place in places},
        inputs.allocation,
        {5: risk.stress_years, **dict(zip((6, 7, 8), risk.guardrail))}, risk.stress_returns, risk.return_basis,
        real_wage_growth=inputs.conventions.real_wage_growth, benefit_floor=inputs.conventions.benefit_floor,
        retained_basis=inputs.conventions.retained_basis, explicit_policy=inputs.state_policy, state_runtime=True,
        with_state_filing=True, california=california, with_state_catalog=catalog)


@cache
def example(name: str) -> Reading:
    """Take one reading of the build this tree authors. Callers never change it."""
    return read_example(authored(), name)


def stored_inputs(inputs: PlanInputs) -> Record:
    """Write the inputs read in the form the record keeps, field by field. A field CP3 did not have is only named."""
    return {field.name: stored(getattr(inputs, field.name)) if field.name in READER_FIELDS else None
            for field in fields(inputs)}


def registry() -> list[list[str]]:
    """The registered ledger fields of this tree: name, sheet and column, in their order."""
    return [[field.name, field.sheet, field.column] for field in ledger_fields.load()]


def stored_view(view: ledger_view.View) -> Record:
    """Write a base view by field name: each field's values down the 126 ledger rows."""
    rows = range(candidate_layout.FIRST_ROW, candidate_layout.LAST_ROW + 1)
    if view.review is not None or len(view.values) != len(registry()) * len(rows):
        raise ValueError('The base view is a review plan or does not hold every registered field.')
    return {'years': view.rows, 'values': {name: [stored(view.values[sheet, row, column]) for row in rows]
                                           for name, sheet, column in registry()}}


def input_findings(record: Mapping[str, Any], found: Mapping[str, Any], entries: Declared) -> list[str]:
    """Hold the inputs read to the record on every CP3 key, and the reader's new parts to the declared ones."""
    problems: list[str] = []
    for name, was in record.items():
        now = found.get(name, '<absent>')
        if name == 'digest':
            if (now != was) != entries.fingerprint_moved:
                problems.append(f'inputs digest: {was} -> {now}, and the declared fingerprint is {entries.fingerprint}')
            continue
        if name == 'values' and isinstance(now, Mapping):
            extra = sorted(set(now) - set(was) - {str(entry.row) for entry in entries.staged_inputs if entry.state == 'staged'}, key=int)
            problems += [f'inputs values: rows {extra} are read and are neither CP3 rows nor inputs declared staged'] * bool(extra)
            now = {row: value for row, value in now.items() if row in was}
        if name == 'law' and isinstance(now, Mapping):
            sourced = {place for block in entries.staged_blocks if block.state == 'staged' for place in addresses((block.cells,))}
            extra = sorted(set(now) - set(was) - sourced)
            problems += [f'inputs law: {len(extra)} places are read beside the CP3 ones and no staged source block holds them: '
                         f'{extra[:SHOWN]}'] * bool(extra)
            now = {place: value for place, value in now.items() if place in was}
        problems += [f'inputs {line}' for line in differences(was, now, name)[:SHOWN]]
    named = sorted(field.name for field in entries.reader_fields)
    if sorted(set(found) - set(record)) != named:
        problems.append(f'the reader gives {sorted(set(found) - set(record))} beside the CP3 parts; {named} is declared')
    return problems


def view_findings(record: Mapping[str, Any], found: Mapping[str, Any], staged: Sequence[str]) -> list[str]:
    """Hold a base view to the record on every CP3 field by hex, and every staged field to blank in every row."""
    problems = [f'view years: {record["years"]} -> {found["years"]}'] * (record['years'] != found['years'])
    for name, column in record['values'].items():
        problems += [f'view {line}' for line in differences(column, found['values'].get(name, '<absent>'), name)[:2]]
    extra = set(found['values']) - set(record['values'])
    if extra != set(staged):
        problems.append(f'the view holds the new fields {sorted(extra)}; the declared staged fields are {sorted(staged)}')
    problems += [f'view {name}[{position}]: a staged field holds {value}' for name in sorted(extra)
                 for position, value in enumerate(found['values'][name]) if value is not None]
    return problems[:4 * SHOWN]


def field_findings(record: Sequence[Sequence[str]], found: Sequence[Sequence[str]], staged: Sequence[str]) -> list[str]:
    """Hold each CP3 field to its sheet and column, and each new field to a staged one after its sheet's last."""
    now, old = {name: (sheet, column) for name, sheet, column in found}, {name: (sheet, column) for name, sheet, column in record}
    problems = [f'field {name}: {place} -> {now.get(name)}' for name, place in old.items() if now.get(name) != place]
    if sorted(now.keys() - old.keys()) != sorted(staged):
        problems.append(f'the registry adds {sorted(now.keys() - old.keys())}; the declared staged fields are {sorted(staged)}')
    last = {sheet: max(ledger_fields.column_index(column) for _, own, column in record if own == sheet) for _, sheet, _ in record}
    problems += [f'field {name}: {sheet}!{column} is not after the last CP3 column of its sheet' for name, (sheet, column)
                 in now.items() if name not in old and ledger_fields.column_index(column) <= last.get(sheet, 0)]
    return problems


def market_figures(inputs: PlanInputs) -> dict[str, Any]:
    """Run a plan's paired market paths and stress codes as the release run does: each ending and its outcome."""
    ages, pairs = plan_ages(inputs), inputs.risk.pairs
    figures: dict[str, Any] = {}
    base = path_model(inputs, PathSpec(0, (), (float(inputs.values[14]),) * len(ages), ages[-1], 0.0, False))
    planned = base.planned_openings(base.run(base.baseline_returns))
    for position, spec in enumerate(path_specs(inputs, assumptions(inputs), pairs=pairs)):
        stress = position >= 2 * pairs
        flexible = spec.flexible if stress else position >= pairs
        path = run_path(inputs, spec, planned if flexible else None)
        place = str(spec.code) if stress else f'{"flexible" if flexible else "fixed"}:{position % pairs + 1}'
        figures[f'{place}.first_shortfall_age'] = path.first_failure_age
        figures[f'{place}.end'] = float(path.ending_balance_real).hex()
        if stress:
            figures[f'{place}.cut_years'] = sum(year.real_cut > 0 for year in path.years)
    return figures


def figure_findings(record: Mapping[str, Any], found: Mapping[str, Any], *, by_hex: bool) -> list[str]:
    """Hold market figures to the record: outcomes exactly, and each ending by hex or, elsewhere, to the cent."""
    problems = [f'the figures are not those of the record: {sorted(record.keys() ^ found.keys())[:SHOWN]}'] * (record.keys() != found.keys())
    for place in record.keys() & found.keys():
        was, now = record[place], found[place]
        if was != now and (by_hex or not baseline.is_hex(was) or abs(float.fromhex(was) - float.fromhex(now)) > CENT):
            problems.append(f'{place}: {was} -> {now}')
    return sorted(problems)[:2 * SHOWN]


def ls_base_plans() -> tuple[list[str], Counter[str]]:
    """Hold the engine to the stage LS record on the 55 base plans, by hex, and count what was compared."""
    problems: list[str] = []
    seen = Counter[str]()
    for population in moves.RECORDED:
        for name in moves.names(population):
            was = ls_record.read(population, name)
            problems += [f'{population} {name} {line}' for line in differences(was, moves.computed(population, name))[:SHOWN]]
            seen.update(plans=1, ledger_numbers=baseline.count_numbers(was['ledger']), funding_numbers=baseline.count_numbers(was['funding']))
    return problems, seen


def ls_market(*, by_hex: bool) -> tuple[list[str], Counter[str]]:
    """Hold the engine to the stage LS record on the market part, and count what was compared and how.

    Where the market was recorded the whole part is compared by hex. Elsewhere the numbers pass through
    another host's power function and exponential: outcomes are compared exactly and endings to the cent, and
    the digests of ``ELSEWHERE`` are not compared, since a digest has no cent.
    """
    record, stage = ls_record.read_market(), ls_record.SECTIONS[-1]
    counts = market_record.counts(record)
    if by_hex:
        problems = differences(record, market_record.measured(stage))[:2 * SHOWN]
        return problems, Counter(by_hex=counts['release_endings'] + counts['stress_codes'] + counts['price_paths'])
    found = {moves.ENDINGS: moves.ending_figures(moves.endings_at(stage))[0],
             'stress_codes': moves.market_at(stage, 'stress_codes', baseline.EXAMPLE)[0]}
    problems = [line for population, figures in found.items() for line in figure_findings(record[population], figures, by_hex=False)]
    for name, paths in record['price_paths'].items():
        figures = moves.market_at(stage, 'price_paths', name)[0]
        for part in ('first_shortfall_age', 'end'):
            problems += figure_findings({f'{name} {label}.{part}': entry[part] for label, entry in paths.items()},
                                        {f'{name} {label}.{part}': figures[f'{label}.{part}'] for label in paths}, by_hex=False)
    return problems, Counter(to_the_cent=counts['release_endings'] + counts['stress_codes'] + counts['price_paths'])


def plan_views() -> Iterator[tuple[str, ledger_view.View]]:
    """Price the 55 recorded base plans on the engine as it is now and give each one's base view."""
    for population in moves.RECORDED:
        for name in moves.names(population):
            model = (python_baseline_model.model(baseline.read(name)) if population == 'households'
                     else NativeAnnualModel(saved_ledger.scenario(baseline.read(name, older.GOLDEN))))
            yield f'{population} {name}', ledger_view.written_view(model, model.run(model.baseline_returns, audit=True).years)


def layout_findings(record: Mapping[str, str], staged: Sequence[StagedInput]) -> list[str]:
    """Hold the entry cells of the layout map to CP3's and those of the staged inputs: none unlisted, none missing.

    ``record`` is the recorded formulas of ``Inputs``, whose relays are the CP3 entry cells.
    """
    was = {address for address, text in record.items() if text.startswith(_RELAYED)}
    problems = [f'{address} was an entry cell of the layout map at CP3 and is none now' for address in sorted(was - set(input_order.ENTRIES))]
    new: dict[int, str] = {}
    for column, row in sorted(map(split_address, set(input_order.ENTRIES) - was)):
        new[row] = new.get(row, '') + get_column_letter(column)
    listed = {entry.row: entry.key for entry in staged}
    problems += [f'Inputs row {row} has new entry cells in the layout map and no staged input lists it' for row in sorted(new.keys() - listed.keys())]
    problems += [f'{key}: Inputs row {row} has no entry cell in the layout map' if row not in new
                 else f'{key}: Inputs row {row} has entry cells in columns {new[row]}, not one for each scenario or a shared one'
                 for row, key in sorted(listed.items()) if new.get(row) not in ('DEF', 'B')]
    return problems


def given_for(entry: StagedInput | StagedBlock, inputs: PlanInputs, entries: Declared) -> str:
    """What the reader gives for a staged entry: its own row or law places, and each new part declared to be read from it."""
    given: Record = {field.name: getattr(inputs, field.name) for field in entries.reader_fields if entry.key in field.keys}
    if isinstance(entry, StagedInput):
        given['values'] = inputs.values.get(entry.row)
    else:
        given['law'] = {place: value for place, value in inputs.law.items() if place in addresses((entry.cells,))}
    return packed(stored(given)).decode()


def staged_findings(entries: Declared, *, by_hex: bool, markets: Sequence[str] = STAGED_MARKETS,
                    views: Iterable[tuple[str, ledger_view.View]] | None = None) -> tuple[list[str], Counter[str]]:
    """Hold every figure of the example to the record under each value of each staged input and block.

    The layout map holds no entry cell but CP3's and the staged ones. In each of ``READINGS`` each value is
    entered alone: the inputs read on CP3 keys and the base view are the record's. While an entry is placed
    the fingerprint and what the reader gives are those of no value entered. Once it is staged each value has
    its own of both, but for a ``joint_only`` row in a Single plan, where all share one fingerprint. Then every
    staged entry takes its last value at once: the inputs and the view are the record's, and in ``markets``
    the market run. Last, every staged field is blank in every row of the 55 recorded plans (``views``, the
    engine's when none is given).
    """
    record, seen = recorded_example()['readings'], Counter[str]()
    problems = layout_findings(recorded_build()['sheets']['Inputs'], entries.staged_inputs)
    for name, (scenario, _) in READINGS.items() if entries.staged_inputs or entries.staged_blocks else ():
        was, unedited = record[name], example(name).inputs
        cells = {entry: (LAW, entry.cell) if isinstance(entry, StagedBlock) else entry_cell(entry.row, scenario)
                 for entry in (*entries.staged_inputs, *entries.staged_blocks)}
        laid = {entry: cell for entry, cell in cells.items() if cell is not None}

        def differs(found: Reading) -> list[str]:
            """Compare a reading with the record."""
            return [*input_findings(was['inputs'], stored_inputs(found.inputs), entries),
                    *view_findings(was['view'], stored_view(found.view), entries.staged_fields)]

        for entry, cell in laid.items():
            digests, given = [], []
            for value in entry.values:
                found = read_example(authored(), name, {cell: value})
                problems += [f'{entry.key} = {value!r} in reading {name}: {line}' for line in differs(found)[:SHOWN]]
                digests.append(found.inputs.digest)
                given.append(given_for(entry, found.inputs, entries))
                seen['values'] += 1
            single = was['inputs']['values'][str(FILING_ROW)] == {'text': 'Single'}
            if entry.state == 'placed':
                if {*digests} != {unedited.digest} or {*given} != {given_for(entry, unedited, entries)}:
                    problems.append(f'{entry.key} in reading {name}: a placed entry moves the fingerprint or what is read: {digests}')
            elif isinstance(entry, StagedInput) and entry.joint_only and single:
                if len({*digests}) != 1:
                    problems.append(f'{entry.key} in reading {name}: a Single plan reads a joint_only entry: {digests}')
            elif len({*digests}) != len(entry.values) or len({*given}) != len(entry.values):
                problems.append(f'{entry.key} in reading {name}: two values of a staged entry share a fingerprint or are read as one: '
                                f'{digests}, {given}')
        together = read_example(authored(), name, {cell: entry.values[-1] for entry, cell in laid.items()})
        lines = differs(together)
        if name in markets:
            lines += figure_findings(was['market'], market_figures(together.inputs), by_hex=by_hex)
            seen['market_figures'] += len(was['market'])
        problems += [f'reading {name}, every staged entry at its last value: {line}' for line in lines[:SHOWN]]
    staged = {name: (sheet, column) for name, sheet, column in registry() if name in entries.staged_fields}
    rows = range(candidate_layout.FIRST_ROW, candidate_layout.LAST_ROW + 1)
    for plan, view in (plan_views() if views is None else views) if staged else ():
        filled = [f'{name} row {row}' for name, (sheet, column) in staged.items() for row in rows
                  if view.values[sheet, row, column] is not None]
        problems += [f'{plan}: {len(filled)} staged cells hold a value: {filled[:SHOWN]}'] * bool(filled)
        seen.update(plans=1, blank_cells=len(staged) * len(rows) - len(filled))
    seen.update(inputs=len(entries.staged_inputs), fields=len(entries.staged_fields), blocks=len(entries.staged_blocks))
    return problems, seen


def refusal(head: tuple[str, str], commit: tuple[str, str], status: str, present: Sequence[str], machine: str) -> str | None:
    """Say why the record may not be written from a checkout in this state, or return nothing.

    ``head`` and ``commit`` are the ``tools`` and ``contracts`` trees of this checkout and of ``CP3_COMMIT``.
    """
    named = (TOOLS_TREE, CONTRACTS_TREE)
    if head != named:
        return f'The tools and contracts folders of this checkout are trees {head}; the record is of trees {named}.'
    if commit != named:
        return f'The tools and contracts folders of commit {CP3_COMMIT} are trees {commit}, not {named}.'
    if status:
        return f'The working tree is not clean:\n{status}'
    if present:
        return f'{GOLDEN.name} is not empty ({len(present)} entries). A record is never written over.'
    recorded_on = ls_record.manifest()['machine']
    if machine != recorded_on:
        return f'The market is recorded on {recorded_on}, where its host arithmetic was recorded, not on {machine}.'
    return None


def checkout_state() -> tuple[tuple[str, str], tuple[str, str], str, list[str], str]:
    """Read what ``refusal`` judges. A clone that does not hold the CP3 commit has no trees for it."""
    def trees(commit: str) -> tuple[str, str]:
        """Read the two trees of a commit, or empty names when the clone does not hold it."""
        try:
            return precision_record.git('rev-parse', f'{commit}:tools'), precision_record.git('rev-parse', f'{commit}:contracts')
        except subprocess.CalledProcessError:
            return '', ''

    present = sorted(path.name for path in GOLDEN.iterdir()) if GOLDEN.exists() else []
    return (trees('HEAD'), trees(CP3_COMMIT), precision_record.git('status', '--porcelain', '--untracked-files=all'),
            present, baseline.machine())


def measured() -> tuple[Record, Record]:
    """Author the workbook of this tree and measure what the record holds: the build part and the example part."""
    build = {**build_of(authored()), 'modules': modules_of(sources())}
    readings: Record = {}
    for name, (_, entered) in READINGS.items():
        found = example(name)
        readings[name] = {'inputs': stored_inputs(found.inputs), 'view': stored_view(found.view),
                          **({} if entered else {'market': market_figures(found.inputs)})}
    return build, {'fields': registry(), 'readings': readings}


def counts(build: Mapping[str, Any], held: Mapping[str, Any]) -> Record:
    """Count what the record holds."""
    first = held['readings']['1']
    return {'sheets': len(build['sheets']), 'formula_cells': sum(map(len, build['sheets'].values())),
            'literal_cells': sum(map(len, build['literals'].values())), 'names': len(build['names']),
            'untouched_sheets': len(build['looks']), 'looks': sum(map(len, build['looks'].values())), 'modules': len(build['modules']),
            'module_parts': sum(len(module['parts']) for module in build['modules'].values()),
            'fields': len(held['fields']), 'readings': len(held['readings']),
            'view_cells': sum(map(len, first['view']['values'].values())), 'input_values': len(first['inputs']['values']),
            'law_literals': len(first['inputs']['law']), 'market_endings': sum(place.endswith('.end') for place in first['market'])}


def _gzip(target: Path, payload: bytes) -> None:
    """Write bytes to a new gzip file, never over an existing one."""
    with target.open('xb') as raw, gzip.GzipFile(fileobj=raw, mode='wb', mtime=0, compresslevel=9) as stream:
        stream.write(payload)


def write() -> None:
    """Record the build, the example and the engine modules of this checkout, once, if the checkout may."""
    reason = refusal(*checkout_state())
    if reason:
        raise SystemExit(reason)
    build, held = measured()
    GOLDEN.mkdir(parents=True, exist_ok=True)
    _gzip(BUILD, packed(build))
    _gzip(EXAMPLE, packed(held))
    RECORD.write_text(json.dumps({
        'schema': SCHEMA, 'stage': STAGE, 'cp3_commit': CP3_COMMIT, 'tools_tree': TOOLS_TREE, 'contracts_tree': CONTRACTS_TREE,
        'machine': baseline.machine(), 'ls_manifest_sha256': precision_record.digest(ls_record.MANIFEST),
        'counts': counts(build, held),
        'files': {path.name: precision_record.digest(path) for path in (BUILD, EXAMPLE)}}, indent=1, sort_keys=True) + '\n',
        encoding='utf-8')


def declare(task: str) -> str:
    """Write the entries for what this tree differs by from the CP3 record and no true entry of the lists covers.

    The cells are those that differ once the shifts are applied, so while the relays of ``Inputs`` show a
    shift the lists do not make, only the shifts are written: declare them, then run this again. Above each
    entry are the texts of before and after, as comments. An entry for a cell, module or sheet that an older
    entry names takes its place.
    """
    record, found, entries, texts = recorded_build(), found_build(), declared(), sources()
    shifts = [shift for shift in suggested_shifts(task, record, found)
              if any(_delta(entries.shifts, shift.sheet, 1, row) != shift.by for row in range(shift.rows[0], shift.rows[1] + 1))]
    if shifts:
        return '\n'.join(('# SHIFTS the relays of Inputs show. Check the rows of each block, declare them and run this again.',
                          *(f'    {shift!r},' for shift in shifts)))
    held = [replace(entry, task='') for entry in (*entries.looks, *entries.names, *entries.modules)]
    lines: list[str] = []

    def section(name: str, listed: Iterable[Any], comments: Callable[[Any], list[str]] = lambda entry: []) -> None:
        """Write the entries of one list that are not in it yet, each under its comments."""
        new = [entry for entry in listed if replace(entry, task='') not in held]
        lines.extend([f'# {name}'] * bool(new))
        for entry in new:
            lines.extend((*(f'    # {line}' for line in comments(entry)), f'    {entry!r},'))

    for name, part, own in (('FORMULAS', 'sheets', entries.formulas), ('LITERALS', 'literals', entries.literals)):
        for sheet in record['order']:
            was, now = expected_cells(record, sheet, entries.shifts, part), found_cells(found, sheet, part)
            cells = suggested_cells(task, sheet, was, now, [entry for entry in own if entry.sheet == sheet])
            section(f'{name} of {sheet}', cells, partial(shown_cells, expected=was, found=now, literal=part == 'literals'))
    section('LOOKS', [look for sheet, was in record['looks'].items() if (look := suggested_look(task, sheet, was, found['looks'][sheet]))])
    names = record['names'], found['names']
    section('NAMES', [Name(task, name, *(own.get(name) for own in names)) for name in sorted(names[0].keys() | names[1].keys())
                      if names[0].get(name) != names[1].get(name)])
    section('MODULES', suggested_modules(task, record['modules'], modules_of(texts)), lambda entry: shown_module(
        entry, cp3_module(entry.name) if entry.before else '', texts.get(entry.name, '')))
    return '\n'.join(lines) or '# Nothing is left to declare.'


def main() -> None:
    """Print the record's counts; with ``--write`` record it once; with ``--declare`` print this tree's entries."""
    parser = ArgumentParser(description=(__doc__ or '').split('\n\n')[0])
    parser.add_argument('--write', action='store_true', help='record the build, example and engine modules of this checkout')
    parser.add_argument('--declare', metavar='TASK', choices=TASKS, help='print the entries for what this tree differs by')
    arguments = parser.parse_args()
    if arguments.write:
        write()
    if arguments.declare:
        print(declare(arguments.declare))
        return
    found = manifest()
    print(f'{GOLDEN.name}: stage {found["stage"]}, commit {found["cp3_commit"][:8]}, on {found["machine"]}; '
          + ', '.join(f'{name} {count}' for name, count in found['counts'].items()))


if __name__ == '__main__':
    # The declared lists import this module by name. Run that copy, so that an entry they hold and one
    # made here are of one class and compare equal.
    import cp4_gate

    cp4_gate.main()
