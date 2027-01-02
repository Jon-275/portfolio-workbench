"""Read the record of what CP3 built, and what a tree builds in the same form.

Milestone L05 (checkpoint CP4) adds input rows, ledger fields and law source blocks that no rule uses yet.
``test_cp4_gate`` compared every tree with this record while they were added, and ended when the first policy
unit moved a figure. ``policy_moves`` starts from the record now. The Python engine's CP3 figures are already on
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

The declared lists, ``cp4_declared_inputs`` and ``cp4_declared_fields``, in the classes below, name what each
task of L05 added. They are kept for the inputs, ledger fields and law blocks they name.

    PYTHONPATH=tools:tests python tests/cp4_gate.py --write
"""

from __future__ import annotations

import atexit
import gzip
import json
import posixpath
import re
import subprocess
import sys
from argparse import ArgumentParser
from collections.abc import Iterable, Iterator, Mapping, Sequence
from dataclasses import dataclass, fields, is_dataclass
from functools import cache
from hashlib import sha256
from pathlib import Path, PurePosixPath
from tempfile import TemporaryDirectory
from typing import Any

from lxml import etree
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string, get_column_letter, range_boundaries

import candidate_layout
import engine_candidate
import filing_profile
import formula_split
import fund_overlay
import input_order
import ledger_fields
import ls_record
import older_layout_baseline as older
import precision_moves as moves
import precision_record
import python_baseline as baseline
import python_baseline_model
import saved_ledger
from risk_engine import annual, ledger_view
from risk_engine.facts import assumptions, plan_facts
from risk_engine.market import PathSpec, path_model, path_specs, plan_ages, run_path
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.plan_inputs import PlanInputs, load_plan_inputs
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
SCENARIOS = (1, 2, 3)
# Fictional entries of a couple on detailed healthcare, by Inputs row: cover before and on Medicare, costs an HSA
# can and cannot pay, an HSA, a first death at 84 and four years of care from 80. The example has none of these.
HEALTHCARE = {31: 40000, 34: 4000, 54: 84, 58: 80, 59: 60000, 60: 4, 101: 1, 102: 1, 103: 1, 106: 8000, 107: 7000, 108: 2500,
              109: 2400, 110: 1200, 111: 1100, 112: 900, 113: 800, 114: 400, 115: 300, 116: 1, 117: 1, 118: 15000,
              119: 8000, 120: 7000, 124: 0.5}
# The readings of the example, each a scenario and the entries laid over it. Scenario 1 is a Single plan.
READINGS: dict[str, tuple[int, Mapping[int, Any]]] = {**{str(scenario): (scenario, {}) for scenario in SCENARIOS},
                                                      '2 on detailed healthcare': (2, HEALTHCARE)}
# The parts of what the reader gives at CP3.
READER_FIELDS = ('values', 'one_offs', 'allocation', 'law', 'risk', 'state_policy', 'conventions', 'digest')
FILING_ROW = filing_profile.PROFILE_ROW
CENT = 0.005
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


def recorded_engine() -> list[str]:
    """The name and SHA-256 of each engine module at CP3, a line each, in the order the product lists its modules."""
    record = recorded_build()['modules']
    return [f'{module.name}\t{record[module.name]["sha256"]}' for module in ENGINE if module.name in record]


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

    ``placed`` are values laid over the entered ones, by sheet and address. The records of the example hold its five asset
    classes, so the build takes those as funds (``fund_overlay``).
    """
    scenario, entered = READINGS[name]
    laid: dict[str, dict[str, Any]] = {input_order.SHEET: {'B4': scenario}}
    for cell, value in [*((entry_cell(row, scenario), value) for row, value in entered.items()), *(placed or {}).items()]:
        if cell is None:
            raise ValueError(f'The layout map has no entry cell for a row of the reading {name}.')
        laid.setdefault(cell[0], {})[cell[1]] = value
    inputs = load_plan_inputs(book, overrides=fund_overlay.with_classes(laid))
    model = annual.AnnualModel.from_facts(inputs, plan_facts(inputs))
    result = model.run(model.baseline_returns, audit=True)
    if len(result.years) != len(model.periods):
        raise ValueError('The base plan of the example did not run to its last year.')
    return Reading(inputs, ledger_view.written_view(model, result.years))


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
    """Write a base view by field name: each field's values down the 126 ledger rows.

    A v1.7.0 field with no column of its own any more keeps its name here, with the values of the field that holds
    them now. So the records still compare every field they name.
    """
    rows = range(candidate_layout.FIRST_ROW, candidate_layout.LAST_ROW + 1)
    if view.review is not None or len(view.values) != len(registry()) * len(rows):
        raise ValueError('The base view is a review plan or does not hold every registered field.')
    fields = {field.name: field for field in ledger_fields.load()}
    places = [*registry(), *([item.name, fields[item.now].sheet, fields[item.now].column] for item in ledger_fields.retired())]
    return {'years': view.rows, 'values': {name: [stored(view.values[sheet, row, column]) for row in rows]
                                           for name, sheet, column in places}}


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


def plan_views() -> Iterator[tuple[str, ledger_view.View]]:
    """Price the 55 recorded base plans on the engine as it is now and give each one's base view."""
    for population in moves.RECORDED:
        for name in moves.names(population):
            model = (python_baseline_model.model(baseline.read(name)) if population == 'households'
                     else NativeAnnualModel(saved_ledger.scenario(baseline.read(name, older.GOLDEN))))
            yield f'{population} {name}', ledger_view.written_view(model, model.run(model.baseline_returns, audit=True).years)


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


def main() -> None:
    """Print the record's counts; with ``--write`` record it once."""
    parser = ArgumentParser(description=(__doc__ or '').split('\n\n')[0])
    parser.add_argument('--write', action='store_true', help='record the build, example and engine modules of this checkout')
    arguments = parser.parse_args()
    if arguments.write:
        write()
    found = manifest()
    print(f'{GOLDEN.name}: stage {found["stage"]}, commit {found["cp3_commit"][:8]}, on {found["machine"]}; '
          + ', '.join(f'{name} {count}' for name, count in found['counts'].items()))


if __name__ == '__main__':
    main()
