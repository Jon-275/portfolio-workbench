"""The registry of annual ledger fields: one owner for every sheet, column and header.

``contracts/ledger_fields.json`` names each field of the annual sheets once. This module
loads and checks that file and writes ``tools/risk_engine/ledger.py``, the constants the
engine uses in place of column letters. Schema 2 (unit K-6a) adds the two sheets only the
engine writes, ``Year_Policy`` and ``Funding_Detail`` (``ENGINE_SHEETS``: no v1.7.0 column,
and no workbook holds them before unit K-6c builds the engine candidate), and the code
tables: each coded text field's texts in code order, which a writer shows for a code, and each
table's base (``code_bases``), the code of its first text: 1, or 0 for a table whose codes are
the kernel's own numbers from 0 (``year_policy.state_kind``, ``EngineStatePolicy``'s ``SK_*``).
A writer shows ``table[code - base]``. ``python tools/ledger_fields.py --check`` fails when
the committed constants differ from a fresh write.

Schema 3 registers the separate conversion sheet's grid, separator, custom row,
setup and summary cells. Annual callers keep their seven sheets. Use
comparison_fields() for the separate comparison output.

Schema 4 (task cp4-l2a) adds the ``staged`` map: each field that no rule writes yet, with the
task that will. A staged field has its place, unit and type, and both engines leave it blank
in every row. The task that writes a field takes it out of the map in the same change.

Schema 5 (tab cleanup of v1.8.0) adds the ``retired`` list: each v1.7.0 field whose column is gone, with its
v1.7.0 place and the field that holds the same value now (``now``). So every v1.7.0 address stays known
(``v170``), and a saved v1.7.0 cell is still compared after its column is removed.

Names follow one convention. A name is ``<sheet>.<field>``: the sheet name in lower case, then
the row-4 header in lower snake case with its abbreviations spelled out (``Fed`` is
``federal``, ``a/c`` is ``account``), symbols dropped, the person first (``primary_age``,
``spouse_age``) and a ratio joined by ``to``. A name starts with a letter, so a header that
starts with a number puts the noun first (``401(k) deferrals`` is ``deferrals_401k``, ``72(t)
SEPP payment`` is ``sepp_72t_payment``). ``Yr`` is ``plan_year_number``: the count of plan
years from the opening year, not a price index. Words in brackets at the end of a header only
state its unit, so the name leaves them out. A name never changes once a release uses
it; the header and the column may.

The same file gives the VBA engine its constants (``emit_vba``) and report authors their
cell references (``ref``). ``coordinate_census`` counts the sheet and column coordinates
still written by hand, so that a test can stop new ones.
"""

from __future__ import annotations

import json
import re
import sys
from collections import Counter
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from functools import cache
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
REGISTRY = ROOT / 'contracts' / 'ledger_fields.json'
GENERATED = ROOT / 'tools' / 'risk_engine' / 'ledger.py'
VBA_GENERATED = ROOT / 'tools' / 'vba' / 'engine' / 'EngineLedgerFields.bas'
RELEASE_SHEETS = ('Projection', 'Cash_Flow', 'Healthcare', 'Roth_Access', 'Checks')
ENGINE_SHEETS = ('Year_Policy', 'Funding_Detail')
SHEETS = RELEASE_SHEETS + ENGINE_SHEETS
UNITS = ('usd_nominal', 'usd_real', 'index', 'rate', 'age', 'year', 'count', 'flag', 'text')
TYPES = ('number', 'integer', 'text')
WRITERS = ('facts', 'policy', 'funding', 'settle', 'identity')
SCHEMA = 5
COMPARISON = 'Conversion Detail'
COMPARISON_ROWS = {'first_row': 5, 'last_row': 59, 'blank_row': 56, 'custom_row': 57}
HEADER_ROW, FIRST_ROW, LAST_ROW = 4, 5, 130
CENSUS = ROOT / 'tests' / 'ledger_coordinate_census.json'
CENSUS_FOLDERS = ('tools', 'tests')
CENSUS_RULE = (
    'Each count is the number of places in the file that name a ledger sheet and a column letter by hand: '
    "Sheet!Column text (with or without quotes or $) and VBA Worksheets(\"Sheet\").Range(\"Column...\"). "
    'This is a ratchet. "files" holds the most each file may have: what it had when the census began, or less. '
    'A count may fall and its number here may be lowered; it is never raised. A file that needs more, or a file '
    'not listed, fails tests/test_risk_ledger_fields.py unless "raised" gives it a count and a reason.'
)
_NAME = re.compile(r'[a-z][a-z0-9]*(_[a-z0-9]+)*')
_COLUMN = re.compile(r'[A-Z]{1,3}')
_TASK = re.compile(r'cp[0-9]+(-[a-z0-9]+)+')
_SHEET = f'(?:{"|".join((*SHEETS, COMPARISON))})'
_COORDINATES = (
    re.compile(_SHEET + r"'?!\$?[A-Z]{1,3}(?![A-Za-z_(])"),
    re.compile(r'Worksheets\("' + _SHEET + r'"\)\.Range\("\$?[A-Z]{1,3}(?![A-Za-z_])'),
)


@dataclass(frozen=True, slots=True)
class Field:
    """One ledger field.

    ``name`` is ``<sheet>.<snake_case>``, unique and ASCII. ``column`` is where the field is
    in the current workbook and ``index`` its position from 1. ``v170_column`` is where it
    was in v1.7.0 and never changes, so a v1.7.0 record can always be read; it is empty for
    a field added later. ``header`` is the row-4 text. ``written_by`` names the step that
    computes the field.
    """

    name: str
    sheet: str
    column: str
    v170_column: str
    index: int
    header: str
    unit: str
    type: str
    written_by: str


@dataclass(frozen=True, slots=True)
class Retired:
    """A v1.7.0 field with no column of its own any more. ``now`` names the v1.7.0 field that holds the same value."""

    name: str
    sheet: str
    v170_column: str
    header: str
    unit: str
    type: str
    now: str


@dataclass(frozen=True, slots=True)
class V170Field:
    """One v1.7.0 address: the name, sheet, column and header it had there, and the field that holds its value now."""

    name: str
    sheet: str
    column: str
    header: str
    field: Field


@dataclass(frozen=True, slots=True)
class ComparisonField:
    """A conversion column has row 0. Setup and summary fields occupy exactly one row."""

    name: str
    column: str
    unit: str
    row: int = 0
    header: str = ''


def _comparison(record: Mapping[str, Any]) -> tuple[ComparisonField, ...]:
    """Read the comparison overlay without adding slots to the annual transport."""
    sheets = record.get('sheet_rows')
    if not isinstance(sheets, dict) or set(sheets) != {COMPARISON}:
        raise ValueError('Expected the comparison row layout.')
    layout = sheets[COMPARISON]
    if not isinstance(layout, dict) or set(layout) != {*COMPARISON_ROWS, 'columns', 'cells'}:
        raise ValueError('Invalid comparison layout.')
    for name, row in COMPARISON_ROWS.items():
        if type(layout[name]) is not int or layout[name] != row:
            raise ValueError(f'Unexpected comparison {name}.')
    fields = []
    names = set()
    for group, positions in (('columns', [(col, 0) for col in 'ABCDEFGHIJKLMNOPQRSTUV']),
                             ('cells', [(c, 58) for c in 'ABCDEFGH'] + [(c, 59) for c in 'ABCDEFGHIJKLMNOPQR'])):
        entries = layout[group]
        if not isinstance(entries, list) or len(entries) != len(positions):
            raise ValueError(f'Incomplete comparison {group}.')
        for entry, (col, row) in zip(entries, positions, strict=True):
            keys = {'column', 'name', 'unit', 'row' if row else 'header'}
            if (not isinstance(entry, dict) or set(entry) != keys
                    or any(not isinstance(entry[k], str) or not entry[k] or not entry[k].isascii() for k in keys - {'row'})):
                raise ValueError(f'Malformed comparison {group} entry.')
            field = ComparisonField(**entry)
            prefix, _, suffix = field.name.partition('.')
            if (prefix != 'conversion_detail' or not _NAME.fullmatch(suffix) or field.name in names
                    or type(field.row) is not int or field.row != row or field.column != col
                    or field.unit not in UNITS or (field.unit == 'text') != (row == 0 and col == 'C')):
                raise ValueError(f'Invalid comparison field {field.name}.')
            names.add(field.name)
            fields.append(field)
    return tuple(fields)


def _record(path: Path) -> dict[str, Any]:
    """Read a registry file, and refuse a repeated key, of which JSON would keep the last without a word."""
    def unique(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
        """Return the object of these pairs if each key is there once."""
        held: dict[str, Any] = {}
        for key, value in pairs:
            if key in held:
                raise ValueError(f'{path.name} repeats the key {key!r}.')
            held[key] = value
        return held

    return json.loads(path.read_text(encoding='ascii'), object_pairs_hook=unique)


def comparison_fields(path: Path = REGISTRY) -> tuple[ComparisonField, ...]:
    """The 22 grid columns followed by the eight setup and eighteen summary cells."""
    return _comparison(_record(path))


def column_index(column: str) -> int:
    """Return a column letter's position from 1 (``A`` is 1, ``AA`` is 27)."""
    if not _COLUMN.fullmatch(column):
        raise ValueError(f'{column!r} is not a column letter.')
    index = 0
    for letter in column:
        index = 26 * index + ord(letter) - 64
    return index


def constant(name: str) -> str:
    """Return the Python and VBA constant for a field name (``PROJECTION_GROSS_WAGES``)."""
    return name.replace('.', '_').upper()


def load(path: Path = REGISTRY) -> tuple[Field, ...]:
    """Read the registry file and return its fields in sheet and column order.

    Raises ``ValueError`` naming every problem ``problems`` finds.
    """
    record = _record(path)
    found = []
    expected = {'schema': SCHEMA, 'header_row': HEADER_ROW, 'first_row': FIRST_ROW, 'last_row': LAST_ROW}
    for key, value in expected.items():
        if record.get(key) != value:
            found.append(f'{key} is {record.get(key)!r}, not {value!r}')
    keys = {'name', 'sheet', 'column', 'v170_column', 'header', 'unit', 'type', 'written_by'}
    fields = []
    for position, entry in enumerate(record.get('fields', ()), start=1):
        if not isinstance(entry, dict) or set(entry) != keys or not all(isinstance(value, str) for value in entry.values()):
            found.append(f'field {position} must hold exactly the text keys {", ".join(sorted(keys))}')
        elif not _COLUMN.fullmatch(entry['column']):
            found.append(f'{entry["name"]}: column {entry["column"]!r} is not a column letter')
        else:
            fields.append(Field(entry['name'], entry['sheet'], entry['column'], entry['v170_column'],
                                column_index(entry['column']), entry['header'], entry['unit'], entry['type'],
                                entry['written_by']))
    _comparison(record)
    found += problems(fields)
    found += code_problems(fields, record.get('codes'))
    found += staged_problems(fields, record.get('staged'))
    found += retired_problems(fields, record.get('retired'))
    if isinstance(record.get('codes'), dict):
        found += base_problems(record['codes'], record.get('code_bases'))
    if found:
        raise ValueError(f'{path.name}: ' + '; '.join(found))
    return tuple(sorted(fields, key=lambda field: (SHEETS.index(field.sheet), field.index)))


def code_problems(fields: Sequence[Field], codes: object) -> list[str]:
    """Name every way the code tables break the rules: each names a text field and holds unique ASCII texts.

    A field with a code table is written as a code (from its table's base) in the kernel and shown as its text;
    every field of ``ENGINE_SHEETS`` that is text has one, and no release sheet field has one.
    """
    if not isinstance(codes, dict):
        return ['codes must be an object of code tables']
    found = []
    text = {field.name for field in fields if field.type == 'text'}
    for name, table in codes.items():
        if name not in text:
            found.append(f'codes: {name!r} is not a text field')
        if (not isinstance(table, (list, tuple)) or not table or not all(isinstance(item, str) and item and item.isascii()
                                                                for item in table) or len(set(table)) != len(table)):
            found.append(f'codes: {name} must list unique ASCII texts')
    for field in fields:
        if field.sheet in ENGINE_SHEETS and field.type == 'text' and field.name not in codes:
            found.append(f'codes: {field.name} is text on an engine sheet and has no code table')
        if field.sheet in RELEASE_SHEETS and field.name in codes:
            found.append(f'codes: {field.name} is on a release sheet, which keeps its texts')
    return found


def staged_problems(fields: Sequence[Field], staged: object) -> list[str]:
    """Name every way the staged map breaks the rules: a registered field that v1.7.0 did not have, and a task id."""
    if not isinstance(staged, dict):
        return ['staged must be an object of field names and task ids']
    found = []
    by_name = {field.name: field for field in fields}
    for name, task in staged.items():
        if name not in by_name:
            found.append(f'staged: {name!r} is not a registered field')
        elif by_name[name].v170_column:
            found.append(f'staged: {name} is a v1.7.0 field, which is written')
        if not isinstance(task, str) or not _TASK.fullmatch(task):
            found.append(f'staged: {name} names {task!r}, which is not a task id')
    return found


def retired_problems(fields: Sequence[Field], entries: object) -> list[str]:
    """Name every way the retired list breaks the rules.

    An entry is a v1.7.0 field at an address no other v1.7.0 field has, under a name no field of the registry has. A
    v1.7.0 field with the same header, unit and type holds its value now.
    """
    if not isinstance(entries, list):
        return ['retired must be a list of v1.7.0 fields']
    found = []
    by_name = {field.name: field for field in fields}
    keys = set(Retired.__dataclass_fields__)
    addresses = Counter(f'{field.sheet}!{field.v170_column}' for field in fields if field.v170_column)
    names: Counter[str] = Counter()
    for position, entry in enumerate(entries, start=1):
        if not isinstance(entry, dict) or set(entry) != keys or not all(isinstance(value, str) for value in entry.values()):
            found.append(f'retired field {position} must hold exactly the text keys {", ".join(sorted(keys))}')
            continue
        item = Retired(**entry)
        sheet, _, rest = item.name.partition('.')
        names[item.name] += 1
        addresses[f'{item.sheet}!{item.v170_column}'] += 1
        if item.sheet not in RELEASE_SHEETS:
            found.append(f'retired: {item.name} is not on a sheet of v1.7.0')
        if not item.name.isascii() or sheet != item.sheet.lower() or not _NAME.fullmatch(rest):
            found.append(f'retired: {item.name} is not named by the rule of the registry')
        if item.name in by_name:
            found.append(f'retired: {item.name} is a field of the registry')
        if not _COLUMN.fullmatch(item.v170_column):
            found.append(f'retired: {item.name}: {item.v170_column!r} is not a column letter')
        now = by_name.get(item.now)
        if now is None or not now.v170_column:
            found.append(f'retired: {item.name} names {item.now!r}, which is not a v1.7.0 field')
        elif (now.header, now.unit, now.type) != (item.header, item.unit, item.type):
            found.append(f'retired: {item.name} names {item.now}, which has another header, unit or type')
    for label, counts in (('name', names), ('v1.7.0 column', addresses)):
        found += [f'retired: {label} {key} is used {count} times' for key, count in counts.items() if count > 1]
    return found


def base_problems(codes: Mapping[str, object], bases: object) -> list[str]:
    """Name every way the code bases break the rules: one base for each code table, each 0 or 1."""
    if not isinstance(bases, dict) or set(bases) != set(codes):
        return ['code_bases must name a base for each code table and nothing else']
    return [f'code_bases: {name} must be 0 or 1' for name, base in bases.items()
            if type(base) is not int or base not in (0, 1)]


def code_bases(path: Path = REGISTRY) -> dict[str, int]:
    """Return each code table's base, the code of its first text, from a registry file that ``load`` accepts."""
    load(path)
    record = _record(path)
    return {name: int(record['code_bases'][name]) for name in record['codes']}


def codes(path: Path = REGISTRY) -> dict[str, tuple[str, ...]]:
    """Return the code tables of a registry file that ``load`` accepts: each coded field's texts in code order."""
    load(path)
    record = _record(path)
    return {name: tuple(table) for name, table in record['codes'].items()}


def staged(path: Path = REGISTRY) -> dict[str, str]:
    """Return the staged fields of a registry file that ``load`` accepts, each with the task that will write it."""
    fields = load(path)
    named = _record(path)['staged']
    return {field.name: named[field.name] for field in fields if field.name in named}


def retired(path: Path = REGISTRY) -> tuple[Retired, ...]:
    """Return the retired v1.7.0 fields of a registry file that ``load`` accepts, in the file's order."""
    load(path)
    return tuple(Retired(**entry) for entry in _record(path)['retired'])


def v170(path: Path = REGISTRY) -> tuple[V170Field, ...]:
    """Return every v1.7.0 address in sheet and v1.7.0 column order, each with the field that holds its value now."""
    fields = load(path)
    by_name = {field.name: field for field in fields}
    found = [V170Field(field.name, field.sheet, field.v170_column, field.header, field) for field in fields if field.v170_column]
    found += [V170Field(item.name, item.sheet, item.v170_column, item.header, by_name[item.now])
              for item in (Retired(**entry) for entry in _record(path)['retired'])]
    return tuple(sorted(found, key=lambda item: (SHEETS.index(item.sheet), column_index(item.column))))


def problems(fields: Sequence[Field]) -> list[str]:
    """Name every way the fields break the registry's rules; an empty list passes.

    The rules: unique names of the stated form, a known sheet, unit, type and writer, one
    field a column on each sheet, and a ``v170_column`` that no two fields of a sheet share.
    A header is also unique on its sheet, because row 4 is how a saved workbook is matched.
    """
    found = []
    for field in fields:
        sheet, _, rest = field.name.partition('.')
        if not field.name.isascii() or sheet != field.sheet.lower() or not _NAME.fullmatch(rest):
            found.append(f'{field.name}: a name is the sheet in lower case, a dot, then lower snake case that starts with a letter')
        for label, value, allowed in (('sheet', field.sheet, SHEETS), ('unit', field.unit, UNITS),
                                      ('type', field.type, TYPES), ('writer', field.written_by, WRITERS)):
            if value not in allowed:
                found.append(f'{field.name}: unknown {label} {value!r}')
        if not _COLUMN.fullmatch(field.column) or column_index(field.column) != field.index:
            found.append(f'{field.name}: column {field.column!r} and index {field.index} disagree')
        if field.v170_column and not _COLUMN.fullmatch(field.v170_column):
            found.append(f'{field.name}: v1.7.0 column {field.v170_column!r} is not a column letter')
        if not field.header or not field.header.isascii():
            found.append(f'{field.name}: the header must be ASCII text')
        if (field.type == 'text') != (field.unit == 'text'):
            found.append(f'{field.name}: unit and type must both be text or neither')
    for label, keys in (
        ('name', [field.name for field in fields]),
        ('constant', [constant(field.name) for field in fields]),
        ('column', [f'{field.sheet}!{field.column}' for field in fields]),
        ('v1.7.0 column', [f'{field.sheet}!{field.v170_column}' for field in fields if field.v170_column]),
        ('header', [f'{field.sheet}: {field.header}' for field in fields]),
    ):
        found += [f'{label} {key} is used {count} times' for key, count in Counter(keys).items() if count > 1]
    return found


def emit(fields: Sequence[Field]) -> str:
    """Return the text of ``tools/risk_engine/ledger.py`` for these fields, with the registry's code tables."""
    return _emit(fields, codes(REGISTRY), code_bases(REGISTRY), staged(REGISTRY))


def _emit(fields: Sequence[Field], tables: Mapping[str, Sequence[str]], bases: Mapping[str, int],
          later: Mapping[str, str]) -> str:
    """Return the text of ``tools/risk_engine/ledger.py`` for these fields, code tables and staged fields."""
    lines = [
        '"""Ledger field constants, written by ``tools/ledger_fields.py``; do not edit by hand.',
        '',
        'Change ``contracts/ledger_fields.json`` and run ``python tools/ledger_fields.py``. There is one',
        'constant a field (``PROJECTION_GROSS_WAGES`` for ``projection.gross_wages``), ``BY_NAME`` finds a',
        'field by its name and ``COLUMNS`` lists each sheet\'s fields from the left.',
        '"""',
        '',
        'from __future__ import annotations',
        '',
        'from ledger_fields import Field',
        '',
        f'HEADER_ROW, FIRST_ROW, LAST_ROW = {HEADER_ROW}, {FIRST_ROW}, {LAST_ROW}',
        '',
    ]
    for field in fields:
        values = (field.name, field.sheet, field.column, field.v170_column, field.index, field.header,
                  field.unit, field.type, field.written_by)
        lines.append(f'{constant(field.name)} = Field({", ".join(map(repr, values))})')
    lines.append('')
    lines.append('COLUMNS: dict[str, tuple[Field, ...]] = {')
    for sheet in SHEETS:
        names = [constant(field.name) for field in fields if field.sheet == sheet]
        lines.append(f'    {sheet!r}: (')
        lines += [f'        {name},' for name in names]
        lines.append('    ),')
    lines.append('}')
    lines.append('BY_NAME: dict[str, Field] = {field.name: field for fields in COLUMNS.values() for field in fields}')
    lines.append('# Each coded text field\'s texts, in code order; a code shows CODES[name][code - CODE_BASES[name]].')
    lines.append('CODES: dict[str, tuple[str, ...]] = {')
    lines += [f'    {name!r}: {tuple(table)!r},' for name, table in tables.items()]
    lines.append('}')
    lines.append('# Each code table\'s base: the code of its first text (0 where the kernel numbers from 0).')
    lines.append('CODE_BASES: dict[str, int] = {')
    lines += [f'    {name!r}: {bases[name]!r},' for name in tables]
    lines.append('}')
    lines.append('# The staged fields, blank in every row, each with the task that will write it.')
    lines.append('STAGED: dict[str, str] = {')
    lines += [f'    {name!r}: {task!r},' for name, task in later.items()]
    lines.append('}')
    return '\n'.join(lines) + '\n'


def emit_vba(fields: Sequence[Field], tables: Mapping[str, Sequence[str]] | None = None, *,
             path: Path = REGISTRY) -> str:
    """Return the source of the VBA module ``EngineLedgerFields``: field columns, code tables and the staged cells.

    A constant has the same name as in Python. A code table is one text constant,
    ``<FIELD>_CODES``, its texts in code order joined by ``|`` (no text holds one), and its
    base ``<FIELD>_CODE_BASE``, the code of the first text (a writer shows text
    ``code - base`` of the split list). ``EngineLedgerFields_BlankStaged`` sets the staged cells of
    the release sheets to blank in one row; a row of the engine sheets starts blank. The engine
    package and the parity profile use this same source.
    """
    tables = codes(path) if tables is None else tables
    bases = code_bases(path)
    lines = [
        'Attribute VB_Name = "EngineLedgerFields"',
        'Option Explicit',
        '',
        "' Ledger field columns, written by tools/ledger_fields.py from contracts/ledger_fields.json.",
        "' Do not edit by hand.",
        f'Public Const LEDGER_HEADER_ROW As Long = {HEADER_ROW}',
        f'Public Const LEDGER_FIRST_ROW As Long = {FIRST_ROW}',
        f'Public Const LEDGER_LAST_ROW As Long = {LAST_ROW}',
    ]
    # Calc resolves numeric constants before cross-module references are available.
    # Emit the cumulative widths with the fields so the flattened layout has one owner.
    offset = 0
    for sheet, boundary in zip(SHEETS, ('FLOW_AT', 'CARE_AT', 'ROTH_AT', 'CHECKS_AT',
                                        'POLICY_AT', 'DETAIL_AT', 'LEDGER_WIDTH'), strict=True):
        offset += sum(field.sheet == sheet for field in fields)
        lines.append(f'Public Const {boundary} As Long = {offset}')
    for sheet in SHEETS:
        lines += ['', f"' {sheet}"]
        lines += [f'Public Const {constant(field.name)} As Long = {field.index}'
                  for field in fields if field.sheet == sheet]
    lines.extend(['', "' Comparison rows, repeated grid columns, then single-cell columns and rows."])
    for name, row in COMPARISON_ROWS.items():
        lines.append(f'Public Const LEDGER_CONVERSION_{name.upper()} As Long = {row}')
    for slot in comparison_fields(path):
        label = constant(slot.name)
        lines.append(f'Public Const {label} As Long = {column_index(slot.column)}')
        if slot.row:
            lines.append(f'Public Const {label}_ROW As Long = {slot.row}')
    if tables:
        lines += ['', "' Code tables: a coded field's texts in code order, joined by |; text (code - base) shows a code"]
    for name, table in tables.items():
        if any('|' in text or '"' in text for text in table):
            raise ValueError(f'A text of the code table {name} holds | or a quote.')
        lines.append(f'Public Const {constant(name)}_CODES As String = "{"|".join(table)}"')
        lines.append(f'Public Const {constant(name)}_CODE_BASE As Long = {bases.get(name, 1)}')
    starts = dict(zip(SHEETS[1:], ('FLOW_AT + ', 'CARE_AT + ', 'ROTH_AT + ', 'CHECKS_AT + '), strict=False))
    later = staged(path)
    lines += ['', "' Mark every staged field of a row as blank.",
              "' Rule: no rule writes a staged field yet, so its cell of a release sheet is blank, never zero.",
              "' Source: record:the-year-opening-in-vba", "' Python: risk_engine.ledger_view:_zeros",
              'Public Sub EngineLedgerFields_BlankStaged(ByVal r As Long, ByRef kinds() As Long)']
    lines += [f'    kinds(r, {starts.get(field.sheet, "")}{constant(field.name)}) = ENGINE_CELL_BLANK'
              for field in fields if field.sheet in RELEASE_SHEETS and field.name in later]
    lines.append('End Sub')
    return '\n'.join(lines) + '\n'


@cache
def _by_name(path: Path) -> Mapping[str, Field | ComparisonField]:
    """Load a registry file once and index its fields by name."""
    return {field.name: field for field in (*load(path), *comparison_fields(path))}


def ref(name: str, row: int, path: Path = REGISTRY) -> str:
    """Return the absolute cell reference of a field in a row, in the form ``Sheet!$I$6``."""
    if isinstance(row, bool) or not isinstance(row, int) or not HEADER_ROW <= row <= LAST_ROW:
        raise ValueError(f'Row {row!r} is outside the ledger rows {HEADER_ROW} to {LAST_ROW}.')
    fields = _by_name(path)
    if name not in fields:
        raise KeyError(f'{name!r} is not a ledger field in {path.name}.')
    field = fields[name]
    if isinstance(field, ComparisonField):
        allowed = (row == field.row if field.row else
                   HEADER_ROW <= row < COMPARISON_ROWS['blank_row'] or row == COMPARISON_ROWS['custom_row'])
        if not allowed:
            raise ValueError(f'{name} has no value in row {row}.')
        return f"'{COMPARISON}'!${field.column}${row}"
    return f'{field.sheet}!${field.column}${row}'


def header_problems(fields: Sequence[Field], rows: Mapping[str, Mapping[str, str]], *, v170: bool,
                    source: str, sheets: Sequence[str] = RELEASE_SHEETS, gone: Sequence[Retired] = ()) -> list[str]:
    """Name every difference between the registry and the header rows of one workbook.

    ``rows`` maps each sheet to its row-4 text by column letter. With ``v170`` the registry's
    ``v170_column`` is compared (fields added later are left out) together with the retired fields
    in ``gone``, otherwise its current ``column``. A header the registry lacks and a field the workbook lacks are both named,
    and so is a sheet of the registry that ``rows`` does not hold. Only ``sheets`` are
    compared: by default the release sheets, since no workbook holds the engine sheets before
    unit K-6c builds the candidate.
    """
    found = []
    for sheet in sheets:
        registered: dict[str, Field | Retired] = {(field.v170_column if v170 else field.column): field
                      for field in fields if field.sheet == sheet and (field.v170_column or not v170)}
        if v170:
            registered |= {item.v170_column: item for item in gone if item.sheet == sheet}
        if sheet not in rows:
            if registered:
                found.append(f'{source}: no {sheet} sheet for {len(registered)} registered fields')
            continue
        saved = rows[sheet]
        for column in sorted(set(registered) | set(saved), key=column_index):
            if column not in saved:
                found.append(f'{source}: {registered[column].name} has no header at {sheet}!{column}{HEADER_ROW}')
            elif column not in registered:
                found.append(f'{source}: {sheet}!{column}{HEADER_ROW} {saved[column]!r} is not in the registry')
            elif registered[column].header != saved[column]:
                found.append(f'{source}: {sheet}!{column}{HEADER_ROW} is {saved[column]!r}, '
                             f'not {registered[column].header!r} ({registered[column].name})')
    return found


def coordinate_census(root: Path = ROOT, *, pin: Path = CENSUS) -> dict[str, Any]:
    """Count the hand-written ledger coordinates in every text file under ``tools`` and ``tests``.

    The result holds the count for each file that has any, the total, and the files that could
    not be read as text, counted by suffix. The pin file itself, hidden folders and
    ``__pycache__`` are not read.
    """
    files: dict[str, int] = {}
    unread: Counter[str] = Counter()
    for folder in CENSUS_FOLDERS:
        for path in sorted((root / folder).rglob('*')):
            parts = path.relative_to(root).parts
            if not path.is_file() or path == pin or any(part.startswith('.') or part == '__pycache__' for part in parts):
                continue
            try:
                text = path.read_text(encoding='utf-8')
            except UnicodeDecodeError:
                unread[path.suffix or path.name] += 1
                continue
            count = sum(len(pattern.findall(text)) for pattern in _COORDINATES)
            if count:
                files['/'.join(parts)] = count
    return {'total': sum(files.values()), 'files_with_coordinates': len(files),
            'not_text_by_suffix': dict(sorted(unread.items())), 'files': files}


def census_allowance(pinned: Mapping[str, Any]) -> dict[str, int]:
    """Return the most coordinates each file may hold: its pinned count plus any rise given with a reason."""
    allowed = dict(pinned['files'])
    for name, rise in pinned['raised'].items():
        allowed[name] = allowed.get(name, 0) + rise['count']
    return allowed


def census_problems(found: Mapping[str, int], pinned: Mapping[str, Any]) -> list[str]:
    """Name every way the counted files break the ratchet; an empty list passes.

    A file's count may fall. A count above the file's allowance, a file that is not listed,
    and a rise with no reason or no whole count above zero are each a problem.
    """
    problems = [f'{name}: "raised" needs a whole count above zero and a reason'
                for name, rise in pinned['raised'].items()
                if type(rise.get('count')) is not int or rise['count'] < 1 or len(str(rise.get('reason', '')).strip()) < 20]
    allowed = census_allowance(pinned)
    for name, count in found.items():
        if name not in allowed:
            problems.append(f'{name}: {count} hand-written ledger coordinates in a file the census does not list')
        elif count > allowed[name]:
            problems.append(f'{name}: {count} hand-written ledger coordinates, {allowed[name]} allowed')
    return problems


def census_report(found: Mapping[str, Any], pinned: Mapping[str, Any]) -> str:
    """Describe the count: the totals, each file below its allowance, the files not read and every problem."""
    allowed = census_allowance(pinned)
    below = {name: (found['files'].get(name, 0), most) for name, most in allowed.items()
             if found['files'].get(name, 0) < most}
    lines = [f'{found["total"]} hand-written ledger coordinates in {found["files_with_coordinates"]} files; '
             f'{sum(allowed.values())} allowed, {sum(rise["count"] for rise in pinned["raised"].values())} of them raised '
             f'with a reason in {len(pinned["raised"])} files',
             f'not read as text, by suffix: {found["not_text_by_suffix"] or "none"}']
    lines += [f'below its allowance, which may be lowered: {name} has {count} of {most}'
              for name, (count, most) in below.items()]
    return '\n'.join(lines + census_problems(found['files'], pinned))


def stale(path: Path = REGISTRY, generated: Path = GENERATED) -> bool:
    """Say whether the committed constants differ from a fresh write of the registry."""
    return not generated.is_file() or generated.read_text(encoding='ascii') != _emit(
        load(path), codes(path), code_bases(path), staged(path))


def main(arguments: Sequence[str] | None = None) -> int:
    """Write the constants, or with ``--check`` fail when the committed file is stale.

    ``--vba`` prints the VBA module and ``--names`` the field names. ``--census`` counts the
    hand-written coordinates, prints the count against its pin file and fails when a file
    breaks the ratchet. None of the three writes a file: the pin is edited by hand.
    """
    chosen = list(sys.argv[1:] if arguments is None else arguments)
    if len(chosen) > 1 or (chosen and chosen[0] not in ('--check', '--vba', '--names', '--census')):
        print('usage: ledger_fields.py [--check | --vba | --names | --census]', file=sys.stderr)
        return 2
    fields = load(REGISTRY)
    if chosen == ['--census']:
        found, pinned = coordinate_census(), json.loads(CENSUS.read_text())
        print(census_report(found, pinned))
        detail = comparison_fields(REGISTRY)
        width = sum(slot.row == 0 for slot in detail)
        height = COMPARISON_ROWS['last_row'] - COMPARISON_ROWS['first_row'] + 1
        positions = width * (COMPARISON_ROWS['blank_row'] - COMPARISON_ROWS['first_row']) + len(detail)
        print(f'{COMPARISON}: {width * height} slots, {positions} field positions, '
              f'{width * height - positions} reserved blanks')
        return 1 if census_problems(found['files'], pinned) else 0
    if chosen == ['--vba']:
        print(emit_vba(fields, path=REGISTRY), end='')
    elif chosen == ['--names']:
        print('\n'.join(f'{field.name}\t{field.sheet}!{field.column}\t{field.header}' for field in fields))
        for field in comparison_fields(REGISTRY):
            print(f'{field.name}\t{COMPARISON}!{field.column}{field.row or ""}\t{field.header}')
    elif chosen == ['--check']:
        if stale(REGISTRY, GENERATED):
            print(f'{GENERATED} is stale: run python tools/ledger_fields.py', file=sys.stderr)
            return 1
        if not VBA_GENERATED.is_file() or VBA_GENERATED.read_bytes() != emit_vba(fields, path=REGISTRY).encode('ascii'):
            print(f'{VBA_GENERATED} is stale: run python tools/ledger_fields.py', file=sys.stderr)
            return 1
    else:
        python_source = _emit(fields, codes(REGISTRY), code_bases(REGISTRY), staged(REGISTRY))
        vba_source = emit_vba(fields, path=REGISTRY)
        GENERATED.write_text(python_source, encoding='ascii')
        VBA_GENERATED.write_text(vba_source, encoding='ascii')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
