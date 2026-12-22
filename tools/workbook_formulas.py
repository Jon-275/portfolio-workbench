"""Read a workbook's formula view and the references each formula makes, without a spreadsheet program.

The engine candidate's build tools (``engine_context.py``, ``report_census.py`` and
``engine_candidate.py``) need three things from a built ``.xlsx``: each cell's formula or
literal, the defined names, and the cells a formula reads. ``FormulaView`` loads one sheet
at a time, on first use, and expands shared formulas from their master, so every formula
cell has its own text. ``references`` splits a formula with openpyxl's tokenizer and gives
each range it names, with defined names resolved. A formula that names a reference only
when it is calculated (``INDIRECT``, ``OFFSET``) has no fixed precedents, so it is refused:
no closure or census may silently miss a precedent.
"""

from __future__ import annotations

from collections.abc import Iterator, Mapping
from dataclasses import dataclass
from pathlib import Path, PurePosixPath
import re
from zipfile import ZipFile

from lxml import etree
from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string, get_column_letter, range_boundaries

X = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
MAX_ROW, MAX_COLUMN = 1_048_576, 16_384
DYNAMIC = frozenset({'INDIRECT', 'OFFSET'})
_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True)
_SHEET_NAME = re.compile(r"^(?:'((?:[^']|'')+)'|([^'!]+))!(.+)$")

Value = float | int | str | bool | None


class FormulaError(ValueError):
    """A formula whose precedents cannot be known before it is calculated, or a reference that cannot be read."""


@dataclass(frozen=True, slots=True)
class Cell:
    """One cell of the formula view: its formula text without ``=``, or its literal, and the literal's kind.

    ``kind`` is ``'f'`` for a formula, ``'n'`` a number, ``'s'`` a text, ``'b'`` a logical
    value, ``'e'`` an error value and ``''`` an empty cell. ``value`` holds the saved result of a
    formula when the file has one.
    """

    formula: str | None
    value: Value
    kind: str

    @property
    def is_formula(self) -> bool:
        """Whether the cell holds a formula."""
        return self.formula is not None


EMPTY = Cell(None, None, '')


@dataclass(frozen=True, slots=True)
class Area:
    """A rectangle of one sheet, by 1-based bounds, inclusive."""

    sheet: str
    min_col: int
    min_row: int
    max_col: int
    max_row: int

    def __post_init__(self) -> None:
        """Reject unordered or off-sheet bounds before either size or iteration can hide a reference."""
        if not (1 <= self.min_col <= self.max_col <= MAX_COLUMN and 1 <= self.min_row <= self.max_row <= MAX_ROW):
            raise FormulaError(f'Invalid or reversed formula range: {self!r}.')

    def cells(self) -> Iterator[str]:
        """Each address of the rectangle, row by row."""
        for row in range(self.min_row, self.max_row + 1):
            for column in range(self.min_col, self.max_col + 1):
                yield f'{get_column_letter(column)}{row}'

    @property
    def size(self) -> int:
        """The number of cells."""
        return (self.max_col - self.min_col + 1) * (self.max_row - self.min_row + 1)


def quoted(sheet: str) -> str:
    """A sheet name as a formula writes it: quoted when it needs to be."""
    return sheet if re.fullmatch(r'[A-Za-z_][A-Za-z0-9_.]*', sheet) else "'" + sheet.replace("'", "''") + "'"


def split_reference(text: str, sheet: str) -> tuple[str, str]:
    """Split ``Sheet!A1:B2`` (quoted or not) into the sheet and the address; a bare address is on ``sheet``."""
    found = _SHEET_NAME.match(text)
    if found is None:
        return sheet, text
    return (found[1].replace("''", "'") if found[1] is not None else found[2]), found[3]


def area(text: str, sheet: str) -> Area:
    """Read one reference (a cell, a range, whole columns or whole rows) as an ``Area``."""
    owner, address = split_reference(text, sheet)
    plain = address.replace('$', '')
    if ':' in plain and all(part.isdigit() for part in plain.split(':')):
        first, last = (int(part) for part in plain.split(':'))
        return Area(owner, 1, first, MAX_COLUMN, last)
    if ':' in plain and all(part.isalpha() for part in plain.split(':')):
        first, last = (column_index_from_string(part) for part in plain.split(':'))
        return Area(owner, first, 1, last, MAX_ROW)
    min_col, min_row, max_col, max_row = range_boundaries(plain)
    if None in (min_col, min_row, max_col, max_row):
        raise FormulaError(f'Cannot read the reference {text!r} on {sheet}.')
    return Area(owner, min_col, min_row, max_col, max_row)


class FormulaView:
    """A workbook's cells as saved: formulas (shared ones expanded), literals and defined names.

    Sheets are read when first asked for. ``names`` maps a workbook-wide defined name to its
    text, and ``local_names`` maps ``(sheet, name)`` for a name scoped to one sheet.
    """

    def __init__(self, path: str | Path) -> None:
        """Open the package and read the sheet list, the shared texts and the defined names."""
        self.path = Path(path)
        self.archive = ZipFile(self.path)
        book = etree.fromstring(self.archive.read('xl/workbook.xml'), _PARSER)
        rels = etree.fromstring(self.archive.read('xl/_rels/workbook.xml.rels'), _PARSER)
        targets = {rel.get('Id'): rel.get('Target') for rel in rels}
        self.parts: dict[str, str] = {}
        for node in book.find(X + 'sheets'):
            target = targets[node.get(R + 'id')]
            self.parts[node.get('name')] = (target.lstrip('/') if target.startswith('/')
                                            else str(PurePosixPath('xl') / target))
        self.sheetnames = list(self.parts)
        self.names: dict[str, str] = {}
        self.local_names: dict[tuple[str, str], str] = {}
        defined = book.find(X + 'definedNames')
        for node in defined if defined is not None else ():
            local = node.get('localSheetId')
            if local is None:
                self.names[node.get('name')] = node.text or ''
            else:
                self.local_names[self.sheetnames[int(local)], node.get('name')] = node.text or ''
        self.strings: list[str] = []
        if 'xl/sharedStrings.xml' in self.archive.namelist():
            root = etree.fromstring(self.archive.read('xl/sharedStrings.xml'), _PARSER)
            self.strings = [''.join(item.itertext()) for item in root]
        self._sheets: dict[str, dict[str, Cell]] = {}

    def close(self) -> None:
        """Close the package."""
        self.archive.close()

    def __enter__(self) -> FormulaView:
        """Use the view in a ``with`` block."""
        return self

    def __exit__(self, *_: object) -> None:
        """Close the package at the end of the block."""
        self.close()

    def sheet(self, name: str) -> Mapping[str, Cell]:
        """Every saved cell of a sheet by address; a cell the file does not hold is absent."""
        if name not in self._sheets:
            if name not in self.parts:
                raise FormulaError(f'The workbook has no sheet {name!r}.')
            self._sheets[name] = self._read(name)
        return self._sheets[name]

    def cell(self, sheet: str, address: str) -> Cell:
        """One cell; an address the file does not hold is empty."""
        return self.sheet(sheet).get(address.replace('$', ''), EMPTY)

    def _read(self, name: str) -> dict[str, Cell]:
        """Read one worksheet part, expanding each shared formula from its master."""
        cells: dict[str, Cell] = {}
        masters: dict[str, tuple[str, str]] = {}
        with self.archive.open(self.parts[name]) as stream:
            for _, node in etree.iterparse(stream, events=('end',), tag=X + 'c', huge_tree=True,
                                           resolve_entities=False, no_network=True):
                address = node.get('r')
                kind = node.get('t', 'n')
                formula_node = node.find(X + 'f')
                raw = node.findtext(X + 'v')
                if kind == 's' and raw is not None:
                    value: Value = self.strings[int(raw)]
                elif kind == 'inlineStr':
                    inline = node.find(X + 'is')
                    value, kind = (''.join(inline.itertext()) if inline is not None else ''), 's'
                elif kind == 'str':
                    value, kind = raw or '', 's'
                elif kind == 'b':
                    value = raw == '1'
                elif kind == 'e':
                    value = raw
                elif raw is not None:
                    number = float(raw)
                    value = int(number) if number.is_integer() and 'E' not in raw.upper() and '.' not in raw else number
                else:
                    value, kind = None, ''
                formula = None
                if formula_node is not None:
                    text = formula_node.text
                    if formula_node.get('t') == 'shared':
                        index = formula_node.get('si')
                        if text:
                            masters[index] = (address, text)
                            formula = text
                        else:
                            origin, master = masters[index]
                            formula = Translator('=' + master, origin=origin).translate_formula(dest=address)[1:]
                    else:
                        formula = text or ''
                if formula is not None:
                    cells[address] = Cell(formula, value, 'f')
                elif kind or value is not None:
                    cells[address] = Cell(None, value, kind)
                node.clear()
        return cells

    def name_text(self, name: str, sheet: str) -> str | None:
        """The text of a defined name as seen from a sheet: the sheet's own name first, then the workbook's."""
        return self.local_names.get((sheet, name), self.names.get(name))


def references(formula: str, sheet: str, view: FormulaView | None = None) -> list[Area]:
    """Every range a formula reads, with defined names replaced by what they name.

    A name whose text is itself a formula (``INDEX(...)``, ``IF(...)``) gives the ranges that
    formula names. ``INDIRECT`` and ``OFFSET`` are refused, as is a name the view does not hold.
    """
    return _references(formula, sheet, view, frozenset())


def _references(formula: str, sheet: str, view: FormulaView | None,
                active: frozenset[tuple[str, str]]) -> list[Area]:
    """Only a name reached again on the active expansion path is circular."""
    found: list[Area] = []
    tokens = Tokenizer('=' + formula).items
    for token in tokens:
        if token.type == Token.FUNC and token.subtype == Token.OPEN:
            function = token.value[:-1].upper().removeprefix('_XLFN.').removeprefix('_XLWS.')
            if function in DYNAMIC:
                raise FormulaError(f'{sheet}: the formula {formula!r} uses {function}, whose precedents are not fixed.')
        if token.type == Token.OPERAND and token.subtype == Token.ERROR and token.value.upper() == '#REF!':
            raise FormulaError(f'{sheet}: the formula {formula!r} holds #REF!.')
        if token.type != Token.OPERAND or token.subtype != Token.RANGE:
            continue
        text = token.value
        owner, address = split_reference(text, sheet)
        plain = address.replace('$', '')
        if re.fullmatch(r'[A-Z]{1,3}[0-9]+(:[A-Z]{1,3}[0-9]+)?|[A-Z]{1,3}:[A-Z]{1,3}|[0-9]+:[0-9]+', plain):
            found.append(area(text, sheet))
            continue
        if plain.upper().startswith('#REF!') or '#REF!' in plain.upper():
            raise FormulaError(f'{sheet}: the formula {formula!r} holds #REF!.')
        if view is None:
            raise FormulaError(f'{sheet}: the formula {formula!r} names {text!r}, and no workbook was given to resolve it.')
        named = view.name_text(plain, owner)
        if named is None:
            raise FormulaError(f'{sheet}: the formula {formula!r} names {text!r}, which the workbook does not define.')
        key = (owner, plain)
        if key in active:
            raise FormulaError(f'{owner}: circular defined name {plain!r}.')
        found.extend(_references(named, owner, view, active | {key}))
    return found


def sheets_named(formula: str, sheet: str, view: FormulaView | None = None) -> set[str]:
    """The sheets a formula reads, without listing the cells."""
    return {item.sheet for item in references(formula, sheet, view)}


def column_letter(index: int) -> str:
    """A column's letters from its 1-based index."""
    return get_column_letter(index)


def address_of(address: str) -> tuple[int, int]:
    """A cell address as ``(column, row)``, both from 1."""
    column, row = coordinate_from_string(address.replace('$', ''))
    return column_index_from_string(column), row
