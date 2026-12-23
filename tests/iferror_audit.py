"""Classify every ``IFERROR`` and ``IFNA`` of a saved workbook, without calculating it (cutover unit K9-7).

A call replaces an error with its second argument, the fallback. A fallback hides the error when it looks
like a result: a number, a cell, an expression, or a blank that something goes on to read. The rule gives
each call a class by the form of its fallback and by what reads its cell, never by a list of addresses:

- ``guard``: the fallback is ``FALSE()`` or ``TRUE()``. The call sits in a check, and an error is a failed check.
- ``text``: the fallback is a text that is not ``OK``, ``current``, empty or a number, in a status or label
  cell. Whatever compares the cell with the passing word fails closed.
- ``blank``: the fallback is ``""`` in a cell that no formula, defined name, conditional format, validation or
  chart reads. A defined name is a reader whether or not a formula uses it, because the engine reads its
  input ranges by name.
- ``sentinel``: the fallback is ``0`` in one of the cells of ``SENTINELS``, and every reader is one named there
  or makes the test named there. Zero is that cell's own "not ready" result.

Every other call is ``refused``, with the reason. Outside a cell (a conditional format, a validation, a
defined name, a chart or a table column) only a guard is admitted. A print area or print title is not a
reader: it prints the cell and computes nothing with it. ``Audit.print_names`` counts the names left out.
"""

from __future__ import annotations

from collections import Counter
from collections.abc import Iterator, Mapping
from dataclasses import dataclass
import re

from lxml import etree
from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import range_boundaries

from workbook_formulas import Area, FormulaView, X, address_of, column_letter, references

KEPT = ('guard', 'text', 'blank', 'sentinel')
REFUSED = 'refused'
# The words a check passes on. A fallback that reads as one of them would pass the check that reads the cell.
PASSING = ('ok', 'current')
# Each zero that means "not ready": the readers it may have by name, and the test any other reader must make.
# Engine_State!B4 counts the ready inputs, and the base status is "invalid" unless it is above 0.
# Path_Ledger!K4 is the number of pairs of the run, and the path selector's validation admits no code with 0.
# Income_Targeting!B6 is the position of the chosen conversion year; 0 is its own "no year chosen" result.
SENTINELS: Mapping[str, tuple[tuple[str, ...], str]] = {
    'Engine_State!B4': (('Engine_InputsReady',), 'AND(ISNUMBER(Engine_InputsReady),Engine_InputsReady>0)'),
    'Path_Ledger!K4': (('Path_Ledger!@validation',), ''),
    'Income_Targeting!B6': ((), '$B$6=0,'),
}
PRINT_NAMES = ('_xlnm.Print_Area', '_xlnm.Print_Titles')
_TOKEN = re.compile(r'''"(?:[^"]|"")*"|'(?:[^']|'')*'|(?<![\w.])(?:_xlfn\.)?(?:_xlws\.)?(?:IFERROR|IFNA)\s*\(|[(){},]''',
                    re.IGNORECASE)
_WORD = re.compile(r'IFERROR|IFNA', re.IGNORECASE)
_TEXT = re.compile(r'"(?:[^"]|"")*"')
_NUMBER = re.compile(r'[-+]?(?:\d+\.?\d*|\.\d+)(?:[Ee][-+]?\d+)?%?')
# The elements that hold a formula outside a worksheet cell, and what each is called here.
_HOLDERS = {'cfRule': 'format', 'dataValidation': 'validation', 'definedName': 'name',
            'calculatedColumnFormula': 'table', 'totalsRowFormula': 'table'}
_FORMULA_TAGS = ('f', 'formula', 'formula1', 'formula2', *_HOLDERS)
_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True)


@dataclass(frozen=True, slots=True)
class Call:
    """One call: where it is, its fallback, the class the rule gave it and, when refused, why."""

    where: str
    sheet: str
    kind: str
    fallback: str
    verdict: str
    reason: str = ''


@dataclass(frozen=True, slots=True)
class Audit:
    """Every call of a workbook with its class, the readers of each cell that holds one, and the print names left out."""

    calls: tuple[Call, ...]
    readers: Mapping[str, tuple[str, ...]]
    print_names: int

    @property
    def refused(self) -> list[Call]:
        """The calls the rule refuses."""
        return [call for call in self.calls if call.verdict == REFUSED]

    def counts(self) -> Counter[tuple[str, str]]:
        """The calls in cells, counted by sheet and class."""
        return Counter((call.sheet, call.verdict) for call in self.calls if call.kind == 'cell')


def spans(formula: str) -> list[tuple[int, int, str, str]]:
    """Each call of a formula as (start, end, value, fallback), in the order the calls open, nested ones included."""
    found: list[tuple[int, int, str, str]] = []
    stack: list[tuple[int, int, int, int]] = []
    for token in _TOKEN.finditer(formula):
        item = token[0]
        if item.endswith('(') and len(item) > 1:
            stack.append((len(found), token.start(), token.end(), -1))
            found.append((token.start(), -1, '', ''))
        elif item in ('(', '{'):
            stack.append((-1, 0, 0, 0))
        elif item in (')', '}', ','):
            if not stack:
                raise ValueError(f'Unexpected {item}: {formula}')
            index, start, inside, comma = stack[-1]
            if item == ',':
                if index >= 0:
                    if comma != -1 or not formula[inside:token.start()].strip():
                        raise ValueError(f'A call needs a value and one fallback: {formula}')
                    stack[-1] = index, start, inside, token.start()
                continue
            stack.pop()
            if index >= 0:
                fallback = formula[comma + 1:token.start()].strip()
                if item != ')' or comma < 0 or not fallback:
                    raise ValueError(f'A call has no fallback: {formula}')
                found[index] = (start, token.end(), formula[inside:comma].strip(), fallback)
    if stack:
        raise ValueError(f'Unclosed expression: {formula}')
    return found


def calls(formula: str) -> list[str]:
    """The fallback of each ``IFERROR`` or ``IFNA`` of a formula, in the order the calls open."""
    return [fallback for _, _, _, fallback in spans(formula)]


def _outside(view: FormulaView) -> Iterator[tuple[str, str, str, str, etree._Element]]:
    """Each formula held outside a worksheet cell: its place, sheet, kind and text, and the element that holds it.

    An element this reader does not know is taken too when its text names one of the two functions (kind
    ``other``), so a call cannot sit in a part unseen. Saved values and texts (``v``, ``t``) are not formulas.
    """
    sheets = {part: name for name, part in view.parts.items()}
    for part in sorted(view.archive.namelist()):
        if not part.startswith('xl/') or not part.endswith('.xml'):
            continue
        for node in etree.fromstring(view.archive.read(part), _PARSER).iter():
            text = (node.text or '').strip()
            if not text or not isinstance(node.tag, str):
                continue
            tag = etree.QName(node).localname
            if tag in ('v', 't') or (part in sheets and node.tag == X + 'f' and node.getparent().tag == X + 'c'):
                continue
            if tag not in _FORMULA_TAGS and not _WORD.search(text):
                continue
            holder = next((item for item in (node, *node.iterancestors())
                           if isinstance(item.tag, str) and etree.QName(item).localname in _HOLDERS), node)
            kind = _HOLDERS.get(etree.QName(holder).localname, 'chart' if '/charts/' in part and tag == 'f' else 'other')
            sheet = sheets.get(part, '')
            if kind == 'name':
                local = node.get('localSheetId')
                yield node.get('name'), view.sheetnames[int(local)] if local is not None else '', kind, text, holder
            else:
                yield f'{sheet or part}!@{kind}', sheet, kind, text, holder


def inventory(view: FormulaView) -> list[tuple[str, str, str, str]]:
    """Every formula that holds a call, as (place, sheet, kind, text): cells first, then everything outside cells."""
    found: list[tuple[str, str, str, str]] = []
    for sheet in view.sheetnames:
        for address, cell in view.sheet(sheet).items():
            if cell.formula and calls(cell.formula):
                found.append((f'{sheet}!{address}', sheet, 'cell', cell.formula))
    found.extend((place, sheet, kind, text) for place, sheet, kind, text, _ in _outside(view) if calls(text))
    return found


def _areas(view: FormulaView, sheet: str, kind: str, text: str, holder: etree._Element) -> list[Area]:
    """The cells a formula outside a cell reads. A format or a validation reads from every cell of its range."""
    first = references(text, sheet or view.sheetnames[0], view)
    if kind not in ('format', 'validation'):
        return first
    ranges = holder.getparent().get('sqref') if kind == 'format' else holder.get('sqref')
    if not ranges:
        raise ValueError(f'A {kind} on {sheet} names no range, so the cells it reads are not known.')
    bounds = [range_boundaries(item) for item in ranges.split()]
    origin = f'{column_letter(min(item[0] for item in bounds))}{min(item[1] for item in bounds)}'
    corner = f'{column_letter(max(item[2] for item in bounds))}{max(item[3] for item in bounds)}'
    last = references(Translator('=' + text, origin=origin).translate_formula(dest=corner)[1:], sheet, view)
    # A relative part moves with the cell and an absolute part does not, so the two corners bound every cell's read.
    return [Area(one.sheet, min(one.min_col, two.min_col), min(one.min_row, two.min_row),
                 max(one.max_col, two.max_col), max(one.max_row, two.max_row)) for one, two in zip(first, last, strict=True)]


def readers(view: FormulaView) -> tuple[list[tuple[str, str, list[Area]]], int]:
    """Every reader as (place, text, cells read), and the number of print names left out.

    A reader is a cell formula, a defined name, a conditional format, a validation or a chart.
    """
    found: list[tuple[str, str, list[Area]]] = []
    for sheet in view.sheetnames:
        for address, cell in view.sheet(sheet).items():
            if cell.formula:
                found.append((f'{sheet}!{address}', cell.formula, references(cell.formula, sheet, view)))
    skipped = 0
    for place, sheet, kind, text, holder in _outside(view):
        if kind == 'name' and place in PRINT_NAMES:
            skipped += 1
        else:
            found.append((place, text, _areas(view, sheet, kind, text, holder)))
    return found, skipped


def read_by(found: list[tuple[str, str, list[Area]]], cells: set[str]) -> dict[str, dict[str, str]]:
    """For each of the given cells, the readers that read it with their texts, in order and once each."""
    wanted: dict[str, list[tuple[str, int, int]]] = {}
    for cell in cells:
        sheet, address = cell.rsplit('!', 1)
        wanted.setdefault(sheet.casefold(), []).append((cell, *address_of(address)))
    result: dict[str, dict[str, str]] = {cell: {} for cell in cells}
    for place, text, areas in found:
        for item in areas:
            for cell, column, row in wanted.get(item.sheet.casefold(), ()):
                if item.min_col <= column <= item.max_col and item.min_row <= row <= item.max_row and place != cell:
                    result[cell].setdefault(place, text)
    return result


def form(fallback: str) -> str:
    """The form of a fallback: ``logical``, ``blank``, ``text``, ``passing``, ``zero``, ``number`` or ``expression``."""
    if fallback.upper() in ('FALSE', 'FALSE()', 'TRUE', 'TRUE()'):
        return 'logical'
    if _TEXT.fullmatch(fallback):
        text = fallback[1:-1].strip()
        if not text:
            return 'blank' if fallback == '""' else 'passing'
        return 'passing' if text.casefold() in PASSING or _NUMBER.fullmatch(text) else 'text'
    if _NUMBER.fullmatch(fallback):
        return 'zero' if fallback == '0' else 'number'
    return 'expression'


def classify(view: FormulaView) -> Audit:
    """Give every call of the workbook its class by the rule, or refuse it with the reason."""
    holders = inventory(view)
    found, skipped = readers(view)
    reads = read_by(found, {place for place, _, kind, _ in holders if kind == 'cell'})
    result: list[Call] = []
    for place, sheet, kind, text in holders:
        by = reads.get(place, {})
        for fallback in calls(text):
            shape, verdict, reason = form(fallback), REFUSED, ''
            if shape == 'logical':
                verdict = 'guard'
            elif kind != 'cell':
                reason = f'only a logical fallback is admitted in a {kind}'
            elif shape == 'text':
                verdict = 'text'
            elif shape == 'blank':
                verdict, reason = ('blank', '') if not by else (REFUSED, 'a blank that ' + ', '.join(list(by)[:3]) + ' reads')
            elif shape == 'zero' and place in SENTINELS:
                named, test = SENTINELS[place]
                other = [reader for reader, held in by.items() if reader not in named and not (test and test in held)]
                verdict, reason = ('sentinel', '') if not other else (REFUSED, 'a zero that ' + ', '.join(other[:3]) + ' reads untested')
            else:
                reason = {'passing': 'a text that passes a check or reads as a number', 'blank': 'a blank',
                          'zero': 'a zero that is no named sentinel', 'number': 'a number',
                          'expression': 'a cell or an expression'}[shape]
            result.append(Call(place, sheet, kind, fallback, verdict, reason))
    return Audit(tuple(result), {place: tuple(by) for place, by in reads.items()}, skipped)
