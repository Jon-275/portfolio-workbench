"""Classify every ``IFERROR`` and ``IFNA`` of a saved workbook, without calculating it (cutover unit K9-7).

A call replaces an error with its second argument, the fallback. A fallback hides the error when it looks
like a result: a number, a cell, an expression, or a blank or a text that something goes on to compute with.
The rule gives each call a class by the form of its fallback, by where the call stands in its formula and by
what reads its cell, never by a list of addresses:

- ``guard``: the fallback is ``FALSE()`` or ``TRUE()`` and the call stands where a logical value is tested:
  as an argument of ``AND``, ``OR``, ``NOT`` or ``XOR``, as the condition of an ``IF``, or as the whole of a
  conditional format or a validation. A call that is the whole value of its cell (brackets, an outer call
  and the branches of an ``IF`` pass a value through) is a guard when every formula that reads the cell
  tests it the same way: in one of those places, compared with ``TRUE`` or ``FALSE``, or counted by
  ``COUNTIF(range,TRUE)``. A defined name that is only the cell passes it on to the formulas that use the name.
- ``text``: the fallback is a text that is not ``OK``, ``current`` or empty and does not read as a logical
  value or a number, in a cell that no formula adds up or computes with.
- ``blank``: the fallback is ``""`` in a cell that no formula, defined name, conditional format, validation or
  chart reads.
- ``sentinel``: the fallback is ``0`` in one of the cells of ``SENTINELS``. Each reader is one named there, or
  every reference it makes to the cell lies in an ``IF`` whose condition is the test named there: in the
  condition itself or in the branch taken when the test is false.

Every other call is ``refused``, with the reason. Outside a cell (a conditional format, a validation, a
defined name, a chart or a table column) only a guard is admitted.

What the rule does not establish:

- Which way a guard fails. ``IF(IFERROR(x,TRUE()),"OK","Check")`` is a guard that passes on an error. The
  phase test pins the number of ``FALSE()`` and of ``TRUE()`` fallbacks by sheet, so a changed one shows.
- That a text is compared with the passing word. A text that is only shown, joined or looked up stays.
  A month name or another text that a spreadsheet reads as a date is not recognised as a number.
- What the engine's code does with a cell. A defined name is a reader of a blank whether or not a formula
  uses it, because the engine reads most of its inputs through names. It also loads some blocks by sheet and
  address, and two of them hold cells this rule keeps: ``Plan Inputs!A1:F139`` holds the seven blanks, and
  ``Income_Targeting!B5:B36`` holds the zero at ``B6``. The phase test reads the engine's sources and holds
  that it uses neither those blanks nor that zero from a loaded block.
- A reference this reader cannot follow. ``OFFSET`` and ``INDIRECT`` are refused by ``workbook_formulas``; a
  reference across several sheets or to another workbook is refused here.

A print area or a print title is a reader only of the cells its formula computes with (those inside a
function); the ranges it prints are not read. ``Audit.print_names`` counts those names.

The build moves whole arguments of a formula over 800 characters to helper cells of the same sheet
(``formula_split``, cutover unit K9-6). A call is judged in the formula its generator wrote: ``whole`` puts
each helper's text back where its formula reads it and leaves the helper cell out, so a call that sits in a
helper cell is counted once, at the cell the formula belongs to, and stands where it stood before the split.
"""

from __future__ import annotations

from collections import Counter
from collections.abc import Iterator, Mapping
from dataclasses import dataclass
import re

from lxml import etree
from openpyxl.formula.tokenizer import Token, Tokenizer, TokenizerError
from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import range_boundaries

import engine_candidate
import formula_split
from workbook_formulas import Area, FormulaView, X, address_of, column_letter, references

KEPT = ('guard', 'text', 'blank', 'sentinel')
REFUSED = 'refused'
# The words a check passes on. A fallback that reads as one of them would pass the check that reads the cell.
PASSING = ('ok', 'current')
# The functions that test their arguments as logical values, and those that add up or rank numbers and leave
# a text in a range out without an error.
CHECKS = ('AND', 'OR', 'NOT', 'XOR')
AGGREGATES = ('SUM', 'SUMPRODUCT', 'SUMIF', 'SUMIFS', 'SUMSQ', 'PRODUCT', 'AVERAGE', 'AVERAGEIF', 'AVERAGEIFS',
              'MIN', 'MAX', 'MEDIAN', 'LARGE', 'SMALL', 'COUNT', 'NPV', 'IRR', 'SUBTOTAL', 'AGGREGATE')
ARITHMETIC = ('+', '-', '*', '/', '^', '%')
CALLS = ('IFERROR', 'IFNA')
# Each zero that means "not ready": the readers it may have by name, and the conditions (written without
# spaces) under which any other reader may refer to it.
# Engine_State!B4 counts the ready inputs. The base status is "invalid" unless it is a number above 0, and the
# engine reads it through its name and refuses 0.
# Path_Ledger!K4 is the number of pairs of the run, and the path selector's validation admits no code with 0.
# Income_Targeting!B6 is the position of the chosen conversion year; 0 is its own "no year chosen" result.
SENTINELS: Mapping[str, tuple[tuple[str, ...], tuple[str, ...]]] = {
    'Engine_State!B4': (('Engine_InputsReady',), ('NOT(AND(ISNUMBER(Engine_InputsReady),Engine_InputsReady>0))',)),
    'Path_Ledger!K4': (('Path_Ledger!@validation',), ()),
    'Income_Targeting!B6': ((), ('$B$6=0', 'Income_Targeting!$B$6=0')),
}
PRINT_NAMES = ('_xlnm.Print_Area', '_xlnm.Print_Titles')
_TOKEN = re.compile(r'''"(?:[^"]|"")*"|'(?:[^']|'')*'|(?<![\w.])(?:_xlfn\.)?(?:_xlws\.)?(?:IFERROR|IFNA)\s*\(|[(){},]''',
                    re.IGNORECASE)
_WORD = re.compile(r'IFERROR|IFNA', re.IGNORECASE)
_TEXT = re.compile(r'"(?:[^"]|"")*"')
_NUMBER = re.compile(r'[-+]?(?:\d+\.?\d*|\.\d+)(?:[Ee][-+]?\d+)?%?')
# A text a spreadsheet reads as a number: digits with separators, a sign, a currency, a percent, a fraction,
# an exponent, a date or a time written in digits.
_NUMERIC_TEXT = re.compile(r'[\s\d.,/%$€£()+\-:eE]*\d[\s\d.,/%$€£()+\-:eE]*')
# The elements that hold a formula outside a worksheet cell, and what each is called here.
_HOLDERS = {'cfRule': 'format', 'dataValidation': 'validation', 'definedName': 'name',
            'calculatedColumnFormula': 'table', 'totalsRowFormula': 'table'}
_FORMULA_TAGS = ('f', 'formula', 'formula1', 'formula2', *_HOLDERS)
# A range that ends at a function's result, as it is written.
_JOINED = re.compile(r':\s*(?:_xlfn\.)?(?:_xlws\.)?[A-Za-z][\w.]*\(')
_OPENERS = {Token.FUNC: 'function', Token.PAREN: 'bracket', Token.ARRAY: 'array'}
_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True)


@dataclass(frozen=True, slots=True)
class Node:
    """One piece of a formula: a function with its arguments, a bracket, an array, an operand or an operator."""

    kind: str
    text: str
    subtype: str = ''
    parts: tuple[tuple[Node, ...], ...] = ()

    @property
    def name(self) -> str:
        """A function's name in capitals, without the prefix a newer function is saved with."""
        return self.text.upper().removeprefix('_XLFN.').removeprefix('_XLWS.')


# One step up from a piece: the function or bracket that holds it, which argument, and the pieces beside that holder.
Step = tuple[Node, int, tuple[Node, ...]]
# A piece where it stands: the piece, the steps down to it from the whole formula, and the pieces beside it.
Found = tuple[Node, tuple[Step, ...], tuple[Node, ...]]


@dataclass(frozen=True, slots=True)
class Reader:
    """A formula that reads cells: where it is, the sheet its references start from, its kind, text and cells.

    ``span`` is the first and the last cell of the range a conditional format or a validation applies to.
    """

    place: str
    sheet: str
    kind: str
    text: str
    areas: tuple[Area, ...]
    span: tuple[str, str] | None = None


@dataclass(frozen=True, slots=True)
class Call:
    """One call: where it is, its fallback, the class the rule gave it and, when refused, why.

    ``stands`` says where the value of the call ends up in its formula: ``check``, ``whole`` or a few words.
    """

    where: str
    sheet: str
    kind: str
    fallback: str
    verdict: str
    reason: str = ''
    stands: str = ''


@dataclass(frozen=True, slots=True)
class Audit:
    """Every call of a workbook with its class, and what the rule read to decide.

    ``readers`` names the readers of each cell that holds a call. ``uses`` gives, for each sentinel, the
    number of references each reader makes to it. ``print_names`` counts the print areas and print titles.
    """

    calls: tuple[Call, ...]
    readers: Mapping[str, tuple[str, ...]]
    uses: Mapping[str, Mapping[str, int]]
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


def tree(formula: str) -> tuple[Node, ...]:
    """A formula as its pieces in order, each function, bracket and array holding the pieces of its arguments.

    Spaces are left out. A range that ends at a function's result (``A1:INDEX(...)``) is its start, the range
    operator and the function.
    """
    try:
        tokens = Tokenizer('=' + formula).items
    except (TokenizerError, IndexError) as error:
        raise ValueError(f'Cannot read the formula {formula!r}: {error}') from None
    opened: list[tuple[str, str]] = []
    levels: list[list[list[Node]]] = [[[]]]
    for token in tokens:
        if token.subtype == Token.OPEN:
            kind = _OPENERS[token.type]
            name = token.value[:-1].strip() if kind == 'function' else ''
            if ':' in name:
                start, _, name = name.rpartition(':')
                if start:
                    levels[-1][-1].append(Node('operand', start, Token.RANGE))
                levels[-1][-1].append(Node('operator', ':', Token.OP_IN))
            opened.append((kind, name))
            levels.append([[]])
        elif token.subtype == Token.CLOSE:
            if not opened:
                raise ValueError(f'Unexpected {token.value}: {formula}')
            kind, name = opened.pop()
            parts = levels.pop()
            levels[-1][-1].append(Node(kind, name, '', tuple(tuple(part) for part in parts)))
        elif token.type == Token.SEP:
            levels[-1].append([])
        elif token.type == Token.OPERAND:
            levels[-1][-1].append(Node('operand', token.value, token.subtype))
        elif token.type in (Token.OP_IN, Token.OP_PRE, Token.OP_POST):
            levels[-1][-1].append(Node('operator', token.value, token.type))
        elif token.type != Token.WSPACE:
            raise ValueError(f'Cannot read {token.value!r} in the formula {formula!r}.')
    if opened or len(levels) != 1 or len(levels[0]) != 1:
        raise ValueError(f'Unclosed expression: {formula}')
    return tuple(levels[0][0])


def walk(items: tuple[Node, ...], path: tuple[Step, ...] = ()) -> Iterator[Found]:
    """Every piece of a formula in the order it is written, with the steps down to it and the pieces beside it."""
    for node in items:
        yield node, path, items
        for index, part in enumerate(node.parts):
            yield from walk(part, (*path, (node, index, items)))


def render(items: tuple[Node, ...]) -> str:
    """Pieces written back as formula text without spaces. The rows of an array are joined like its items."""
    brackets = {'function': '()', 'bracket': '()', 'array': '{}'}
    text = []
    for node in items:
        if node.parts:
            opening, closing = brackets[node.kind]
            text.append(node.text + opening + ','.join(render(part) for part in node.parts) + closing)
        else:
            text.append(node.text)
    return ''.join(text)


def _logical(node: Node) -> bool:
    """Whether a piece is ``TRUE`` or ``FALSE``, written as a word or as a function."""
    if node.kind == 'operand':
        return node.subtype == Token.LOGICAL
    return node.kind == 'function' and node.name in ('TRUE', 'FALSE') and not any(node.parts)


def _checked(parent: Node, index: int) -> bool:
    """Whether a function tests this argument as a logical value."""
    return parent.kind == 'function' and (parent.name in CHECKS or (parent.name == 'IF' and index == 0))


def stands(path: tuple[Step, ...], items: tuple[Node, ...]) -> str:
    """Where the value of a call ends up in its formula: ``check``, ``whole``, or a few words on where else.

    Brackets, the value of an outer call and the two branches of an ``IF`` pass a value through unchanged.
    """
    while path and len(items) == 1:
        parent, index, outer = path[-1]
        through = parent.kind == 'bracket' or (parent.kind == 'function' and (
            (parent.name in CALLS and index == 0) or (parent.name == 'IF' and index in (1, 2))))
        if not through:
            break
        path, items = path[:-1], outer
    if len(items) != 1:
        return 'part of an expression'
    if not path:
        return 'whole'
    parent, index, _ = path[-1]
    if _checked(parent, index):
        return 'check'
    return f'an argument of {parent.name}' if parent.kind == 'function' else 'an item of an array'


def tests_logical(reader: Reader, found: Found) -> bool:
    """Whether a reference is read as a logical value: tested, compared with a logical, or counted as one."""
    _, path, items = found
    while path and len(items) == 1 and path[-1][0].kind == 'bracket':
        path, items = path[:-1], path[-1][2]
    if len(items) == 3 and items[1].kind == 'operator' and items[1].text in ('=', '<>'):
        return _logical(items[0]) or _logical(items[2])
    if len(items) != 1:
        return False
    if not path:
        return reader.kind == 'name'
    parent, index, _ = path[-1]
    counted = (parent.kind == 'function' and parent.name == 'COUNTIF' and index == 0 and len(parent.parts) == 2
               and len(parent.parts[1]) == 1 and _logical(parent.parts[1][0]))
    return _checked(parent, index) or counted


def computes(found: Found) -> str:
    """How a formula computes with a reference: ``computes with`` it, ``adds up`` its range, or not at all."""
    _, path, items = found
    while True:
        if any(item.kind == 'operator' and item.text in ARITHMETIC for item in items):
            return 'computes with'
        if not path:
            return ''
        parent, _, items = path[-1]
        if parent.kind != 'bracket':
            return 'adds up' if parent.kind == 'function' and parent.name in AGGREGATES else ''
        path = path[:-1]


def tested(found: Found, conditions: tuple[str, ...]) -> bool:
    """Whether a reference lies in an ``IF`` with one of the conditions: in the condition or in the branch for false."""
    _, path, _ = found
    return any(parent.kind == 'function' and parent.name == 'IF' and index in (0, 2) and render(parent.parts[0]) in conditions
               for parent, index, _ in path)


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


def whole(view: FormulaView) -> tuple[dict[str, str], frozenset[str]]:
    """Each formula cell's text by its place, as its generator wrote it, and the helper cells put back to get it.

    A helper cell of a long formula is left out of the texts: its text stands in the formula that reads it.
    A helper that stands where the build puts none stops the audit (``formula_split`` refuses it), and so does
    a helper that is not put back into exactly one formula, since its calls would be missed or counted twice.
    """
    texts: dict[str, str] = {}
    helpers: set[str] = set()
    for sheet in view.sheetnames:
        held = {address: cell.formula for address, cell in view.sheet(sheet).items() if cell.formula}
        is_formula = engine_candidate.holds_formula(view, sheet)
        put: dict[str, set[str]] = {}
        for address, text in held.items():
            asked = put.setdefault(address, set())

            def formula_at(cell: str, asked: set[str] = asked) -> str | None:
                """A helper cell's formula, noted as put back."""
                if cell in held:
                    asked.add(cell)
                return held.get(cell)

            try:
                texts[f'{sheet}!{address}'] = formula_split.whole(text, sheet, formula_at, is_formula=is_formula)
            except formula_split.SplitError as error:
                raise ValueError(f'{sheet}!{address}: {error}') from None
        inside = set().union(*put.values())
        owners = Counter(cell for address, asked in put.items() if address not in inside for cell in asked)
        for cell in sorted(inside):
            if owners[cell] != 1:
                raise ValueError(f'{sheet}!{cell} is a helper cell put back into {owners[cell]} formulas, not into one.')
            del texts[f'{sheet}!{cell}']
            helpers.add(f'{sheet}!{cell}')
    return texts, frozenset(helpers)


def inventory(view: FormulaView) -> list[tuple[str, str, str, str]]:
    """Every formula that holds a call, as (place, sheet, kind, text): cells first, then everything outside cells.

    A cell's text is its whole formula (``whole``), so a call in a helper cell is listed with its formula's cell.
    """
    found = [(place, place.rsplit('!', 1)[0], 'cell', text) for place, text in whole(view)[0].items() if calls(text)]
    found.extend((place, sheet, kind, text) for place, sheet, kind, text, _ in _outside(view) if calls(text))
    return found


def _span(sheet: str, kind: str, holder: etree._Element) -> tuple[str, str] | None:
    """The first and the last cell of the range a conditional format or a validation applies to."""
    if kind not in ('format', 'validation'):
        return None
    ranges = holder.getparent().get('sqref') if kind == 'format' else holder.get('sqref')
    if not ranges:
        raise ValueError(f'A {kind} on {sheet} names no range, so the cells it reads are not known.')
    bounds = [range_boundaries(item) for item in ranges.split()]
    return (f'{column_letter(min(item[0] for item in bounds))}{min(item[1] for item in bounds)}',
            f'{column_letter(max(item[2] for item in bounds))}{max(item[3] for item in bounds)}')


def _reads(view: FormulaView, sheet: str, text: str) -> list[Area]:
    """The cells a formula text names, the start of a range that ends at a function's result included.

    The tokenizer joins that start to the function's name (``A1:INDEX(``), so ``references`` does not give it.
    """
    found = references(text, sheet, view)
    if _JOINED.search(text):
        for node, _, items in walk(tree(text)):
            after = items[[id(item) for item in items].index(id(node)) + 1:][:1]
            if node.kind == 'operand' and node.subtype == Token.RANGE and after and after[0].kind == 'operator' and after[0].text == ':':
                found.extend(references(node.text, sheet, view))
    return found


def _areas(view: FormulaView, sheet: str, text: str, span: tuple[str, str] | None) -> list[Area]:
    """The cells a formula text reads. A format or a validation reads from every cell of its range."""
    first = _reads(view, sheet, text)
    if span is None:
        return first
    last = _reads(view, sheet, Translator('=' + text, origin=span[0]).translate_formula(dest=span[1])[1:])
    # A relative part moves with the cell and an absolute part does not, so the two corners bound every cell's read.
    return [Area(one.sheet, min(one.min_col, two.min_col), min(one.min_row, two.min_row),
                 max(one.max_col, two.max_col), max(one.max_row, two.max_row)) for one, two in zip(first, last, strict=True)]


def _computed(text: str) -> str:
    """The parts of a print name's formula that it computes with: the functions, without the ranges it prints."""
    return '+'.join(render((node,)) for node, path, _ in walk(tree(text)) if node.kind == 'function' and not path)


def readers(view: FormulaView) -> tuple[list[Reader], int]:
    """Every reader, and the number of print names.

    A reader is a cell formula, a defined name, a conditional format, a validation or a chart. A print name
    reads only what its functions compute with. A reference to something that is no sheet of the workbook
    (a run of sheets, another workbook) is refused, because the cells it reads are not followed.

    A cell reads what its whole formula reads (``whole``). A helper cell of a long formula is no reader of
    its own, and nothing but its formula may read it: any other reader of a helper stops the audit.
    """
    found: list[Reader] = []
    texts, helpers = whole(view)
    for place, text in texts.items():
        sheet = place.rsplit('!', 1)[0]
        found.append(Reader(place, sheet, 'cell', text, tuple(_reads(view, sheet, text))))
    printed = 0
    for place, sheet, kind, text, holder in _outside(view):
        home = sheet or view.sheetnames[0]
        if kind == 'name' and place in PRINT_NAMES:
            printed += 1
            text = _computed(text)
            if not text:
                continue
        span = _span(sheet, kind, holder)
        found.append(Reader(place, home, kind, text, tuple(_areas(view, home, text, span)), span))
    known = {sheet.casefold() for sheet in view.sheetnames}
    for reader in found:
        for area in reader.areas:
            if area.sheet.casefold() not in known:
                raise ValueError(f'{reader.place} refers to {area.sheet!r}, which is no sheet of the workbook: '
                                 'a reference across sheets or to another workbook is not followed.')
    for cell, by in read_by(found, set(helpers)).items():
        if by:
            raise ValueError(f'{cell} is a helper cell of a long formula, and {_some(list(by))} reads it too.')
    return found, printed


def read_by(found: list[Reader], cells: set[str]) -> dict[str, dict[str, Reader]]:
    """For each of the given cells, the readers that read it, in order and once each."""
    wanted: dict[str, list[tuple[str, int, int]]] = {}
    for cell in cells:
        sheet, address = cell.rsplit('!', 1)
        wanted.setdefault(sheet.casefold(), []).append((cell, *address_of(address)))
    result: dict[str, dict[str, Reader]] = {cell: {} for cell in cells}
    for reader in found:
        for item in reader.areas:
            for cell, column, row in wanted.get(item.sheet.casefold(), ()):
                if item.min_col <= column <= item.max_col and item.min_row <= row <= item.max_row and reader.place != cell:
                    result[cell].setdefault(reader.place, reader)
    return result


def mentions(view: FormulaView, reader: Reader, cell: str) -> list[Found]:
    """Each reference of a reader that reads the cell, where it stands in the reader's formula.

    A defined name counts where the formula uses it. A reader that reads the cell must refer to it somewhere.
    """
    sheet, address = cell.rsplit('!', 1)
    column, row = address_of(address)
    found = [(node, path, items) for node, path, items in walk(tree(reader.text))
             if node.kind == 'operand' and node.subtype == Token.RANGE
             and any(area.sheet.casefold() == sheet.casefold() and area.min_col <= column <= area.max_col
                     and area.min_row <= row <= area.max_row for area in _areas(view, reader.sheet, node.text, reader.span))]
    if not found:
        raise ValueError(f'{reader.place} reads {cell}, and no reference of its formula was found to do so.')
    return found


def form(fallback: str) -> str:
    """The form of a fallback: ``logical``, ``blank``, ``text``, ``passing``, ``valued``, ``zero``, ``number`` or ``expression``."""
    if fallback.upper() in ('FALSE', 'FALSE()', 'TRUE', 'TRUE()'):
        return 'logical'
    if _TEXT.fullmatch(fallback):
        text = fallback[1:-1].strip()
        if not text:
            return 'blank' if fallback == '""' else 'passing'
        if text.casefold() in PASSING:
            return 'passing'
        return 'valued' if text.casefold() in ('true', 'false') or _NUMERIC_TEXT.fullmatch(text) else 'text'
    if _NUMBER.fullmatch(fallback):
        return 'zero' if fallback == '0' else 'number'
    return 'expression'


def _some(places: list[str]) -> str:
    """The first few places of a list, for a reason."""
    return ', '.join(places[:3])


def _guard(view: FormulaView, place: str, kind: str, where: str, by: Mapping[str, Reader]) -> str:
    """Why a logical fallback is no guard, or nothing when it is one."""
    if where == 'check':
        return ''
    if where != 'whole':
        return f'a logical value that is {where}, not in a check'
    if kind in ('format', 'validation'):
        return ''
    if kind != 'cell':
        return f'a logical value that is the whole of a {kind}'
    loose = [reader.place for reader in by.values()
             if not all(tests_logical(reader, found) for found in mentions(view, reader, place))]
    return f'a logical value that {_some(loose)} reads without testing it' if loose else ''


def _judge(view: FormulaView, place: str, kind: str, fallback: str, where: str,
           by: Mapping[str, Reader]) -> tuple[str, str]:
    """The class of one call and, when it is refused, the reason."""
    shape = form(fallback)
    if shape == 'logical':
        reason = _guard(view, place, kind, where, by)
        return (REFUSED, reason) if reason else ('guard', '')
    if kind != 'cell':
        return REFUSED, f'only a logical fallback is admitted in a {kind}'
    if shape == 'text':
        used = [f'{reader.place} {how}' for reader in by.values()
                for how in sorted({computes(found) for found in mentions(view, reader, place)} - {''})]
        return (REFUSED, f'a text that {_some(used)}') if used else ('text', '')
    if shape == 'blank' and not by:
        return 'blank', ''
    if shape == 'blank':
        return REFUSED, f'a blank that {_some(list(by))} reads'
    if shape == 'zero' and place in SENTINELS:
        named, conditions = SENTINELS[place]
        loose = [reader.place for reader in by.values() if reader.place not in named
                 and not all(tested(found, conditions) for found in mentions(view, reader, place))]
        return (REFUSED, f'a zero that {_some(loose)} reads untested') if loose else ('sentinel', '')
    return REFUSED, {'passing': 'a text that passes a check', 'valued': 'a text that reads as a logical value or a number',
                     'zero': 'a zero that is no named sentinel', 'number': 'a number',
                     'expression': 'a cell or an expression'}[shape]


def classify(view: FormulaView) -> Audit:
    """Give every call of the workbook its class by the rule, or refuse it with the reason."""
    holders = inventory(view)
    found, printed = readers(view)
    reads = read_by(found, {place for place, _, kind, _ in holders if kind == 'cell'})
    result: list[Call] = []
    for place, sheet, kind, text in holders:
        by = reads.get(place, {})
        nodes = [(path, items) for node, path, items in walk(tree(text)) if node.kind == 'function' and node.name in CALLS]
        fallbacks = calls(text)
        # The two readers of a formula must agree on its calls, or a call would be judged where it does not stand.
        if len(nodes) != len(fallbacks):
            raise ValueError(f'{place}: the calls of the formula could not be placed: {text}')
        for (path, items), fallback in zip(nodes, fallbacks, strict=True):
            where = stands(path, items)
            verdict, reason = _judge(view, place, kind, fallback, where, by)
            result.append(Call(place, sheet, kind, fallback, verdict, reason, where))
    uses = {cell: {reader.place: len(mentions(view, reader, cell)) for reader in reads[cell].values()}
            for cell in SENTINELS if cell in reads}
    return Audit(tuple(result), {place: tuple(by) for place, by in reads.items()}, uses, printed)
