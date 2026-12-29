"""Static cutover inventory. Keep every expanded formula and index its cross-sheet reads.

Worksheet edges are direct, including reads via defined names. AL3 and BB3 additionally
trace through the market helpers to the external input rectangles. No cached value is
used as a precedent. Unsupported or dynamic references stay visible in the preview.
"""

from __future__ import annotations

from collections.abc import Iterator
from io import BytesIO
import re

from lxml import etree
from openpyxl.formula.tokenizer import TokenizerError

from report_census import sheets_in
from workbook_formulas import Area, FormulaView, X, column_letter, references

TEXT = re.compile(r'"(?:[^"]|"")*"')
DYNAMIC = re.compile(r'\b(?:INDIRECT|OFFSET)\s*\(|#REF!', re.I)
AUXILIARY = {'f', 'formula', 'formula1', 'formula2', 'calculatedColumnFormula', 'totalsRowFormula'}


def rectangle(area: Area) -> str:
    """Keep whole ranges compact, including references to entire columns."""
    start = f'{area.sheet}!{column_letter(area.min_col)}{area.min_row}'
    return start if area.size == 1 else f'{start}:{column_letter(area.max_col)}{area.max_row}'


def extras(view: FormulaView) -> Iterator[tuple[str, str, str, str]]:
    """Read formulas outside ordinary cells, retaining the XML part and exact node location."""
    sheets = {part: sheet for sheet, part in view.parts.items()}
    for part in view.archive.namelist():
        if not part.startswith('xl/') or not part.endswith('.xml'):
            continue
        data = view.archive.read(part)
        sheet = sheets.get(part, '')
        if sheet and not re.search(rb'<(?:[\w.-]+:)?(?:formula[12]?|conditionalFormatting|dataValidation)\b', data):
            continue
        with BytesIO(data) as source:
            for _, node in etree.iterparse(source, events=('end',), huge_tree=True, resolve_entities=False,
                                           no_network=True):
                if node.tag == X + 'c':
                    node.clear()
                    continue
                if not node.text or not node.text.strip():
                    continue
                kind = etree.QName(node).localname
                if kind not in AUXILIARY or (node.tag == X + 'f' and node.getparent().tag == X + 'c'):
                    continue
                key = f'{part}:{node.getroottree().getpath(node)}'
                yield key, sheet, kind, node.text


def market_helpers(view: FormulaView, root: str, unresolved: dict[str, str]) -> dict[str, list[str]]:
    """Follow the exact helper chain until it crosses out of the sheet that holds the market controls."""
    sheet = 'Engine_State'
    pending = [root]
    result = {}
    if sheet not in view.parts:
        return result
    while pending:
        address = pending.pop()
        label = f'{sheet}!{address}'
        if label in result:
            continue
        formula = view.cell(sheet, address).formula
        result[label] = []
        if not formula:
            if address == root:
                unresolved[label] = 'Expected a market control formula.'
            continue
        try:
            for ref in references(formula, sheet, view):
                result[label].append(rectangle(ref))
                if ref.sheet == sheet:
                    if ref.size > 20000:
                        raise ValueError(f'Unbounded market helper range {rectangle(ref)}.')
                    pending.extend(ref.cells())
        except (ValueError, TokenizerError) as error:
            unresolved[label] = str(error)
    return result


def inventory_workbook(view: FormulaView) -> dict:
    """Index sources by destination without expanding a million large rectangles into individual cells."""
    local: dict[str, dict[str, str]] = {}
    for (sheet, name), formula in view.local_names.items():
        local.setdefault(sheet, {})[name] = formula
    names = {*view.names, *(name for _, name in view.local_names)}
    name_token = re.compile(r'(?<![\w.])(?:' + '|'.join(map(re.escape, sorted(names))) + r')(?![\w.])', re.I)
    sheets = {s.casefold(): s for s in view.sheetnames}
    unresolved: dict[str, str] = {}

    def targets(label: str, owner: str, formula: str, *, parse: bool = False) -> set[str]:
        """Resolve scopes with the workbook parser and retain explicit edges even on a rejected expression."""
        text = TEXT.sub('""', formula) if '"' in formula else formula
        found = sheets_in(text) if '!' in text else set()
        if parse or DYNAMIC.search(text) or (names and name_token.search(text)):
            try:
                found.update(ref.sheet for ref in references(formula.removeprefix('='), owner, view))
            except (ValueError, TokenizerError) as error:
                unresolved[label] = str(error)
        result = set()
        for name in sorted(found):
            if name.casefold() not in sheets:
                unresolved[label] = f'Unknown sheet or missing scope: {name!r}.'
            else:
                result.add(sheets[name.casefold()])
        return result

    cells = {}
    readers: dict[str, dict[str, list[str]]] = {}
    for sheet in view.sheetnames:
        for address, cell in view.sheet(sheet).items():
            if cell.formula is None:
                continue
            label = f'{sheet}!{address}'
            cells[label] = cell.formula
            for target in targets(label, sheet, cell.formula) - {sheet}:
                readers.setdefault(target, {}).setdefault(sheet, []).append(address)
    named = {}
    for scope, entries in [('', view.names), *local.items()]:
        for name, formula in entries.items():
            key = f'name:{scope}!{name}'
            named[key] = sorted(targets(key, scope, formula, parse=True))
    other = {key: dict(sheet=sheet, kind=kind, formula=formula, sheets=sorted(targets(key, sheet, formula, parse=True)))
             for key, sheet, kind, formula in extras(view)}
    graphs = {root: market_helpers(view, root, unresolved) for root in ('BB3', 'AL3')}
    return dict(formulas=cells, names=view.names, local_names=local, name_targets=named, readers=readers,
                other_formulas=other, market_helpers=graphs, unresolved=unresolved)
