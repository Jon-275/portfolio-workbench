"""Write selected literals and calculated formula caches without resaving workbook objects.

Every number goes through ``cell_numbers.CellNumbers``: -0 is written as 0 (counted and
named) and a subnormal value is refused, naming the cell, before any file is written.
"""
from __future__ import annotations

from collections.abc import Collection, Mapping
from dataclasses import dataclass, field
from hashlib import sha256
from io import BytesIO
import re
from tempfile import TemporaryDirectory
from xml.parsers.expat import ParserCreate

from openpyxl.utils.cell import range_boundaries
from typing import Any

import input_order
from cell_numbers import CellNumbers
from workbook_formulas import FormulaView

from math import isfinite
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED

from lxml import etree as E
from openpyxl.utils.cell import coordinate_from_string,column_index_from_string,get_column_letter

X='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'


def _read_xml_part(archive, part, *, worksheet=False):
    parser = E.XMLParser(resolve_entities=False, load_dtd=False, no_network=True, huge_tree=worksheet)
    with archive.open(part) as stream:
        return E.parse(stream, parser).getroot()


def sheet_parts(archive):
    book=_read_xml_part(archive, 'xl/workbook.xml')
    relationships=_read_xml_part(archive, 'xl/_rels/workbook.xml.rels')
    paths={r.get('Id'):r.get('Target') for r in relationships}
    return {s.get('name'):(lambda p:p.lstrip('/') if p.startswith('/') else 'xl/'+p)(paths[s.get(R+'id')])
            for s in book.find(X+'sheets')}


def _cell_reference(address):
    column, row = coordinate_from_string(address)
    return f'{column.upper()}{row}', row


def _write_text(parent, value):
    text = E.SubElement(parent, X + 't')
    if value != value.strip():
        text.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    text.text = value


def update_sheet(root: Any, values: Mapping[str, Any], *, shared_text: Mapping[str, int] | None = None,
                 numbers: CellNumbers | None = None, sheet: str = 'Sheet') -> int:
    """Write the values into the sheet's XML and return the change in shared-string references.

    ``numbers`` (a ``CellNumbers``) applies the cell rules and names cells as ``sheet!A1``.
    """
    numbers=CellNumbers() if numbers is None else numbers
    reference_delta=0
    data=root.find(X+'sheetData')
    rows={int(r.get('r')):r for r in data}
    cells = {}
    for cell in data.iter(X + 'c'):
        original = cell.get('r')
        address, _ = _cell_reference(original)
        if address in cells:
            raise ValueError(f'The worksheet contains duplicate references to cell {address}.')
        if original != address:
            cell.set('r', address)
        cells[address] = cell
    for address,value in values.items():
        address, number = _cell_reference(address)
        if address not in cells:
            if value is None:continue
            if number not in rows:rows[number]=E.SubElement(data,X+'row',r=str(number))
            cells[address]=E.SubElement(rows[number],X+'c',r=address)
        cell=cells[address]
        formula=cell.find(X+'f')
        if formula is not None:
            raise ValueError('The requested value overlaps a calculation formula.')
        if cell.get('t')=='s':reference_delta-=1
        for tag in ('v','is'):
            for previous in cell.findall(X+tag):cell.remove(previous)
        cell.attrib.pop('t',None)
        if value is None:continue
        if type(value) in (int,float) and isfinite(value):
            E.SubElement(cell,X+'v').text=numbers.text(f'{sheet}!{address}',value)
        elif isinstance(value,str) and shared_text and value in shared_text:
            cell.set('t','s')
            E.SubElement(cell,X+'v').text=str(shared_text[value])
            reference_delta+=1
        elif isinstance(value,str):
            cell.set('t','inlineStr')
            _write_text(E.SubElement(cell, X + 'is'), value)
        else:raise ValueError('The requested cell value has an unsupported type.')
    for row in rows.values():
        row[:]=sorted(row,key=lambda c:column_index_from_string(coordinate_from_string(c.get('r'))[0]))
        row.attrib.pop('spans',None)
    data[:]=[rows[number] for number in sorted(rows)]
    dimension=root.find(X+'dimension')
    if dimension is not None:
        last_col=max((column_index_from_string(coordinate_from_string(a)[0]) for a in cells), default=1)
        dimension.set('ref',f'A1:{get_column_letter(last_col)}{max(rows,default=1)}')
    return reference_delta


def write_values(source: str | Path, destination: str | Path, values: Mapping[str, Any], *,
                 shared_strings: Collection[str] = (), numbers: CellNumbers | None = None) -> CellNumbers:
    """Write the values into a new copy of the workbook.

    Returns the ``CellNumbers`` that names every cell where -0 was written as 0.
    """
    numbers=CellNumbers() if numbers is None else numbers
    source,destination=Path(source),Path(destination)
    if source.resolve()==destination.resolve() or destination.exists():
        raise ValueError('Use a new destination for the workbook copy.')
    with ZipFile(source) as original:
        parts=sheet_parts(original)
        if 'Inputs' in values and input_order.SHEET in parts:
            with FormulaView(source) as view:
                version=input_order.known_version(view.cell('Inputs', input_order.MARKER).value)
                held={address: view.cell(input_order.SHEET, input_order.LAYOUTS[version][address]).value
                      for address in ('B130', *input_order.BIRTH_YEARS[version])}
            values=input_order.route_entries(values, ordered=True, version=version, held=held)
        if values.keys()-parts.keys():raise ValueError('A requested worksheet is missing.')
        updates={}
        shared_part='xl/sharedStrings.xml'
        shared=None
        indexes={}
        delta=0
        if shared_strings and shared_part in original.namelist():
            shared=_read_xml_part(original, shared_part)
            entries=shared.findall(X+'si')
            for index,entry in enumerate(entries):
                if len(entry)==1 and entry[0].tag==X+'t' and entry[0].text in shared_strings:
                    indexes[entry[0].text]=index
            insert_at=len(entries)
            for value in sorted(set(shared_strings)-indexes.keys()):
                indexes[value]=insert_at
                entry=E.Element(X+'si')
                _write_text(entry, value)
                shared.insert(insert_at,entry)
                insert_at+=1
        for sheet,items in values.items():
            root=_read_xml_part(original, parts[sheet], worksheet=True)
            delta+=update_sheet(root,items,shared_text=indexes,numbers=numbers,sheet=sheet)
            updates[parts[sheet]]=E.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
        if shared is None and delta and shared_part in original.namelist():
            shared = _read_xml_part(original, shared_part)
        if shared is not None:
            if shared.get('count') is not None:
                shared.set('count',str(int(shared.get('count'))+delta))
            if shared.get('uniqueCount') is not None:
                shared.set('uniqueCount',str(len(shared.findall(X+'si'))))
            updates[shared_part]=E.tostring(shared,encoding='UTF-8',xml_declaration=True,standalone=True)
        destination.parent.mkdir(parents=True,exist_ok=True)
        with ZipFile(destination,'x',ZIP_DEFLATED,compresslevel=5) as output:
            for part in original.namelist():output.writestr(part,updates.get(part,original.read(part)))
    return numbers


@dataclass
class CacheNumbers(CellNumbers):
    """Report cache type conversions separately from negative zero normalization."""

    type_changes: list[str] = field(default_factory=list)


def _cache_value(where: str, value: object, report: CacheNumbers) -> tuple[bytes, bytes]:
    """Turn a typed UNO result into an OOXML value, never an error or an implicit blank."""
    if type(value) is bool:
        return b'b', b'1' if value else b'0'
    if isinstance(value, str):
        node = E.Element('v')
        node.text = value
        return b'str', E.tostring(node, encoding='UTF-8')[3:-4]
    if type(value) in (int, float) and isfinite(value):
        return b'n', report.text(where, float(value)).encode('ascii')
    raise ValueError(f'{where}: invalid formula result {value!r}')


def _cache_sheet(raw: bytes, sheet: str, results: Mapping[str, object] | None,
                 report: CacheNumbers) -> tuple[str | None, bytes]:
    """Splice only cache values and cell types. Keep even the original formula markup.

    Expat reports offsets in the original bytes. The pin covers the address, attributes
    and decoded formula text, so a literal-only XML rewrite may normalize whitespace
    between attributes without invalidating the plan.
    """
    prefix = X[1:-1] + '}'
    cell, formula, value = (prefix + tag for tag in ('c', 'f', 'v'))
    parser = ParserCreate(namespace_separator='}')
    digest = sha256()
    output = BytesIO()
    remaining = set(results or ())
    array_cells: set[str] = set()
    address = ''
    old_type = ''
    start = cache_start = cache_end = cursor = 0
    found = in_formula = has_formula = False
    text: list[str] = []

    def begin(tag: str, attrs: dict) -> None:
        """Recognize shared followers and each cached position of array formulas."""
        nonlocal address, start, old_type, found, in_formula, cache_start, cache_end, has_formula
        if tag == cell:
            address = attrs['r']
            old_type = attrs.get('t', 'n')
            start = parser.CurrentByteIndex
            cache_start = cache_end = 0
            has_formula = False
        elif address and tag == formula:
            found = in_formula = has_formula = True
            digest.update(repr((address, sorted(attrs.items()))).encode())
            text.clear()
            if attrs.get('t') == 'array' and results is not None:
                left, top, right, bottom = range_boundaries(attrs['ref'])
                if (right - left + 1) * (bottom - top + 1) > len(results):
                    raise ValueError(f'{sheet}!{address}: incomplete array results')
                array_cells.update(f'{get_column_letter(c)}{r}' for c in range(left, right + 1)
                                   for r in range(top, bottom + 1))
        elif address and tag == value:
            cache_start = parser.CurrentByteIndex

    def update() -> None:
        """Change the type on the opening tag and the one cache inside this cell."""
        nonlocal cursor
        where = f'{sheet}!{address}'
        if results is None or address not in remaining:
            raise ValueError(f'{where}: missing or repeated formula result')
        remaining.remove(address)
        array_cells.discard(address)
        kind, data = _cache_value(where, results[address], report)
        end = raw.index(b'>', start)
        head = raw[start:end]
        name = head.split(None, 1)[0][1:].rstrip(b'/')
        ns = name[:-1]
        if old_type.encode() != kind:
            report.type_changes.append(where)
            head = re.sub(rb"""\s+t\s*=\s*(?:"[^"]*"|'[^']*')""", b'', head)
            head = head.rstrip(b'/') + b' t="' + kind + b'"'
        output.write(raw[cursor:start])
        output.write(head.rstrip(b'/') + b'>')
        at = parser.CurrentByteIndex
        output.write(raw[end + 1:cache_start or at])
        output.write(b'<' + ns + b'v>' + data + b'</' + ns + b'v>')
        if raw[end - 1:end] == b'/':
            output.write(b'</' + name + b'>')
        cursor = cache_end or at

    def finish(tag: str) -> None:
        """Finish the formula pin or emit its corresponding cache."""
        nonlocal address, cache_end, in_formula
        if tag == formula and in_formula:
            digest.update(repr(''.join(text)).encode())
            in_formula = False
        elif tag == value and address:
            at = parser.CurrentByteIndex
            cache_end = at if raw[at - 2:at] == b'/>' else raw.index(b'>', at) + 1
        elif tag == cell:
            if results is not None and (has_formula or address in array_cells):
                update()
            address = ''

    parser.StartElementHandler = begin
    parser.EndElementHandler = finish
    parser.CharacterDataHandler = lambda part: text.append(part) if in_formula else None
    parser.Parse(raw, True)
    if remaining or array_cells:
        raise ValueError(f'{sheet}!{min(remaining | array_cells)}: unmatched formula cache')
    return digest.hexdigest() if found else None, output.getvalue() + raw[cursor:]


def formula_pins(path: Path) -> dict[str, str]:
    """Identify the formulas before handing the inputs to the calculation adapter."""
    with ZipFile(path) as book:
        return {name: digest for name, part in sheet_parts(book).items()
                if (digest := _cache_sheet(book.read(part), name, None, CacheNumbers())[0])}


def write_cached_results(path: Path, sheet: str | None, results: Mapping[str, Any], *,
                         pins: Mapping[str, str]) -> CacheNumbers:
    """Write one full sheet, or every pinned sheet in one archive pass when sheet is None."""
    batch = {sheet: results} if sheet is not None else results
    if not batch or not set(batch) <= pins.keys() or (sheet is None and set(batch) != pins.keys()):
        raise ValueError('Formula sheet list differs from the calculation input')
    report = CacheNumbers()
    with TemporaryDirectory(dir=path.parent) as folder:
        staged = Path(folder) / path.name
        with ZipFile(path) as source, ZipFile(staged, 'x', ZIP_DEFLATED, compresslevel=5) as target:
            parts = sheet_parts(source)
            names = {parts[key]: key for key in batch}
            for part in source.namelist():
                data = source.read(part)
                if part in names:
                    name = names[part]
                    current, data = _cache_sheet(data, name, batch[name], report)
                    if current != pins[name]:
                        raise ValueError(f'{name}: formula changed during calculation')
                target.writestr(part, data)
        staged.replace(path)
    return report
