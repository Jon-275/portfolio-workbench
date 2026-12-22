"""Price the workbook's entered plan and then its market batch, retaining the exact report values."""
from __future__ import annotations

from collections import defaultdict
from functools import partial
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries

import conversion_context
import engine_market_layout
import engine_view_layout
from example_values import recalculate, write_example
from package_macro import WORKBOOK_TYPE
from risk_engine.market_batch import MarketTapeReceipt
from xlsx_values import X, sheet_parts


def prepare(source: Path, destination: Path) -> None:
    """Retain entered settings, controls and formulas. Drop only the published stores and VBA."""
    areas = [*engine_market_layout.OUTPUTS.values(), 'Risk_Data!Z8:Z8',
             f'{engine_view_layout.SHEET}!{engine_view_layout.CONTEXT}',
             f'{engine_view_layout.SHEET}!{engine_view_layout.GRID}',
             conversion_context.NAMES['Engine_Out_Conversion_Detail'],
             conversion_context.NAMES['Engine_ConversionContext']]
    with ZipFile(source) as book, ZipFile(destination, 'x', ZIP_DEFLATED, compresslevel=3) as output:
        sheets = sheet_parts(book)
        ranges = defaultdict(list)
        for target in areas:
            name, area = target.split('!')
            ranges[sheets[name.strip("'")]].append(range_boundaries(area))
        for part in book.namelist():
            if part in ('xl/vbaProject.bin', 'xl/_rels/vbaProject.bin.rels'):
                continue
            data = book.read(part)
            if part in ('[Content_Types].xml', 'xl/_rels/workbook.xml.rels'):
                root = etree.fromstring(data)
                for node in list(root):
                    if node.get('PartName') == '/xl/workbook.xml':
                        node.set('ContentType', WORKBOOK_TYPE)
                    if (node.get('PartName') == '/xl/vbaProject.bin' or node.get('Type', '').endswith('/vbaProject')
                            or node.get('ContentType', '').endswith('.vbaProject')):
                        root.remove(node)
                data = etree.tostring(root, encoding='UTF-8', xml_declaration=True)
            elif part in ranges:
                root = etree.fromstring(data, parser=etree.XMLParser(huge_tree=True, resolve_entities=False))
                for row in root.find(X + 'sheetData'):
                    for cell in list(row):
                        if cell.tag != X + 'c':
                            continue
                        r, c = coordinate_to_tuple(cell.get('r'))
                        if any(l <= c <= right and top <= r <= bottom for l, top, right, bottom in ranges[part]):
                            if cell.find(X + 'f') is not None:
                                raise ValueError(f'Formula inside an engine output at {part} {cell.get("r")}')
                            for child in list(cell):
                                if child.tag in (X + 'is', X + 'v'):
                                    cell.remove(child)
                            cell.attrib.pop('t', None)
                data = etree.tostring(root, encoding='UTF-8', xml_declaration=True)
            output.writestr(part, data)


def refresh(source: Path, destination: Path, *, soffice: str, timeout: int,
            tape: MarketTapeReceipt | None = None) -> None:
    """Publish the independent reference only after both calculation stages succeed."""
    from example_market import write_market

    if destination.suffix.lower() != '.xlsx' or destination.exists():
        raise ValueError('Choose a new .xlsx path for the reference.')
    with TemporaryDirectory(dir=destination.parent) as folder:
        empty, base, market, done = (Path(folder) / (n + '.xlsx') for n in ('inputs', 'base', 'batch', 'final'))
        prepare(source, empty)
        recalc = partial(recalculate, soffice=soffice, timeout=timeout)
        write_example(empty, base, recalculate=recalc)
        write_market(base, market, tape=tape)
        recalc(market, done, market_status='current')
        os.link(done, destination)
