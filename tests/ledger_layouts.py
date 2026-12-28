"""Put a saved v1.7.0 workbook in the ledger columns of today, for a reader that needs the present layout.

Cash_Flow of v1.7.0 repeated ten columns of Checks, AD to AM. The tab cleanup of v1.8.0 took them out, and the ten columns
after them moved left into their place. No value and no header is changed here.
"""
from __future__ import annotations

from pathlib import Path
from zipfile import ZipFile

from lxml import etree
from openpyxl.utils.cell import coordinate_from_string

import ledger_fields
from xlsx_values import sheet_parts

X = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
FLOW = 'Cash_Flow'


def present_layout(source: Path, destination: Path) -> None:
    """Copy a v1.7.0 workbook with its Cash_Flow in the present columns, each value and header as it was."""
    gone = {item.v170_column for item in ledger_fields.retired() if item.sheet == FLOW}
    letters = {field.v170_column: field.column for field in ledger_fields.load()
               if field.sheet == FLOW and field.v170_column not in ('', field.column)}
    with ZipFile(source) as original, ZipFile(destination, 'x') as changed:
        part = sheet_parts(original)[FLOW]
        for entry in original.infolist():
            payload = original.read(entry)
            if entry.filename == part:
                root = etree.fromstring(payload)
                for cell in list(root.iter(X + 'c')):
                    column, row = coordinate_from_string(cell.get('r'))
                    if column in gone:
                        cell.getparent().remove(cell)
                    elif column in letters:
                        cell.set('r', f'{letters[column]}{row}')
                payload = etree.tostring(root, encoding='UTF-8', xml_declaration=True)
            changed.writestr(entry, payload)
