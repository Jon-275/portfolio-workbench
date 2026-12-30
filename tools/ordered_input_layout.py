"""Format the visible input editor and transfer Excel validations to its entries."""

from copy import deepcopy
import math
import re

from lxml import etree as ET
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import coordinate_from_string, get_column_letter, range_boundaries

import input_order
import input_validation
import report_layout

X = report_layout.X
# The rows shown in another number format than their logical cell: a birth year as a plain whole number (format 1,
# as the opening year), the workplace distribution ages in the general format (0).
NUMBER_FORMATS = {8: '1', 9: '1', 95: '0', 96: '0'}
_CELL = re.compile(r'(\$?)([A-Z]{1,3})(\$?)([0-9]+)')


def _formula(text: str, origin: str, cell: str) -> str:
    """Keep validation references attached to the editable cells after relocation.

    A reference to another sheet (the state list on Tax_Tables) stays where it points.
    """
    tokens = Tokenizer(Translator('=' + text, origin=origin).translate_formula(cell))
    for token in tokens.items:
        if token.type == 'OPERAND' and token.subtype == 'RANGE' and '!' not in token.value:
            match = _CELL.fullmatch(token.value)
            if match is None:
                raise ValueError(f'Unsupported validation reference {token.value!r}')
            target = input_order.ENTRIES[match[2] + match[4]]
            column, row = _CELL.fullmatch(target).groups()[1::2]
            token.value = f'{match[1]}{column}{match[3]}{row}'
    return ''.join(token.value for token in tokens.items)


def _birth_year_rule(rule: ET._Element) -> None:
    """Ask for the birth years that give the ages the rule accepts."""
    opening = input_order.absolute_coordinate(input_order.ENTRIES['B130'])
    rule.find(X + 'formula1').text, rule.find(X + 'formula2').text = f'{opening}-{input_order.OLDEST_AGE}', opening
    rule.set('error', f'Enter a whole birth year that gives an age from 0 to {input_order.OLDEST_AGE} in the opening year.')


def _validations(root: ET._Element, model: ET._Element) -> None:
    """Copy each rule and adjust its relative formula before moving each input. Add those of the staged rows."""
    layouts = model.find(X + 'dataValidations')
    section = report_layout._replace(root, 'dataValidations', ('hyperlinks', 'printOptions', 'pageMargins'))
    for rule in layouts:
        areas = rule.get('sqref').split()
        origin = areas[0].split(':')[0]
        for area in areas:
            left, upper, right, lower = range_boundaries(area)
            for row in range(upper, lower + 1):
                for column in range(left, right + 1):
                    source = f'{get_column_letter(column)}{row}'
                    updated = deepcopy(rule)
                    updated.set('sqref', input_order.ENTRIES[source])
                    for item in updated:
                        item.text = _formula(item.text, origin, source)
                    if source in input_order.BIRTH_YEARS[input_order.NATIVE_VERSION]:
                        _birth_year_rule(updated)
                    section.append(updated)
    for staged in input_order.STAGED:
        cells = ' '.join(input_order.ENTRIES[f'{column}{staged.row}'] for column in 'DEF')
        input_validation.append_rule(section, input_validation.staged_rule(staged, cells))
    section.set('count', str(len(section)))


def apply(root: ET._Element, model: ET._Element, styles: dict, numbers: list[str], active_fill: int) -> None:
    """Apply the editor's layout, number formats, navigation and validation."""
    # The status column holds a sentence of 200 characters on the two lines every entry row has room for, and the notes column 140.
    report_layout._columns(root, (39, 16, 13, 15, 15, 16, 60, 90, 3, 31))
    view = root.find(f'{X}sheetViews/{X}sheetView')
    view.set('zoomScale', '90')
    view.set('zoomScaleNormal', '90')
    view.find(X + 'pane').set('ySplit', '6')
    view.find(X + 'pane').set('topLeftCell', 'A7')
    selection = view.find(X + 'selection')
    selection.set('activeCell', 'A7')
    selection.set('sqref', 'A7')
    model_formats = {
        cell.get('r'): numbers[int(cell.get('s', '0'))]
        for cell in model.find(X + 'sheetData').iter(X + 'c')
    }
    inputs = {cell.get('r'): cell for cell in root.find(X + 'sheetData').iter(X + 'c')}
    for source, address in input_order.ENTRIES.items():
        code = NUMBER_FORMATS.get(int(source[1:]), model_formats[source])
        inputs[address].set('s', styles['input_value', code])
    for source, row in input_order.ROWS.items():
        if source not in input_order.SHARED:
            code = NUMBER_FORMATS.get(source, model_formats[f'B{source}'])
            inputs[f'B{row}'].set('s', styles['input_selected', code])
        inputs[f'A{row}'].set('s', styles['input_label', '0'])
    inputs['B4'].set('s', styles['report_active'])
    first = input_order.EXPENSE_FIRST
    last = first + 7
    headings = input_order.HEADINGS
    # A line of the notes column holds about 70 characters. A row has room for each line of a note over two.
    lengths = {row: len(''.join(note.itertext())) for row in input_order.ROWS.values() if (note := inputs.get(f'G{row}')) is not None}
    long_notes = {row: 2 + 14 * math.ceil(length / 70) for row, length in lengths.items() if length > 140}
    report_layout._rows(root, last, 31, {**long_notes, 1: 38, 2: 27, 3: 29, 4: 25, 5: 23, 6: 28,
                                         input_order.EXPENSE_HEADING + 1: 43,
                                         **dict.fromkeys(headings.values(), 26)})
    report_layout._merges(root, ['A2:G2', 'A3:G3', 'C4:F4', 'C5:D5', 'E5:F5',
                                  *(f'A{row}:G{row}' for row in headings.values()),
                                  f'G{first}:G{first + 2}'])
    sheet = f"'{input_order.SHEET}'!"
    report_layout._link(root, {
        'A5': f"{sheet}A{headings['Household and plan dates']}",
        'B5': f'{sheet}J8',
        'C5': f"{sheet}A{headings['Savings and contributions']}",
        'E5': f"{sheet}A{headings['Investment and cost assumptions']}",
        'G5': f'{sheet}G{last}',
        'G4': 'Summary!B3',
        f"A{headings['Review your plan'] + 1}": 'Summary!B3',
        **{f'J{row}': f'{sheet}A{heading}' for row, heading in enumerate(headings.values(), 8)},
        f'J{7 + len(headings)}': f'{sheet}G{last}',
    })
    _validations(root, model)
    scenarios = {source: target for source, target in input_order.ENTRIES.items() if source[0] in 'DEF'}
    report_layout.input_highlights(root, scenarios, active_fill)


def retarget_links(root: ET._Element) -> None:
    """Keep visible navigation out of the hidden calculation grid."""
    for link in root.findall(f'{X}hyperlinks/{X}hyperlink'):
        location = link.get('location', '')
        if location.startswith('Inputs!'):
            old = location.removeprefix('Inputs!')
            _, row = coordinate_from_string(old)
            target = input_order.ROWS.get(row, input_order.SECTION_START)
            link.set('location', f"'{input_order.SHEET}'!A{target}")
