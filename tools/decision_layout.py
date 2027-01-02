"""Presentation for the working tabs; cell addresses and calculations stay fixed."""

from collections.abc import Callable

from lxml import etree as E
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string, get_column_letter

from report_layout import X, _columns, _rows, _merges, _link
import fund_layout
import state_tax_table


NAVIGATION = {
    'Asset_Allocation': ('H', (
        ('Choose mixes on Inputs', 'Inputs!A15'),
        ('Look up funds', f'{fund_layout.FUND_SHEET}!A5'),
        ('Choose funds', 'Asset_Allocation!A6'),
        ('Your mixes', 'Asset_Allocation!A22'),
        ('Starter mixes', 'Asset_Allocation!A75'),
        ('Checks', 'Asset_Allocation!A93'),
        ('Returns used by the plan', 'Asset_Allocation!A97'),
        ('Opening balances by fund', 'Asset_Allocation!A109'),
        ('Correlations', 'Asset_Allocation!L4'),
    )),
    'Income_Targeting': ('H', (
        ('Choose age and amount', 'Income_Targeting!A4'),
        ('Compare results', 'Income_Targeting!A22'),
        ('Set the chart range', 'Income_Targeting!A33'),
        ('View conversion charts', 'Income_Targeting!A44'),
        ('Open conversion detail', "'Conversion Detail'!A1"),
    )),
    'Risk_Settings': ('E', (
        ('Set spending cuts', 'Risk_Settings!A4'),
        ('Edit early-loss tests', 'Risk_Settings!A12'),
        ('Set market simulation', 'Risk_Settings!A28'),
        ('Review last run', 'Risk_Settings!A42'),
        ('Run market risk on Summary', 'Summary!K20'),
        ('View risk results', "'Risk Results'!B2"),
    )),
    'Tax_Tables': ('G', (
        ('Federal income tax', 'Tax_Tables!A4'),
        ('California income tax', 'Tax_Tables!A28'),
        ('Payroll and saving limits', 'Tax_Tables!A49'),
        ('Marketplace credits', 'Tax_Tables!A202'),
        ('Medicare surcharges', 'Tax_Tables!A438'),
        ('Single-filer tables', 'Tax_Tables!A141'),
        ('Published tax-year updates', 'Tax_Tables!A230'),
        ('Roth IRA limits', 'Tax_Tables!A253'),
    )),
}

# Rows of Tax_Tables that no rule reads: three poverty guideline amounts, and the 2026 Medicare surcharge table for joint and
# single filers, which a later table on the sheet replaces. The build leaves them empty and hides them, so no other row moves.
CLEARED_TAX_ROWS = (*range(67, 70), *range(87, 96), *range(181, 188))


def clear_tax_rows(put: Callable[[str, str, str, str], None]) -> None:
    """Leave the rows of Tax_Tables that nothing reads empty. The lists of entries are made after this, so they leave them out."""
    for row in CLEARED_TAX_ROWS:
        for column in 'ABCDEFGH':
            put('Tax_Tables', f'{column}{row}', '', '')


def configure(put):
    for sheet, (column, links) in NAVIGATION.items():
        put(sheet, f'{column}1', 'On this sheet', 'report_section')
        put(sheet, f'{column}2', 'Back to Summary', 'report_link')
        context = 'Shared by all scenarios.' if sheet == 'Tax_Tables' else '= "Scenario: "&Inputs!B7'
        put(sheet, f'{column}3', context, 'report_caption')
        for row, (label, _) in enumerate(links, 4):
            put(sheet, f'{column}{row}', label, 'report_link')
        row = len(links) + 6
        put(sheet, f'{column}{row}',
            'Blue cells are editable.' if sheet != 'Tax_Tables' else 'Reference tables used by the model.',
            'report_caption')
    # The tax index now sits beside the table rather than at the far edge.
    for row in (1, *range(3, 10)):
        put('Tax_Tables', f'J{row}', '')
    put('Income_Targeting', 'A2', 'Choose an age and a conversion amount. Compare the result with your active plan.', 'report_caption')
    put('Income_Targeting', 'A3', 'This comparison does not change your plan. Amounts use dollars for the selected year.', 'report_caption')
    put('Income_Targeting', 'A5', '1. Age to compare (0 = first retirement year)', 'label')
    put('Income_Targeting', 'A21', '2. Roth conversion to test', 'label')
    put('Income_Targeting', 'A36', '3. Largest amount to show on charts', 'label')
    put('Risk_Settings', 'A2', 'Set the spending cuts you could accept, then run market risk on Summary.', 'report_caption')
    put('Risk_Settings', 'A3', 'Blue cells are editable. Rerun market risk after changing your plan or these settings.', 'report_caption')
    put('Risk_Settings', 'A12', 'Early-loss tests', 'detail_band')
    put('Risk_Settings', 'A28', 'Monte Carlo simulation', 'detail_band')
    put('Tax_Tables', 'A2', 'Reference values for federal and California calculations. Source years and links appear below each table.', 'report_caption')
    for row, title in {
        56: 'Contribution limits · 2026', 66: 'Marketplace premium credit · 2026',
        73: 'Net investment income tax', 79: 'Alternative minimum tax · Joint · 2026',
        134: 'Social Security taxable income thresholds · Joint',
        142: 'Federal income tax · Single · 2026',
        152: 'Federal long-term gains · Single · 2026',
        158: 'California income tax · Single · 2025', 170: 'Single-filer deductions and limits',
        202: 'Marketplace premium credit · 2026',
        212: 'Poverty guidelines for Marketplace coverage',
    }.items():
        put('Tax_Tables', f'A{row}', title, 'detail_band')


def _content(cell):
    inline = cell.find(X + 'is')
    return (cell.find(X + 'f') is not None or cell.findtext(X + 'v') not in (None, '')
            or (inline is not None and bool(''.join(inline.itertext()))))


def _text(cell, shared_strings):
    if cell.get('t') == 's':
        return shared_strings[int(cell.findtext(X + 'v'))]
    inline = cell.find(X + 'is')
    return ''.join(inline.itertext()) if inline is not None else cell.findtext(X + 'v', '')


def _add_links(root, destinations):
    links = root.find(X + 'hyperlinks')
    if links is None:
        _link(root, destinations)
        return
    existing = {link.get('ref'): link for link in links}
    for address, target in destinations.items():
        link = existing.get(address)
        if link is None:
            link = E.SubElement(links, X + 'hyperlink', ref=address)
        link.attrib.pop('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id', None)
        link.set('location', target)


def _hide_cleared(row: E._Element, merges: list[str]) -> None:
    """Empty and hide one cleared row of Tax_Tables, with its merged ranges. A value left in it is refused."""
    if any(_content(cell) for cell in row):
        raise ValueError(f"Row {row.get('r')} of Tax_Tables is cleared, and a cell of it still holds something.")
    row[:] = []
    row.attrib.update({'hidden': '1', 'ht': '0', 'customHeight': '1'})
    merges[:] = [area for area in merges if coordinate_from_string(area.split(':')[0])[1] != int(row.get('r'))]


def _cell(root, address):
    data = root.find(X + 'sheetData')
    _, number = coordinate_from_string(address)
    row = data.find(f"{X}row[@r='{number}']")
    if row is None:
        row = E.SubElement(data, X + 'row', r=str(number))
        data[:] = sorted(data, key=lambda item: int(item.get('r')))
    cell = row.find(f"{X}c[@r='{address}']")
    if cell is None:
        cell = E.SubElement(row, X + 'c', r=address)
        row[:] = sorted(row, key=lambda item: column_index_from_string(coordinate_from_string(item.get('r'))[0]))
    return cell


def _span(root, first, last, row, style, merges):
    """Only span unused cells: never merge away a value or formula."""
    start, end = map(column_index_from_string, (first, last))
    for index in range(start + 1, end + 1):
        if _content(_cell(root, f'{get_column_letter(index)}{row}')):
            raise ValueError(f'Presentation would cover {get_column_letter(index)}{row}')
    area = f'{first}{row}:{last}{row}'
    if area not in merges:
        merges.append(area)
    for index in range(start, end + 1):
        _cell(root, f'{get_column_letter(index)}{row}').set('s', style)


def _hide(root: E._Element, first: str, last: str) -> None:
    """Hide the columns that hold the steps of a calculation."""
    columns = root.find(X + 'cols')
    E.SubElement(columns, X + 'col', min=str(column_index_from_string(first)), max=str(column_index_from_string(last)),
                 width='12', customWidth='1', hidden='1')


def _freeze(root, rows):
    view = root.find(f'{X}sheetViews/{X}sheetView')
    for item in view.findall(X + 'pane') + view.findall(X + 'selection'):
        view.remove(item)
    E.SubElement(view, X + 'pane', ySplit=str(rows), topLeftCell=f'A{rows+1}', state='frozen', activePane='bottomLeft')
    E.SubElement(view, X + 'selection', pane='bottomLeft', activeCell=f'A{rows+1}', sqref=f'A{rows+1}')


# The shared state table puts dollar amounts up to $1,000,000,000,000,000 (the unused bracket
# fill) in B:H, and its unit and source notes in I:J. Other builds keep the narrow F spacer.
STATE_TABLE_MIN_WIDTHS = {**dict.fromkeys((*state_tax_table.STATE_COLUMNS.values(), state_tax_table.SELECTED), 24),
                          state_tax_table.UNIT: 32, state_tax_table.SOURCE: 40}


def _has_state_table(root: E._Element) -> bool:
    """Return whether this Tax_Tables sheet holds the shared state table header."""
    address = f'{state_tax_table.SELECTED}{state_tax_table.HEADER_ROW}'
    row = root.find(f"{X}sheetData/{X}row[@r='{state_tax_table.HEADER_ROW}']")
    cell = None if row is None else row.find(f"{X}c[@r='{address}']")
    return cell is not None and _content(cell)


def _state_table_widths(widths: tuple[int, ...]) -> tuple[int, ...]:
    """Widen Tax_Tables columns to the state table's minimums, keeping wider existing columns."""
    last = max(column_index_from_string(column) for column in STATE_TABLE_MIN_WIDTHS)
    padded = (*widths, *([0] * (last - len(widths))))
    return tuple(max(width, STATE_TABLE_MIN_WIDTHS.get(get_column_letter(index), 0))
                 for index, width in enumerate(padded, 1))


def apply(name, root, styles, numbers, shared_strings=()):
    if name not in {*NAVIGATION, 'Planning Metrics', 'Inputs'}:
        return
    if name == 'Inputs':
        _cell(root, 'B4').set('s', styles['input_value', '1'])
        return
    widths = {
        'Planning Metrics': (56, 24, 76, 4, 29),
        'Asset_Allocation': (45, 34, 20, 20, 20, 20, 4, 33, 3, 3, 3, 14, *[11] * fund_layout.PLAN_FUNDS),
        'Income_Targeting': (54, 21, 68, 21, 22, 30, 4, 34),
        'Risk_Settings': (46, 20, 72, 4, 35),
        'Tax_Tables': (59, 20, 25, 37, 22, 4, 35),
    }
    if name == 'Tax_Tables' and _has_state_table(root):
        widths[name] = _state_table_widths(widths[name])
    _columns(root, widths[name])
    data = root.find(X + 'sheetData')
    merges = [item.get('ref') for item in root.iter(X + 'mergeCell')]
    if name in NAVIGATION:
        column, links = NAVIGATION[name]
        _add_links(root, {f'{column}2': 'Summary!B3',
                     **{f'{column}{row}': target for row, (_, target) in enumerate(links, 4)}})
        for row in (2, *range(4, len(links) + 4)):
            _cell(root, f'{column}{row}').set('s', styles['report_link'])
    from workbook_protection import _entry_cells
    entries = _entry_cells(name, root)
    # Remove the old cell grid and standardize body type without changing formats.
    for cell in data.iter(X + 'c'):
        column, row = coordinate_from_string(cell.get('r'))
        old = cell.get('s', '0')
        advanced = styles.get(('advanced_input', old))
        if not _content(cell) and cell.get('r') not in entries:
            cell.set('s', styles['schedule', '0'])
        elif advanced and cell.find(X + 'f') is None:
            cell.set('s', advanced)
        elif old not in {styles[key] for key in ('title', 'band', 'detail_title', 'detail_band', 'report_table_head', 'header', 'report_link', 'report_section', 'report_caption', 'report_active')}:
            if _content(cell):
                cell.set('s', styles['schedule', numbers[int(old)]])
    for address in entries:
        cell = _cell(root, address)
        code = numbers[int(cell.get('s', '0'))]
        cell.set('s', styles['input_value', code])
    # Preserve existing merged ranges, then extend titles and section bars.
    last = {'Asset_Allocation': 'F', 'Income_Targeting': 'D', 'Risk_Settings': 'C', 'Tax_Tables': 'E'}.get(name)
    if last:
        for row in (1, 2, 3):
            # Tax A3 is blank; the others contain the short usage instruction.
            for area in list(merges):
                if area.startswith(f'A{row}:'):
                    merges.remove(area)
            _span(root, 'A', last, row, styles['detail_title' if row == 1 else 'report_caption'], merges)
    sections = {
        'Asset_Allocation': (4, 21, 75, 93, 97, 109),
        'Income_Targeting': (4, 22, 33),
        'Risk_Settings': (12, 28, 38, 42),
        'Tax_Tables': (),
        'Planning Metrics': (),
    }[name]
    for row in sections:
        for area in list(merges):
            if area.startswith(f'A{row}:'):
                merges.remove(area)
        _span(root, 'A', last, row, styles['detail_band'], merges)
    if name == 'Asset_Allocation':
        problem, note = (int(cell[1:]) for cell in (fund_layout.PROBLEM_CELL, fund_layout.NOTE_CELL))
        for row in (problem, note, 18, 76, 127):
            _span(root, 'A', 'F', row, styles['report_active' if row == problem else 'report_caption'], merges)
        last_row = fund_layout.PORTFOLIO_ROW + fund_layout.PLAN_FUNDS + 5
        _rows(root, last_row, 25, {1: 38, 2: 28, 3: 34, 5: 44, problem: 34, note: 75, 18: 44, 76: 34, 77: 34, 98: 38, 107: 36, 108: 36,
                                   **dict.fromkeys((row - 1 for row in fund_layout.MIX_ROWS), 34),
                                   **dict.fromkeys((94, 95, 96), 44), 111: 34, 127: 34,
                                   **dict.fromkeys((19, 20, 38, 39, 56, 57, 74, 87, 88, 89, 90, 91, 92), 9)})
        for row in fund_layout.MIX_ROWS:
            _span(root, 'B', 'E', row - 2, styles['report_caption'], merges)
        for row in (94, 95, 96):
            _span(root, 'B', 'F', row, styles['report_active'], merges)
        _hide(root, fund_layout.PLACE, fund_layout.PLAN_USED['exempt'])
        _freeze(root, 3)
    elif name == 'Income_Targeting':
        for row in (*range(5, 22), *range(24, 41)):
            if row == 33:
                continue
            _cell(root, f'A{row}').set('s', styles['report_label'])
            if row != 23:
                cell = _cell(root, f'C{row}')
                if cell.get('t') in ('s', 'inlineStr'):
                    cell.set('s', styles['report_caption'])
        _cell(root, 'B5').set('s', styles['input_value', '1'])
        _cell(root, 'B21').set('s', styles['input_value', '1'])
        _rows(root, 41, 30, {1: 38, 2: 28, 3: 28, 4: 30, 5: 42, 21: 36, 23: 40, 30: 44, 32: 40, 36: 42, 41: 32})
        _freeze(root, 3)
    elif name == 'Risk_Settings':
        for row in (*range(5, 11), *range(29, 37)):
            _cell(root, f'A{row}').set('s', styles['report_label'])
            _cell(root, f'C{row}').set('s', styles['report_caption'])
        _rows(root, 44, 29, {1: 38, 2: 28, 3: 28, 4: 34, 6: 38, 10: 40,
                            11: 10, 13: 34, 27: 10, 29: 38, 30: 38, 32: 38,
                            37: 10, 39: 36, 40: 36, 41: 10, 43: 34, 44: 55})
        _freeze(root, 3)
    elif name == 'Tax_Tables':
        links = root.find(X + 'hyperlinks')
        if links is not None:
            for link in list(links):
                if link.get('ref', '').startswith('J'):
                    links.remove(link)
        _rows(root, 265, 27, {1: 38, 2: 36, 3: 28})
        for row in data:
            i = int(row.get('r'))
            if i <= 3:
                continue
            if i in CLEARED_TAX_ROWS:
                _hide_cleared(row, merges)
                continue
            a = row.find(f"{X}c[@r='A{i}']")
            populated = [cell for cell in row if _content(cell)
                         and column_index_from_string(coordinate_from_string(cell.get('r'))[0]) <= 5]
            if a is not None and _content(a) and len(populated) == 1:
                text = _text(a, shared_strings)
                heading = a.get('s') in (styles['detail_band'], styles['band']) or (len(text) < 100 and text.isupper())
                _span(root, 'A', 'E', i, styles['detail_band' if heading else 'report_caption'], merges)
                row.set('ht', '46' if len(text) > 340 else '38' if len(text) > 145 else '30')
            elif any(cell.get('s') in (styles['header'], styles['report_table_head']) for cell in row):
                row.set('ht', '46')
            elif a is not None:
                row.set('ht', '34' if a.get('t') in ('inlineStr', 's') else '25')
                if a.get('t') in ('inlineStr', 's'):
                    a.set('s', styles['report_label'])
            # Right-hand source notes wrap within a predictable width.
            d = row.find(f"{X}c[@r='D{i}']")
            if d is not None and d.get('t') in ('inlineStr', 's') and d.get('s') not in (styles['header'], styles['report_table_head']):
                if not _content(_cell(root, f'E{i}')):
                    _span(root, 'D', 'E', i, styles['report_caption'], merges)
                    row.set('ht', '42' if len(_text(d, shared_strings)) > 100 else '32')
            # Excel fits a row again unless its height is marked as set, and gives merged text one line.
            if row.get('ht'):
                row.set('customHeight', '1')
        _freeze(root, 3)
    elif name == 'Planning Metrics':
        _cell(root, 'A1').set('s', styles['detail_title'])
        # Leave notes readable and retain the established result striping.
        for row in data:
            i = int(row.get('r'))
            if i not in (1, 2, 7, 14, 22, 37, 44, 49, 13, 21, 36, 43, 48):
                row.set('ht', '38' if i in (8, 18, 20, 38) else '30')
                _cell(root, f'A{i}').set('s', styles['report_label'])
                _cell(root, f'C{i}').set('s', styles['report_caption'])
        _cell(root, 'A3').set('s', styles['report_section'])
        _freeze(root, 2)
    _merges(root, merges)


def conversion_charts(drawing):
    """Stack the conversion charts below the comparison and describe their data."""
    d = '{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}'
    descriptions = (
        'Effective marginal rate by Roth conversion amount. The line shows the additional tax and '
        'healthcare cost per additional dollar converted. Open Conversion Detail for the values.',
        'Annual costs by Roth conversion amount. One line shows income tax and net healthcare '
        'together. The other shows net healthcare alone. Open Conversion Detail for the values.',
    )
    for index, (anchor, description) in enumerate(zip(drawing, descriptions, strict=True)):
        anchor.find(f'{d}graphicFrame/{d}nvGraphicFramePr/{d}cNvPr').set('descr', description)
        for endpoint, row in (('from', 43 + index * 22), ('to', 63 + index * 22)):
            node = anchor.find(d + endpoint)
            if node is None:
                continue
            node.find(d + 'col').text = '0' if endpoint == 'from' else '4'
            node.find(d + 'row').text = str(row)
            for key in ('colOff', 'rowOff'):
                node.find(d + key).text = '0'


def conversion_chart_style(root):
    c = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
    a = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
    for font in root.iter(a + 'latin'):
        font.set('typeface', 'Arial')
    for axis in root.findall('.//' + c + 'catAx'):
        for key in ('tickLblSkip', 'tickMarkSkip'):
            node = axis.find(c + key)
            if node is None:
                node = E.Element(c + key, val='5')
                following = axis.find(c + 'noMultiLvlLbl')
                if following is None:
                    following = axis.find(c + 'extLst')
                if following is None:
                    axis.append(node)
                else:
                    following.addprevious(node)
            else:
                node.set('val', '5')
        for body in axis.findall(f'{c}txPr/{a}bodyPr'):
            body.set('rot', '0')
