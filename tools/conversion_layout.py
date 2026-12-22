"""Candidate-only conversion reports. Call after the base report gates, before the final formatting pass."""

from __future__ import annotations

from typing import TYPE_CHECKING

from lxml import etree

from targeting import DETAIL, VIEW

if TYPE_CHECKING:
    from engine_candidate import CandidateReport

X = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
COLUMNS = 'ABCDEFGHIJKLMNOPQRSTUV'
STALE_FORMAT = 3  # The draft already uses 0..2. The base grey remains the last style.
HIDDEN_NUMBER = 178
STATUS = 'Engine_ConversionStatus="current"'
SETTINGS = ('B5', 'B21', 'B36')


def styles(data: bytes) -> bytes:
    """Suppress stored text and amounts on a stale comparison, including in print."""
    root = etree.fromstring(data)
    dxfs = root.find(X + 'dxfs')
    if dxfs is None or len(dxfs) != STALE_FORMAT + 1 or any(
            node.get('numFmtId') == str(HIDDEN_NUMBER) for node in root.iter(X + 'numFmt')):
        raise ValueError('Unexpected conversion format inventory.')
    hidden = etree.Element(X + 'dxf')
    etree.SubElement(hidden, X + 'numFmt', numFmtId=str(HIDDEN_NUMBER), formatCode=';;;')
    dxfs.insert(STALE_FORMAT, hidden)
    dxfs.set('count', str(len(dxfs)))
    return etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def _summary() -> dict[str, str]:
    """Read all three summary columns directly. Excel would turn an unguarded blank reference into zero."""
    def numeric(col: str, row: int) -> str:
        source = f"'{DETAIL}'!${col}${row}"
        return f'IF({STATUS},IF(ISNUMBER({source}),{source},""),"")'

    formulas = {f'{col}{row}': numeric(source, 59)
                for col, letters in zip('BCD', ('ABCDEF', 'GHIJKL', 'MNOPQR'), strict=True)
                for row, source in enumerate(letters, 24)}
    for cell, letter in (('B34', 'D'), ('B35', 'E'), ('B37', 'F')):
        formulas[cell] = numeric(letter, 58)
    code = f"'{DETAIL}'!$H$58"
    result = f"'{DETAIL}'!$C$57"
    formulas['C31'] = (f'IF({STATUS},IF({code}=1,"",IF({code}=2,"Enter a nonnegative amount",'
                       f'IF({code}=3,"B21 exceeds $1 trillion",IF({code}=4,{result},"Check comparison")))),"")')
    return formulas


def _detail(root: etree._Element, cells: dict[str, etree._Element], report: CandidateReport) -> None:
    """Leave the grid as protected values and add the hidden custom, setup and summary rows."""
    from engine_candidate import _insert

    size = root.find(X + 'dimension')
    if size is None or size.get('ref') != 'A1:V55':
        raise ValueError('Unexpected conversion grid size.')
    size.set('ref', 'A1:V59')
    data = root.find(X + 'sheetData')
    if any(int(row.get('r')) > 55 for row in data):
        raise ValueError('The conversion output would overwrite another row.')
    for r in range(5, 56):
        for col in COLUMNS:
            node = cells.get(f'{col}{r}')
            if node is None or node.find(X + 'f') is None:
                raise ValueError(f'Expected a conversion formula in {col}{r}.')
            for child in list(node):
                node.remove(child)
            node.attrib.pop('t', None)
    for r in range(56, 60):
        row = etree.SubElement(data, X + 'row', r=str(r), hidden='1')
        for col in COLUMNS:
            etree.SubElement(row, X + 'c', r=f'{col}{r}')
    # The base grey uses stopIfTrue. It must not mask this sheet's stricter rule.
    report.gated.pop(DETAIL, None)
    report.chart_sources.pop(DETAIL, None)
    report.repointed.pop(DETAIL, None)
    report.cleared[DETAIL] = 51 * len(COLUMNS)
    for rule in root.iter(X + 'cfRule'):
        if int(rule.get('dxfId', '0')) >= STALE_FORMAT:
            raise ValueError('Unexpected conversion formatting rule.')
        rule.set('priority', str(int(rule.get('priority', '1')) + 1))
    formatting = etree.Element(X + 'conditionalFormatting', sqref='A5:V59')
    rule = etree.SubElement(formatting, X + 'cfRule', type='expression', dxfId=str(STALE_FORMAT),
                            priority='1', stopIfTrue='1')
    etree.SubElement(rule, X + 'formula').text = 'IFERROR(Engine_ConversionStatus<>"current",TRUE)'
    _insert(root, formatting)


def apply(root: etree._Element, sheet: str, report: CandidateReport) -> None:
    """Transform the two protected sheets in memory. Leave the release draft and other sheets alone."""
    if sheet not in (VIEW, DETAIL):
        return
    from engine_candidate import _set_formula

    cells = {node.get('r'): node for node in root.iter(X + 'c')}
    if root.find(X + 'sheetProtection') is None or 'A2' not in cells:
        raise ValueError(f'Expected the protected conversion report on {sheet}.')
    if sheet == DETAIL:
        _detail(root, cells, report)
        caption = 'Costs and withdrawals for each request in the selected retirement year.'
    else:
        if any(place not in cells for place in SETTINGS):
            raise ValueError('Missing conversion inputs.')
        for address, formula in _summary().items():
            if address not in cells or cells[address].find(X + 'f') is None:
                raise ValueError(f'Expected a conversion formula at {address}.')
            _set_formula(root, cells, address, formula)
        caption = 'Choose an age and a conversion amount. Compare the result with your active plan.'
    _set_formula(root, cells, 'A2', f'IF({STATUS},"{caption}",Engine_ConversionBanner)')
    report.banners[sheet] = 'A2'
    if any('targeting_calc' in (node.text or '').casefold() for node in root.iter(X + 'f')):
        raise ValueError(f'A legacy conversion calculation remains on {sheet}.')


CHART = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
PLOTS = {'xl/charts/chart2.xml': 'AU', 'xl/charts/chart3.xml': 'ASAL'}


def chart_names() -> dict[str, str]:
    """Use the dashboard's sheet-local INDEX ranges to hide old points, even in print.

    In each source column, 1..51 selects rows 5..55, while 56..106 selects
    the protected empty rows 60..110 below all comparison output slots.
    """
    result = {}
    for col in 'ALSU':
        source = f"'{DETAIL}'!${col}$5:${col}$110"
        result['RMChartConversion' + col] = (f'INDEX({source},IF({STATUS},1,56)):'
                                            f'INDEX({source},IF({STATUS},51,106))')
    return result


def bind_chart(part: str, data: bytes) -> bytes:
    """Retain legends and series order, dropping the draft's precomputed numerical points."""
    root = etree.fromstring(data)
    sources = list(root.iter(CHART + 'numRef'))
    for col, source in zip(PLOTS[part], sources, strict=True):
        ref = source.find(CHART + 'f')
        if ref is None or ref.text != f"'{DETAIL}'!${col}$5:${col}$55":
            raise ValueError(f'Unexpected conversion series in {part}.')
        ref.text = f"'{DETAIL}'!RMChartConversion{col}"
        for points in source.findall(CHART + 'numCache'):
            source.remove(points)
    root.find('.//' + CHART + 'dispBlanksAs').set('val', 'gap')
    return etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
