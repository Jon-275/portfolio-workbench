"""C0 pre-calculation inventory of protected output areas and separately stored identities."""

from collections import defaultdict
from itertools import combinations

from lxml import etree
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

from workbook_formulas import Area, FormulaView, X, area
from workbook_protection import require_locked_default_format


# Reviewed package bindings, independent of the current VBA writer and layout generators.
OUTPUTS = {
    'Engine_Out_Projection': 'Projection!$A$5:$DJ$130',
    'Engine_Out_Cash_Flow': 'Cash_Flow!$A$5:$AM$130',
    'Engine_Out_Healthcare': 'Healthcare!$A$5:$AH$130',
    'Engine_Out_Roth_Access': 'Roth_Access!$A$5:$AP$130',
    'Engine_Out_Checks': 'Checks!$A$5:$M$130',
    'Engine_Out_Year_Policy': 'Year_Policy!$A$5:$FW$130',
    'Engine_Out_Funding_Detail': 'Funding_Detail!$A$5:$AU$130',
    'Engine_Out_Conversion_Detail': "'Conversion Detail'!$A$5:$V$59",
    'Engine_Out_Path_Ledger': 'Path_Ledger!$A$7:$H$131',
    'Engine_Out_MarketIDs': 'Risk_Trials!$A$8:$A$2040',
    'Engine_Out_MarketTrials': 'Risk_Trials!$B$8:$JZ$2040',
    'Engine_Out_MarketPathIDs': 'Funding_Path_Data!$A$8:$A$10',
    'Engine_Out_MarketPaths': 'Funding_Path_Data!$B$8:$GBH$10',
    'Engine_Out_MarketHeader': 'Risk_Data!$Z$6:$Z$7',
    'Engine_Out_MarketDetails': 'Risk_Data!$Z$9:$Z$14',
}
# The two contexts as releases before the fund list have them, whose context is six parts long.
OLDER_CONTEXTS = {
    'Engine_BaseContext': 'Engine_State!$B$14:$G$14',
    'Engine_ConversionContext': 'Engine_State!$B$105:$H$105',
}
CONTEXTS = {
    'Engine_BaseContext': 'Engine_State!$B$14:$I$14',
    'Engine_ConversionContext': 'Engine_State!$B$105:$J$105',
    'Engine_MarketContext': 'Risk_Data!$Z$8',
    'Engine_ViewContext': 'Path_Ledger!$K$3:$N$3',
}


def _overlap(a: Area, b: Area) -> bool:
    """Check inclusive bounds without materializing thousands of individual addresses."""
    return (a.sheet == b.sheet and a.min_col <= b.max_col and b.min_col <= a.max_col
            and a.min_row <= b.max_row and b.min_row <= a.max_row)


def _bindings(view: FormulaView) -> dict[str, Area]:
    """Check raw definitions before a dict could hide duplicates or local shadowing."""
    older = 'Fund_List' not in view.sheetnames
    expected = OUTPUTS | CONTEXTS | (OLDER_CONTEXTS if older else {})
    contexts = {name.casefold() for name in CONTEXTS}
    book = etree.fromstring(view.archive.read('xl/workbook.xml'))
    seen = {}
    for node in book.iter(X + 'definedName'):
        name = node.get('name', '')
        if not (name.casefold().startswith('engine_out_') or name.casefold() in contexts):
            continue
        if name in seen or 'localSheetId' in node.attrib or name not in expected:
            raise ValueError(f'Duplicate, local or unexpected C0 name {name}.')
        seen[name] = node.text
    for name, target in expected.items():
        if seen.get(name) != target or view.names.get(name) != target:
            raise ValueError(f'Expected {name} bound to {target}, found {seen.get(name)!r}.')
    ranges = {key: area(target, '') for key, target in seen.items()}
    for left, right in combinations(ranges, 2):
        if _overlap(ranges[left], ranges[right]):
            raise ValueError(f'C0 output areas overlap at {left} and {right}.')
    return ranges


def _locked_styles(view: FormulaView) -> set[str]:
    """Include default and inherited locks for omitted positions and styled blanks."""
    styles = etree.fromstring(view.archive.read('xl/styles.xml'))
    require_locked_default_format(styles)
    parents = styles.find(X + 'cellStyleXfs')
    locked = set()
    for index, style in enumerate(styles.find(X + 'cellXfs')):
        parent = style.get('xfId', '0')
        if not parent.isdecimal() or int(parent) >= len(parents):
            raise ValueError(f'Invalid inherited format for style {index}.')
        flags = [item.find(X + 'protection') for item in (style, parents[int(parent)])]
        if all(flag is None or flag.get('locked', '1') in ('1', 'true') for flag in flags):
            locked.add(str(index))
    return locked


def _check_sheet(view: FormulaView, sheet: str, bodies: list[Area], locked: set[str]) -> None:
    """Stream raw nodes so empty strings and even caches with no text cannot pass as blanks."""
    protected = False
    tags = tuple(X + tag for tag in ('row', 'col', 'sheetProtection', 'protectedRange', 'mergeCell'))
    with view.archive.open(view.parts[sheet]) as stream:
        for _, node in etree.iterparse(stream, events=('end',), tag=tags, resolve_entities=False, no_network=True):
            if node.tag == X + 'row':
                row = int(node.attrib['r'])
                active = [rect for rect in bodies if rect.min_row <= row <= rect.max_row]
                if active and node.get('s', '0') not in locked:
                    raise ValueError(f'Unlocked output row {sheet}!{row}.')
                for cell in node.iterchildren(X + 'c'):
                    address = cell.attrib['r']
                    label = f'{sheet}!{address}'
                    formula = cell.find(X + 'f')
                    if formula is not None and 'ref' in formula.attrib:
                        span = area(formula.attrib['ref'], sheet)
                        if any(_overlap(span, rect) for rect in bodies):
                            raise ValueError(f'Formula at {label} covers an output or context.')
                    column, cell_row = coordinate_from_string(address)
                    if cell_row != row:
                        raise ValueError(f'Wrong worksheet row for {label}.')
                    col = column_index_from_string(column)
                    if not any(rect.min_col <= col <= rect.max_col for rect in active):
                        continue
                    if len(cell) or cell.get('t', 'n') != 'n':
                        raise ValueError(f'Expected a blank C0 position at {label}.')
                    if cell.get('s', '0') not in locked:
                        raise ValueError(f'Unlocked output or context at {label}.')
            elif node.tag == X + 'col':
                first, last = int(node.attrib['min']), int(node.attrib['max'])
                if node.get('style', '0') not in locked and any(
                        first <= rect.max_col and last >= rect.min_col for rect in bodies):
                    raise ValueError(f'Unlocked output columns on {sheet}.')
            elif node.tag == X + 'sheetProtection':
                if protected or node.get('sheet') not in ('1', 'true'):
                    raise ValueError(f'Invalid sheet protection on {sheet}.')
                protected = True
            else:
                key = 'sqref' if node.tag == X + 'protectedRange' else 'ref'
                for address in node.attrib[key].split():
                    span = area(address, sheet)
                    if any(_overlap(span, rect) for rect in bodies):
                        raise ValueError(f'Output area intersects {sheet}!{address}.')
            node.clear()
    if not protected:
        raise ValueError(f'Unprotected C0 sheet {sheet}.')


def inventory(view: FormulaView) -> dict:
    """Report exact layout and counts only when all output and context positions are empty."""
    if len(view.archive.namelist()) != len(set(view.archive.namelist())):
        raise ValueError('Duplicate C0 package part.')
    try:
        ranges = _bindings(view)
        sheets: dict[str, list[Area]] = defaultdict(list)
        for rect in ranges.values():
            sheets[rect.sheet].append(rect)
        if len({view.parts[name] for name in sheets}) != len(sheets):
            raise ValueError('Different output sheets cannot share a worksheet part.')
        locked = _locked_styles(view)
        for sheet, bodies in sheets.items():
            _check_sheet(view, sheet, bodies, locked)
    except (KeyError, etree.XMLSyntaxError) as error:
        raise ValueError(f'Missing or invalid C0 output part or attribute {error}.') from error

    def layout(names: dict[str, str]) -> dict:
        """Report the dimensions of each reviewed binding, including completely implicit ranges."""
        return {name: dict(target=target, rows=ranges[name].max_row - ranges[name].min_row + 1,
                           columns=ranges[name].max_col - ranges[name].min_col + 1, positions=ranges[name].size)
                for name, target in names.items()}

    output_sheets = sorted({ranges[name].sheet for name in OUTPUTS})
    outputs = sum(ranges[name].size for name in OUTPUTS)
    contexts = sum(ranges[name].size for name in CONTEXTS)
    if (len(OUTPUTS), len(output_sheets), outputs, len(CONTEXTS), contexts) != (15, 12, 657000, 4, 22 if 'Fund_List' in view.sheetnames else 18):
        raise ValueError('Unexpected C0 output or context dimensions.')
    return dict(outputs=layout(OUTPUTS), contexts=layout(CONTEXTS), output_positions=outputs,
                context_positions=contexts, output_sheets=output_sheets, protected_sheets=sorted(sheets))
