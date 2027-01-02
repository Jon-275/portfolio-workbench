"""L04 Appendix index census for the generated OOXML. The removal it was written for is done (unit K9-5)."""

from hashlib import file_digest
from pathlib import Path, PurePosixPath
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

import ledger_fields
from xlsx_read import REL, q, text_content


HEADINGS = {
    'B3': 'Appendix',
    'B5': 'Open any sheet listed here. Tab colors show what each sheet is for.',
    'B6': 'Blue: your entries. Navy: results. Brown: tax rules. Slate: year by year. Gray: supporting data. '
          'Print Summary for the six-page report. Print Annual Detail separately for the full timeline.',
    'B8': 'Results and settings',
    'B16': 'Report detail',
    'B20': 'Annual schedules',
    'B26': 'Checks and comparisons',
    'B30': 'Calculation detail',
}

# Reviewed E6 index. These expectations are independent of the current report generator. Cutover unit
# K9-4 removed the nine entries of the trial model (B32 to B40 before it), and the link back to Summary
# moved up from B42 to B33. Unit K9-5 removed the last entry to retire, the conversion calculation (B25 before
# it), and the row above it that the build had blanked for the withdrawal calculation, so the entries below
# moved up two rows and the link back to Summary was at B31. Nothing is left to retire. Task cp6-u3 added the four
# engine sheets, each at the end of its group, and the link back to Summary
# was at B35. The tab cleanup of v1.8.0 took out the entries of the hidden sheets and of the sheet that left, and put the rest in the order
# of the tabs. It moved Appendix before Planning Metrics too, so the five sheets of results and settings are the first group. The fund list
# is the third entry of that group.
RETIRE: set[str] = set()
RETIRED_SHEETS = {'Funding_Calc', 'Targeting_Calc', 'Funding_Paths'}


def _heading(name: str) -> str:
    """Return the cell that heads a field of the ledger registry, as a link gives it."""
    field, = (item for item in ledger_fields.load() if item.name == name)
    return f"'{field.sheet}'!{field.column}{ledger_fields.HEADER_ROW}"


ROUTES = {
    'B9': ("'Planning Metrics'!A1", 'Planning metrics',
            'Savings benchmarks, retirement balances, taxes and healthcare.'),
    'B10': ("'Asset_Allocation'!A1", 'Investment mix',
            'The funds of the plan and the mix of each account.'),
    'B11': ("'Fund_List'!A1", 'Fund list',
            '35 US funds with fees, yields and volatility. Enter your own figures or add your own funds.'),
    'B12': ("'Income_Targeting'!A1", 'Roth conversion comparison',
            'Compare one year’s taxes, healthcare and withdrawals with a conversion.'),
    'B13': ("'Risk_Settings'!A1", 'Risk settings',
            'Spending cuts, early-loss tests and the number of market paths.'),
    'B14': ("'Tax_Tables'!A1", 'Tax rates and limits',
            'Federal and state rates, limits and credits, with their sources.'),
    'B17': ("'Annual Detail'!B2", 'Annual detail',
            'Income, spending, withdrawals, taxes and unpaid costs for every year.'),
    'B18': ("'Risk Results'!B2", 'Market risk detail',
            'Compare funding by path, early market losses and balances by age.'),
    'B21': ("'Cash_Flow'!A1", 'Annual cash flow',
            'Income, tax, spending, withdrawals and unpaid costs.'),
    'B22': ("'Projection'!A1", 'Full projection',
            'Year-by-year income, assets and portfolio balances.'),
    'B23': ("'Roth_Access'!A1", 'Roth account access',
            'Balances and available withdrawals by owner.'),
    'B24': ("'Healthcare'!A1", 'Healthcare',
            'Coverage, premiums and credits by person.'),
    'B27': ("'Checks'!A1", 'Model checks',
            'Reconcile cash, taxes, accounts and healthcare.'),
    'B28': ("'Conversion Detail'!A1", 'Conversion detail',
            'Tax, healthcare costs and withdrawals for each tested conversion.'),
    'B31': (_heading('year_policy.year'), 'Rules by year',
            'Tax brackets, limits and rates used in each year.'),
    'B32': (_heading('funding_detail.year'), 'Withdrawal detail',
            'How each year’s withdrawal was found, and any year that needs review.'),
    'B33': ("'Path_Ledger'!A1", 'One market path',
            'Yearly balances of one path, for the code you enter on that sheet.'),
    'B35': ('Summary!B3', 'Back to Summary',
            ''),
}


def _worksheets(archive: ZipFile, required: set[str], forbidden: set[str]) -> dict[str, str]:
    """Locate the Appendix and destination sheets from their actual workbook relationships."""
    workbook = ET.fromstring(archive.read('xl/workbook.xml'))
    sheets = workbook.findall(f'{q("sheets")}/{q("sheet")}')
    tabs = {sheet.attrib['name']: sheet for sheet in sheets}
    if len(tabs) != len(sheets) or forbidden.intersection(tabs):
        raise ValueError(f'Duplicate or retired worksheet in Appendix scope: {sorted(forbidden.intersection(tabs))}')
    relations = ET.fromstring(archive.read('xl/_rels/workbook.xml.rels'))
    by_id = {r.attrib['Id']: r for r in relations}
    if len(by_id) != len(relations):
        raise ValueError('Duplicate worksheet relationship')
    parts = {}
    for name in sorted(required):
        if name not in tabs or tabs[name].get('state', 'visible') != 'visible':
            raise ValueError(f'Appendix requires visible sheet {name}')
        relation = by_id[tabs[name].attrib[f'{{{REL}}}id']]
        target = relation.attrib['Target']
        part = target.lstrip('/') if target.startswith('/') else 'xl/' + target
        if (relation.get('Type') != REL + '/worksheet' or relation.get('TargetMode', 'Internal') != 'Internal'
                or part not in archive.namelist() or part in parts.values()):
            raise ValueError(f'Invalid Appendix worksheet relationship for {name}')
        parts[name] = part
    return parts


def _index(archive: ZipFile, part: str) -> tuple[dict[str, str], dict[str, str]]:
    """Read only the Appendix link elements, relationship part and visible inline labels."""
    sheet = PurePosixPath(part)
    rels = str(sheet.parent / '_rels' / (sheet.name + '.rels'))
    if rels in archive.namelist():
        for relation in ET.fromstring(archive.read(rels)):
            if relation.get('TargetMode') == 'External' or relation.get('Type', '').endswith('/hyperlink'):
                raise ValueError(f'Unexpected Appendix relationship {relation.get("Id")}')
    root = ET.fromstring(archive.read(part))
    links = {}
    for link in root.iter(q('hyperlink')):
        if set(link.attrib) != {'ref', 'location'} or link.attrib['ref'] in links:
            raise ValueError('Unexpected or duplicate hyperlink in Appendix')
        links[link.attrib['ref']] = link.attrib['location']
    labels = {}
    seen = set()
    for row in root.findall(f'{q("sheetData")}/{q("row")}'):
        for cell in row.findall(q('c')):
            ref = cell.attrib['r']
            if ref in seen or ref.lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ') != row.get('r'):
                raise ValueError(f'Duplicate or misplaced Appendix!{ref}')
            seen.add(ref)
            if not len(cell):
                continue  # Styled but empty cells remain after a link is retired.
            inline = cell.find(q('is'))
            if (cell.get('t') != 'inlineStr' or inline is None or len(cell) != 1
                    or row.get('hidden') in ('1', 'true')):
                raise ValueError(f'Expected visible inline text at Appendix!{ref}')
            labels[ref] = text_content(inline)
    return links, labels


def _landing(archive: ZipFile, part: str, address: str) -> None:
    """Read just the top rows to reject a removed or blank destination on a surviving sheet."""
    with archive.open(part) as stream:
        for _, row in ET.iterparse(stream):
            if row.tag != q('row'):
                continue
            if row.get('r') != address.lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ'):
                if int(row.attrib['r']) > 3:
                    break
                continue
            cell = row.find(f"{q('c')}[@r='{address}']")
            if (cell is not None and row.get('hidden') not in ('1', 'true')
                    and cell.get('t') != 'e' and ''.join(cell.itertext()).strip()):
                return
            break
    raise ValueError(f'Dead Appendix destination {part}!{address}')


def inventory(path: Path, *, removed: bool = False) -> dict:
    """Bind the 18 routes to the bytes read from this package; ``removed`` also requires each landing cell."""
    routes = {ref: entry for ref, entry in ROUTES.items() if not removed or ref not in RETIRE}
    targets = {}
    for location, _, _ in routes.values():
        name, address = location.split('!')
        targets[name.strip("'")] = address
    forbidden = set(RETIRED_SHEETS)
    try:
        with path.open('rb') as stream, ZipFile(stream) as archive:
            if len(archive.namelist()) != len(set(archive.namelist())):
                raise ValueError('Duplicate workbook parts')
            parts = _worksheets(archive, {'Appendix', *targets}, forbidden)
            links, labels = _index(archive, parts['Appendix'])
            if removed:
                for name, address in targets.items():
                    _landing(archive, parts[name], address)
            stream.seek(0)
            digest = file_digest(stream, 'sha256').hexdigest()
    except (KeyError, BadZipFile, ET.ParseError) as exc:
        raise ValueError(f'Invalid Appendix package: {exc}') from exc

    expected = dict(HEADINGS)
    for ref, (_, title, detail) in routes.items():
        expected[ref] = title
        if detail:
            expected['E' + ref[1:]] = detail
    for actual, wanted in ((links, {key: route[0] for key, route in routes.items()}), (labels, expected)):
        changed = sorted(ref for ref in actual.keys() | wanted.keys() if actual.get(ref) != wanted.get(ref))
        if changed:
            raise ValueError(f'Changed or orphaned Appendix entries: {changed}')
    entries = {ref: [links[ref], labels[ref], labels.get('E' + ref[1:], '')] for ref in routes}
    return dict(book=digest, removed=removed, links=len(entries), all_entries=entries,
                retire={key: entry for key, entry in entries.items() if key in RETIRE},
                headings={ref: labels[ref] for ref in HEADINGS})
