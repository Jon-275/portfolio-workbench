"""L04 Appendix index census for the generated OOXML, before and after removal."""

from hashlib import file_digest
from pathlib import Path, PurePosixPath
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from xlsx_read import REL, q, text_content


HEADINGS = {
    'B3': 'Appendix',
    'B5': 'Inspect the schedules, source data and calculations behind your plan.',
    'B6': 'Print Summary for the six-page report. Print Annual Detail separately for the full timeline.',
    'B8': 'Report detail',
    'B12': 'Annual schedules',
    'B18': 'Calculation checks',
    'B21': 'Supporting data and calculations',
    'B28': 'Market trial calculations',
}

# Reviewed E6 index. These expectations are independent of the current report generator.
RETIRE = {'B25', *(f'B{row}' for row in range(32, 41))}
ROUTES = {
    'B9': ("'Annual Detail'!B2", 'Annual detail',
            'Income, spending, withdrawals, taxes and unpaid costs for every year.'),
    'B10': ("'Risk Results'!B2", 'Market risk detail',
            'Compare funding by path, early market losses and balances by age.'),
    'B13': ("'Cash_Flow'!A1", 'Annual cash flow',
            'Income, tax, spending, withdrawals and unpaid costs.'),
    'B14': ("'Projection'!A1", 'Full projection',
            'Year-by-year income, assets and portfolio balances.'),
    'B15': ("'Roth_Access'!A1", 'Roth account access',
            'Balances and available withdrawals by owner.'),
    'B16': ("'Healthcare'!A1", 'Healthcare',
            'Coverage, premiums and credits by person.'),
    'B19': ("'Checks'!A1", 'Model checks',
            'Reconcile cash, taxes, accounts and healthcare.'),
    'B22': ("'Conversion Detail'!A1", 'Conversion detail',
            'Tax, healthcare costs and withdrawals for each tested conversion.'),
    'B23': ("'Report_Data'!AK1", 'Report data',
            'Source values for the plan and its chart.'),
    'B25': ("'Targeting_Calc'!BF1", 'Conversion calculation',
            'The funding trials for the conversion comparison.'),
    'B26': ("'Risk_Data'!A1", 'Market risk data',
            'Saved simulation results and their input comparison.'),
    'B29': ("'Funding_Paths'!A1", 'Funding paths',
            'Annual income, withdrawals and unpaid costs for the low, median and high paths.'),
    'B30': ("'Funding_Path_Data'!A1", 'Funding path source data',
            'Saved annual values for the three paths. Money is in each year’s dollars.'),
    'B31': ("'Risk_Trials'!A1", 'Market trials',
            'Native Excel results for paired market paths and stresses.'),
    'B32': ("'Market_Paths'!A1", 'Market path and prices',
            'Returns, inflation and spending cuts for a selected trial.'),
    'B33': ("'Random_Numbers'!A1", 'Random number method',
            'Visible trial seeds, state transitions and uniform draws.'),
    'B34': ("'Trial_Inputs'!A1", 'Trial assumptions',
            'Linked plan inputs and the selected stress overrides.'),
    'B35': ("'Trial_Cash_Flow'!A1", 'Trial cash flow',
            'Income, draws, taxes, spending and unpaid costs.'),
    'B36': ("'Trial_Projection'!A1", 'Trial projection',
            'Balances and account activity for the selected path.'),
    'B37': ("'Trial_Roth_Access'!A1", 'Trial Roth access',
            'Owner-specific availability and Roth balance changes.'),
    'B38': ("'Trial_Healthcare'!A1", 'Trial healthcare',
            'Coverage costs, credits and additional medical reserves.'),
    'B39': ("'Trial_Checks'!A1", 'Trial checks',
            'Annual reconciliation for the selected path.'),
    'B40': ("'Trial_Funding_Calc'!A1", 'Trial withdrawal calculation',
            'The same annual withdrawal and tax solver used by the main plan.'),
    'B42': ('Summary!B3', 'Back to Summary',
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
    """Bind the 24 original or 14 retained routes to the bytes read from this package."""
    routes = {ref: entry for ref, entry in ROUTES.items() if not removed or ref not in RETIRE}
    targets = {}
    for location, _, _ in routes.values():
        name, address = location.split('!')
        targets[name.strip("'")] = address
    forbidden = {'Funding_Calc'}
    if removed:
        forbidden.update(ROUTES[key][0].split('!')[0].strip("'") for key in RETIRE)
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
