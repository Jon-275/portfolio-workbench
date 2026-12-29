"""Build I15's historical cell-to-record map from the two recorded v1.7 ledgers."""
from __future__ import annotations

from collections import Counter
from hashlib import sha256
import re
from pathlib import Path

from audit_cases import RECONCILED
from cutover.movements import decode, read, require
from python_baseline import uncell


def addresses(audit: dict) -> set[tuple[str, str]]:
    """Return the recorded sparse coordinates for one posting."""
    return {(sheet, column) for sheet, columns in audit.items() for column in columns}


def address_map(fields: list[dict], audit: dict) -> list[tuple[str, str, str]]:
    """Join once by release letter, retaining registry order for the matrix."""
    wanted = addresses(audit)
    result = [(f['sheet'], f['v170_column'], f['name']) for f in fields
              if (f['sheet'], f['v170_column']) in wanted]
    require(len(result) == len(wanted) == len({name for _, _, name in result})
            and {(s, c) for s, c, _ in result} == wanted, 'Incomplete or ambiguous v1.7 audit map')
    return result


def encoded(value: object) -> object:
    """Keep the exact binary representation of a historical numeric cell."""
    value = uncell(value)
    return float(value).hex() if type(value) in (int, float) else value


def household(case: dict, model: dict, ledger: dict, fields: list) -> dict:
    """Align the first posting after the opening and retain each separate checked cell."""
    name = 'audit-' + case['id'].replace('/', '-')
    for data in (ledger, model):
        require((data['household'], data['kind'], data['key']) == (name, 'audit', case['id']),
                f'{name}: wrong archive record')
    cells = ledger['cells']
    years = model['ledger']['years']
    dates = [y['year'] for y in years]
    require(ledger['first_row'] == 5 and 0 < len(years) <= 125
            and dates == list(range(dates[0], dates[0] + len(years)))
            and list(map(uncell, cells['Projection']['B'])) == [dates[0] - 1, *dates],
            f'{name}: opening or posting years differ')
    wanted = {(s, c) for s, c, _ in fields}
    rows, findings, checks = [], [], []
    for index, year in enumerate(years):
        audit = year['audit']
        require(addresses(audit) == wanted, f'{name}: changed audit fields in {dates[index]}')
        row = []
        for sheet, column, field in fields:
            values = cells[sheet][column]
            calc = values[index + 1] if index + 1 < len(values) else None
            expected = audit[sheet][column]
            left, right = uncell(calc), uncell(expected)
            if type(left) in (int, float) and type(right) in (int, float):
                equal = abs(left - right) < RECONCILED
            else:
                equal = left == right and type(left) is type(right)
            if not equal:
                findings.append(dict(field=field, cell=f'{sheet}!{column}{index + 6}',
                                     year=dates[index], calc=calc, python=expected))
            row.append(encoded(calc))
        rows.append(row)
    for check in case['checks']:
        match = re.fullmatch(r'(\w+)!([A-Z]+)([1-9]\d*)', check['cell'])
        if not match:
            raise ValueError(f'{name}: invalid coordinate {check["cell"]}')
        sheet, column, number = match.groups()
        index = int(number) - 6
        path = None
        if (sheet, column) in wanted and 0 <= index < len(years):
            path = f'ledger.years[{index}].audit.{sheet}.{column}'
        item = dict(check, path=path, recorded=encoded(check['v170']))
        if sheet in cells:
            values = cells[sheet][column]
            require(-1 <= index < len(years), f'{name}: check outside ledger')
            item['ledger_value'] = encoded(values[index + 1] if index + 1 < len(values) else None)
        checks.append(item)
    widths = Counter(s for s, _ in wanted)
    unmapped = {s: (len(cols) - widths[s]) * len(years) for s, cols in cells.items()}
    return dict(id=case['id'], household=name, years=dates, mapped=len(fields) * len(years),
                unmapped=unmapped, values=rows, findings=findings, checks=checks)


def audit_inventory(root: Path) -> dict:
    """Report the map and its limits. The original recorder did not identify the Calc build."""
    sources = {}

    def load(relative: str, expected: str | None = None) -> dict:
        """Keep source digests alongside the derived coordinates."""
        data = read(root / relative, expected)
        sources[relative] = sha256(data).hexdigest()
        return decode(relative, data)

    cases = load('tests/audit/v170_cases.json')['cases']
    registry = load('contracts/ledger_fields.json')['fields']
    names = {'audit-' + c['id'].replace('/', '-') for c in cases}
    require(len(names) == len(cases) == 23, 'Expected 23 distinct audit cases')
    archives = {}
    for kind in ('ledger', 'python'):
        folder = f'tests/golden/{kind}_v170'
        manifest = load(folder + '/MANIFEST.json')
        audit = [r for r in manifest['households'] if r['kind'] == 'audit']
        require(len(audit) == len(names) and {r['household'] for r in audit} == names,
                f'{kind}: audit households differ')
        archives[kind] = {r['household']: load(folder + '/' + r['household'] + '.json.gz', r['sha256'])
                          for r in audit}
    layouts = {}
    extra = {('Projection', c) for c in ('AS', 'AT', 'CC', 'CD')}
    state_cases = {'other/oregon', 'control/smaller', 'edge/oregon'}
    common = addresses(archives['python']['audit-age-base']['ledger']['years'][0]['audit'])
    require(len(common) == 96 and not common.intersection(extra), 'Changed base audit layout')
    rows = []
    unmapped = Counter()
    for case in cases:
        name = 'audit-' + case['id'].replace('/', '-')
        model = archives['python'][name]
        first = model['ledger']['years'][0]['audit']
        layout = 'state' if case['id'] in state_cases else 'common'
        wanted = common | extra if layout == 'state' else common
        require(addresses(first) == wanted, f'{name}: unrecognized audit layout')
        if layout not in layouts:
            layouts[layout] = address_map(registry, first)
        row = household(case, model, archives['ledger'][name], layouts[layout])
        row['layout'] = layout
        unmapped.update(row['unmapped'])
        rows.append(row)
    checks = [c for row in rows for c in row['checks']]
    require(len(checks) == 190 and all(c['status'] in ('fixed', 'control', 'refused') for c in checks),
            'Invalid audit check population')
    years = sum(len(row['years']) for row in rows)
    summary = dict(households=len(rows), years=years, fields={k: len(v) for k, v in layouts.items()},
                   design_estimate=96 * years, state_additional=4 * sum(
                       len(row['years']) for row in rows if row['layout'] == 'state'),
                   mapped=sum(row['mapped'] for row in rows), unmapped=dict(unmapped),
                   findings=sum(len(row['findings']) for row in rows), checks=len(checks),
                   checks_by_status=dict(Counter(c['status'] for c in checks)),
                   checks_outside_ledger=sum('ledger_value' not in c for c in checks))
    summary['expected'] = summary['design_estimate'] + summary['state_additional']
    summary['map_complete'] = summary['mapped'] == summary['expected'] and not summary['findings']
    return dict(schema=1, entry_accepted=False, calc_version=None, sources=sources, summary=summary,
                opening_row=5, first_posting=6, layouts=layouts, cases=rows)
