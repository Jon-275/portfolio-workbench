"""I16 observations of VBA's loaded input arrays, in K3 harness order.

Supply the typed-store dumps from the Calc driver's 'inputs' command after
CalculatePlan (base) or CalculateMarket (market). A full K3 loader echo is a
separate route and cannot replace a product read. The caller owns collection,
the ordered population, the host probe and the reviewed C0 pins.
"""
from __future__ import annotations

from collections.abc import Mapping, Sequence
from pathlib import Path

from cutover import inputs
from engine_fixture import decode_cell, encode_cell
from risk_engine import fact_fields as fields

HEADER = {'schema': 1, 'reader': 'VBA.EngineInputs', 'entry_accepted': False}
ROUTES = {
    'base': fields.BLOCKS[:fields.BLOCK_SOURCES],
    'market': fields.BLOCKS[:fields.BLOCK_MARKET],
    'facts': fields.BLOCKS,
    'payroll': fields.BLOCKS + fields.OPTIONAL_BLOCKS,
}


def _dimensions(label: str, rows: int, width: int) -> bool:
    """Apply the registry's block shapes, retaining actual variable lengths in the pin."""
    return rows > 0 and width > 0 and {
        'Plan': (rows, width) == (fields.PLAN_ROW_TOTAL, 1),
        'Law': (rows, width) == (fields.LAW_ROW_TOTAL, fields.LAW_COLUMN_TOTAL),
        'Mix': rows == fields.MIX_FIXED_ROWS + width,
        'OneOffs': width == 2,
        'Rules': (rows, width) == (fields.RULE_TOTAL, 1),
        'Sources': (rows, width) == (fields.SOURCE_ROW_TOTAL, fields.SOURCE_COLUMN_TOTAL),
        'Market': rows >= fields.MARKET_FIXED_ROWS and width == 1,
        'View': (rows, width) == (1, 1),
        'Samples': width == 1,
        'Payroll': width == len(fields.LAYOUT_PAYROLL),
    }[label]


def _case(name: str, route: str, lines: list[str]) -> dict:
    """Validate each actual header and cell, keeping canonical transport tokens verbatim."""
    if route not in ROUTES or type(lines) is not list or not all(type(line) is str for line in lines):
        raise ValueError(f'{name}: invalid VBA input route or dump')
    at = 0
    shape = []
    for label in ROUTES[route]:
        try:
            _, _, height, width = lines[at].split(' ')
            rows, cols = int(height), int(width)
        except (IndexError, ValueError) as exc:
            raise ValueError(f'{name}: missing or invalid {label} header') from exc
        if lines[at] != f'block {label} {rows} {cols}' or not _dimensions(label, rows, cols):
            raise ValueError(f'{name}: wrong block or size at {label}')
        shape.append([label, rows, cols])
        at += 1
        end = at + rows * cols
        if end > len(lines):
            raise ValueError(f'{name}: incomplete {label} block')
        for pos in range(at, end):
            token = lines[pos]
            try:
                if encode_cell(decode_cell(token)) != token:
                    raise ValueError('Noncanonical token')
            except ValueError as exc:
                row, col = divmod(pos - at, cols)
                raise ValueError(f'{name}: invalid token at {label}!R{row + 1}C{col + 1}') from exc
        at = end
    if at != len(lines):
        raise ValueError(f'{name}: unexpected extra input data')
    return dict(name=name, shape=shape, cells=at - len(shape), lines=lines, sha256=inputs._hash(lines))


def block_inventory(exports: Sequence[tuple[str, Path]], *, host_key: Mapping[str, object], route: str) -> dict:
    """Observe the ordered shipped and phase dumps, normalizing only file line endings."""
    host = inputs._host(host_key)
    if not isinstance(exports, Sequence) or isinstance(exports, (str, bytes)):
        raise ValueError('Expected an ordered sequence of named VBA dumps')
    inputs._names([name for name, _ in exports])
    cases = []
    for name, path in exports:
        if not path.is_file() or path.is_symlink():
            raise ValueError(f'{name}: missing or linked VBA dump')
        lines = path.read_text('ascii').removesuffix('\n').split('\n')
        cases.append(_case(name, route, lines))
    return dict(HEADER, host_key=host, route=route, workbooks=len(cases), cases=cases)


def _validate(record: dict) -> list[str]:
    """Reconstruct summaries and refuse an empty or ambiguous observation."""
    try:
        cases, route = record['cases'], record['route']
        if type(cases) is not list:
            raise ValueError('Expected ordered VBA input cases')
        names = [case['name'] for case in cases]
        inputs._names(names)
        rebuilt = [_case(case['name'], route, case['lines']) for case in cases]
        expected = dict(HEADER, host_key=inputs._host(record['host_key']), route=route,
                        workbooks=len(cases), cases=rebuilt)
        if inputs._canonical(expected) != inputs._canonical(record):
            raise ValueError('Changed VBA input evidence')
        return names
    except (KeyError, TypeError) as exc:
        raise ValueError('Malformed VBA input evidence') from exc


def compare_blocks(reference: dict, current: dict) -> None:
    """Compare two ordered dumps for one host, naming the first changed input cell."""
    if _validate(reference) != _validate(current):
        raise ValueError('VBA input cases or order changed')
    if (inputs._canonical(reference['host_key']) != inputs._canonical(current['host_key'])
            or reference['route'] != current['route']):
        raise ValueError('Different VBA host or reader route')
    for old, new in zip(reference['cases'], current['cases'], strict=True):
        name = old['name']
        if old['shape'] != new['shape']:
            raise ValueError(f'{name}: VBA input block dimensions changed')
        at = 0
        for label, rows, cols in old['shape']:
            at += 1
            for offset in range(rows * cols):
                if old['lines'][at + offset] != new['lines'][at + offset]:
                    row, col = divmod(offset, cols)
                    raise ValueError(f'{name}: VBA input changed at {label}!R{row + 1}C{col + 1}')
            at += rows * cols


def compare_readers(c0_python: dict, c0_vba: dict, stage_python: dict, stage_vba: dict) -> None:
    """Require both product readers to match their own pins for the same host and population."""
    inputs.compare_inputs(c0_python, stage_python)
    compare_blocks(c0_vba, stage_vba)
    if c0_vba['route'] not in ('base', 'market'):
        raise ValueError('A loader echo cannot establish the VBA workbook read')
    if (inputs._canonical(c0_python['host_key']) != inputs._canonical(c0_vba['host_key'])
            or [c['name'] for c in c0_python['cases']] != [c['name'] for c in c0_vba['cases']]):
        raise ValueError('Python and VBA observations must cover the same host, cases and order')
