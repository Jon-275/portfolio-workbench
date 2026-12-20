"""Check each product report in memory, and the remaining workbook across two full saves."""

from collections import Counter
from collections.abc import Mapping, Sequence
from hashlib import sha256
import json
import math
from pathlib import Path
import sys
from typing import Any

import calc_binary
import candidate_layout
import engine_candidate_workbook as candidate
import engine_fixture as fixture
import engine_fixture_workbook as saved
import engine_parity as parity
import engine_state_calc as calc
import python_baseline as baseline
import saved_ledger
import shared_state_baseline
from risk_engine import annual, ledger, ledger_view
from risk_engine.facts import plan_facts
from risk_engine.plan_inputs import load_plan_inputs
from package_macro import verify_engine_candidate
from xlsx_values import write_values

Key = tuple[str, int, str]


def cases() -> dict[str, dict[str, dict[str, object]]]:
    """The unchanged opening example and each of the recorded third-slot plans."""
    matrix = shared_state_baseline.CASES
    result = {baseline.EXAMPLE: {}, **{case.name: case.overrides() for case in matrix}}
    if len(matrix) != 12 or len(result) != 13:
        raise ValueError('The base population has changed.')
    return result


def rectangle(file: Path, keys: list[Key], expected: Mapping[Key, Any]) -> dict[Key, Any]:
    """Match every UNO cell directly against the typed binary transport, including blanks."""
    tokens = file.read_text('ascii').splitlines()
    if len(tokens) != len(keys) or len(set(keys)) != len(keys):
        raise ValueError(f'{file.name}: wrong rectangle.')
    found = {}
    for key, token in zip(keys, tokens, strict=True):
        want = fixture.encode_cell(expected[key])
        if token != want:
            raise ValueError(f'{key}: {token!r} differs from {want!r}.')
        found[key] = fixture.decode_cell(token)
    return found


def unchanged(before: saved.Cells, after: saved.Cells, permitted: set[tuple[str, str]]) -> int:
    """Check formulas, literal types and values outside the allowed changes, ignoring formula caches."""
    keys = (before.keys() | after.keys()) - permitted
    for key in keys:
        if key not in before or key not in after:
            raise ValueError(f'Cell appeared or disappeared at {key}.')
        a, expr = before[key]
        b, other = after[key]
        if expr != other or (expr is None and (type(a) is not type(b) or a != b)):
            raise ValueError(f'Unexpected change at {key}.')
    return len(keys)


def financial_checks(cells: Mapping[Key, Any], years: Sequence[Any]) -> int:
    """Reconcile posted requests, access, payment, walk counters, short flags and absent capital."""
    columns = {name.split('.', 1)[1]: item.column for name, item in ledger.BY_NAME.items()
               if item.sheet == 'Funding_Detail'}
    blanks = 0
    for i, result in enumerate(years):
        row = 5 + i
        record = result.ledger['funding']
        def draw(letter: str, row: int = row) -> float:
            """Read a published projection amount."""
            return float(cells['Projection', row + 1, letter])

        selected, mandatory = float(record.selected_draw), draw('T')
        values = [draw(c) for c in 'VWY']
        if abs(values[0] + values[1] + values[2] - selected) > 4 * math.ulp(max(1., abs(selected), *map(abs, values))):
            raise ValueError(f'Draw discrepancy in year {i + 1}.')
        if record.kind == 'mandatory' and not (0 < mandatory == selected == values[0] + values[1] + values[2]):
            raise ValueError('Mandatory-only draw changed.')
        checks = dict(legal_kind=record.kind, only_draw_is_m=float(record.kind == 'mandatory'),
                      edge_cent=float(record.kind == 'edge_cent'), exhaustion_point=float(record.kind == 'exhaustion'),
                      passes=float(len(result.walk)), short=float(result.short),
                      status='Unfunded' if result.unfunded else 'Funded', selected_draw=selected,
                      posted_request=0. if selected == mandatory else selected,
                      posted_lower_request=0. if float(record.lower) == mandatory else float(record.lower),
                      conversion_pass=float(record.convert))
        for field in ledger_view.COUNTER_NAMES:
            checks[field + '_all_passes'] = sum(getattr(step, field) for step in result.walk)
            checks[field + '_settled_pass'] = getattr(result.walk[-1], field)
        for field, value in checks.items():
            if cells['Funding_Detail', row, columns[field]] != value:
                raise ValueError(f'Incorrect {field} at {row}.')
        if (cells['Funding_Detail', row, columns['shortfall_reason']] is not None) != (
                result.unfunded and 0 < result.nominal_shortfall < annual.SHORTFALL):
            raise ValueError('Shortfall reason does not agree with the posted amount.')
        absent = i == 0 or float(cells['Projection', row, 'BH']) + draw('BO') == 0
        if (cells['Projection', row + 1, 'BP'] is None) != absent:
            raise ValueError(f'Wrong implied return availability at {row + 1}.')
        blanks += int(absent)
    return blanks


def price(inputs: Any) -> tuple[Any, Sequence[Any]]:
    """Independently run the annual model with the base returns and obtain written rows."""
    model = annual.AnnualModel.from_facts(inputs, plan_facts(inputs))
    years = model.run(model.baseline_returns, audit=True).years
    return ledger_view.written_view(model, years), years


def check_saved(folder: Path, keys: set[Key], view: Any) -> int:
    """The only permitted literal writes are the seven rectangles, shape and stored context."""
    before, after = (saved.read_cells(folder / (tag + '.xlsx')) for tag in ('before', 'after'))
    state = 'Engine_State'
    if after[state, 'B2'][0] != 'current' or after[state, 'B3'][0] not in ('', None):
        raise ValueError('Status or banner after publication is incorrect.')
    for letter in 'BCDEFG':
        current = after[state, letter + '13'][0]
        stored, expression = after[state, letter + '14']
        if not isinstance(current, str) or not current or current != stored or expression is not None:
            raise ValueError(f'Published context differs at {letter}14.')
    shape = [after.get((state, f'B{r}'), (None, None))[0] for r in range(6, 11)]
    if shape != [None, None, view.rows + 1, view.cells['Projection', 5, 'C'], view.cells['Projection', 5 + view.rows, 'C']]:
        raise ValueError(f'Unexpected output shape {shape!r}.')
    permitted = {(sheet, f'{col}{r}') for sheet, r, col in keys}
    permitted.update((state, f'B{r}') for r in range(6, 11))
    permitted.update((state, col + '14') for col in 'BCDEFG')
    if saved.read_protection(folder / 'before.xlsx') != saved.read_protection(folder / 'after.xlsx'):
        raise ValueError('Sheet protection changed.')
    return unchanged(before, after, permitted)


def check_zero_notice(message: str, locations: Sequence[Key]) -> None:
    """Require each normalized cell, with its count, and no invented notice."""
    names = ', '.join(f'{s}!{col}{row}' for s, row, col in locations)
    expected = f'{len(locations)} negative zeros written as zero at {names}.'
    if message.count('negative zeros written') != int(bool(locations)) or (locations and expected not in message):
        raise ValueError('The zero disclosure does not name the normalized cells.')


def verify_plan(folder: Path, plan: Path, name: str, message: str) -> dict[str, Any]:
    """Read independent plan data, actual input blocks and all live values, then both saves."""
    inputs = load_plan_inputs(plan)
    view, years = price(inputs)
    recorded = saved_ledger.plan_inputs(baseline.read(name))
    if recorded.state_policy.jurisdiction != inputs.state_policy.jurisdiction:
        raise ValueError(f'{name}: wrong jurisdiction.')
    reference, _ = price(recorded)
    check_zero_notice(message, reference.negative_zeros)
    if view.cells.keys() != reference.cells.keys() or any(
            fixture.encode_cell(value) != fixture.encode_cell(reference.cells[key]) for key, value in view.cells.items()):
        raise ValueError(f'{name}: plan differs from the recorded case.')
    blocks = fixture.base_blocks(recorded)
    fixture.write_blocks(folder / 'want.txt', blocks)
    want, got = ((folder / f).read_text('ascii').splitlines() for f in ('want.txt', 'loaded.txt'))
    if want != got:
        first = next((i for i, (a, b) in enumerate(zip(want, got)) if a != b), min(len(want), len(got)))
        raise ValueError(f'{name}: loaded block line {first + 1}: {want[first:first+1]} vs {got[first:first+1]}')
    cells = {}
    by_sheet = {}
    for sheet, columns in candidate_layout.headers().items():
        keys = [(sheet, row, letter) for row in range(5, 131) for letter, _ in columns]
        cells.update(rectangle(folder / (sheet + '.txt'), keys, view.cells))
        by_sheet[sheet] = len(keys)
    if len(cells) != 52164 or cells.keys() != view.cells.keys():
        raise ValueError('Incomplete report coverage.')
    counts = Counter(fixture.encode_cell(value)[0] for value in cells.values())
    return dict(name=name, years=len(years), cells=len(cells), by_sheet=by_sheet, types=dict(counts),
                loaded=len(want) - len(blocks), blank_returns=financial_checks(cells, years),
                outside=check_saved(folder, set(cells), view), negative_zeros=len(view.negative_zeros))


def run_one(book: Path, name: str, folder: Path) -> dict[str, Any]:
    """Use a fresh candidate and capture actual calculations before serialization."""
    overrides = cases()[name]
    folder.mkdir(parents=True, exist_ok=False)
    plan = folder / 'plan.xlsm'
    write_values(book, plan, overrides)
    verify_engine_candidate(plan)
    profile, run = folder / 'profile', folder / 'captured'
    created = parity.create_profile(profile)
    if created.status != 'done':
        raise ValueError(created)
    calc_binary.install(profile)
    commands = ['save before.xlsx', 'call CalculatePlan', 'inputs loaded.txt', 'status posted']
    commands.extend(f'reports {sheet} 5 130 1 {len(cols)} {sheet}.txt' for sheet, cols in candidate_layout.headers().items())
    result = calc.run_commands(profile, plan, run, [*commands, 'save after.xlsx'], limit=420)
    if result.outcome.status != 'done' or not any(
            item.startswith('call CalculatePlan -> done|') for item in result.results) or 'status posted current' not in result.results:
        raise ValueError(result)
    message, = (line for line in result.results if line.startswith('call CalculatePlan -> done|'))
    record = verify_plan(run, plan, name, message)
    record.update(seconds=result.outcome.seconds, workbook=sha256(plan.read_bytes()).hexdigest())
    return record


def run(out: Path, names: list[str]) -> None:
    """Record per-plan evidence. A selection is always identified as partial coverage."""
    chosen = names or list(cases())
    if len(set(chosen)) != len(chosen) or set(chosen) - cases().keys():
        raise ValueError('Unknown or repeated plan.')
    out.mkdir(parents=True, exist_ok=False)
    book = candidate.candidate()
    before = sha256(book.read_bytes()).hexdigest()
    tree = candidate.tree_hash()
    reports = []
    for name in chosen:
        result = run_one(book, name, out / name)
        reports.append(result)
        print(result, flush=True)
    if sha256(book.read_bytes()).hexdigest() != before or tree != candidate.tree_hash():
        raise ValueError('The source workbook or build inputs changed.')
    receipt = dict(build=before, tree=tree, host=parity.soffice_version(), complete=set(chosen) == cases().keys(),
                   reports=reports, cells=sum(row['cells'] for row in reports), years=sum(row['years'] for row in reports))
    with (out / 'receipt.json').open('x') as handle:
        json.dump(receipt, handle, indent=2)


if __name__ == '__main__':
    run(Path(sys.argv[1]).resolve(), sys.argv[2:])
