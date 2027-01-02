"""Check each product report in memory, and the remaining workbook across two full saves."""

from collections import Counter
from collections.abc import Mapping, Sequence
from dataclasses import replace
from hashlib import sha256
import json
import math
import platform
import re
from pathlib import Path
import sys
from types import MappingProxyType
from typing import Any

import calc_binary
import candidate_layout
import engine_candidate_workbook as candidate
import engine_fixture as fixture
import engine_fixture_workbook as saved
import engine_parity as parity
import engine_quote_fixture
import engine_state_calc as calc
import fund_overlay
import input_order
import python_baseline as baseline
import python_baseline_model
import saved_ledger
import shared_state_baseline
import tab_cleanup
from risk_engine import annual, ledger, ledger_view
from risk_engine.facts import plan_facts
from risk_engine.plan_inputs import PlanInputs, load_plan_inputs
from package_macro import verify_engine_candidate
from xlsx_values import write_values

Key = tuple[str, int, str]


def cases(version: str = input_order.NATIVE_VERSION) -> dict[str, dict[str, dict[str, object]]]:
    """The recorded opening example and each of the recorded third-slot plans, entered on a layout version."""
    matrix = shared_state_baseline.CASES
    example = fund_overlay.with_classes({}) if version == input_order.NATIVE_VERSION else {}
    result = {baseline.EXAMPLE: example, **{case.name: case.overrides(version, confirmed=True) for case in matrix}}
    if len(matrix) != 12 or len(result) != 13:
        raise ValueError('The base population has changed.')
    return result


# Notes on Tax_Tables that this release has and v1.7.0 had otherwise (cp6-u1, and those on the deduction from age 65 and on HSA earnings).
CORRECTED_LAW = {'D76': 'Qualified dividends, including reinvested amounts, count for NIIT. Your own yield for a fund goes on Fund_List, column L.',
                 'A25': 'Deduction for age 65+, per person (for reference)',
                 'D25': 'The plan includes this deduction. It reads the amounts from the table further down this sheet.',
                 'A47': 'California excludes Social Security and taxes capital gains as ordinary income. The model adds back HSA '
                        'contributions. Annual California tax on HSA earnings is excluded.'}


# The rows of the spouse's Social Security benefit and of what that amount means.
SPOUSE_BENEFIT, SPOUSE_BASIS = 146, 149

# The row of a scenario's name, and the names of scenarios 2 and 3 in v1.7.0 with those this release gives them. No rule reads a name.
NAME_ROW = 7
SCENARIO_NAMES = {'Retire at 65': 'California couple, retire at 65', 'Spend 10% less': 'California couple, spend less'}


def with_new_name(values: Mapping[int, Any]) -> dict[int, Any]:
    """Return the rows of a recorded scenario with the name this release gives it."""
    return {**values, NAME_ROW: SCENARIO_NAMES.get(values[NAME_ROW], values[NAME_ROW])}


def recorded_inputs(name: str) -> PlanInputs:
    """Return the inputs a case has once ``cases`` is entered, from its record and not from the workbook.

    The recorded 75 is a start age of required withdrawals only where the case enters it, as Oregon's does; elsewhere it
    is what v1.7.0 filled in, and the row is blank.
    """
    typed = input_order.ENTRIES[f'F{input_order.START_AGE_ROW}'] in cases()[name].get(input_order.SHEET, {})
    return on_the_sheets(python_baseline_model.inputs(baseline.read(name), typed=typed))


def on_the_sheets(recorded: PlanInputs) -> PlanInputs:
    """Return a recorded plan with what this release's own sheets hold beside it.

    A note and a scenario's name are this release's, and the cells the tab cleanup cleared are gone. No rule reads either. What a spouse's benefit means
    (cp5-h1-3) stays blank where the plan enters no such benefit, as in the example.
    """
    values = with_new_name(recorded.values) | ({} if recorded.values.get(SPOUSE_BENEFIT) else {SPOUSE_BASIS: None})
    cleared = tab_cleanup.cleared_values()
    law = {cell: value for cell, value in {**recorded.law, **CORRECTED_LAW}.items() if cell not in cleared}
    return replace(fund_overlay.as_funds(recorded), law=MappingProxyType(law), values=MappingProxyType(values))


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


def financial_checks(cells: Mapping[Key, Any], path: annual.PathResult) -> dict[str, Any]:
    """Reconcile posted requests, access, payment, walk counters, short flags and absent capital."""
    columns = {name.split('.', 1)[1]: item.column for name, item in ledger.BY_NAME.items()
               if item.sheet == 'Funding_Detail'}
    blanks = 0
    totals = Counter()
    legal = Counter()
    exceptions = {}
    zero_gaps = []
    small_capital = []
    first_short = None
    for i, result in enumerate(path.years):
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
        legal[record.kind] += 1
        if record.kind != 'whole':
            exceptions[result.year] = record.kind
        if result.unfunded and result.nominal_shortfall == 0:
            zero_gaps.append(result.year)
        if record.kind == 'whole' and not selected.is_integer():
            raise ValueError('Fractional draw marked as a whole dollar.')
        pooled = record.kind != 'not_checked'
        checks = dict(legal_kind=record.kind, only_draw_is_m=float(record.kind == 'mandatory'),
                      edge_cent=float(record.kind == 'edge_cent'), exhaustion_point=float(record.kind == 'exhaustion'),
                      passes=float(len(result.walk)), short=float(result.short),
                      status='Unfunded' if result.unfunded else 'Funded', selected_draw=selected,
                      posted_request=0. if pooled and selected == mandatory else selected,
                      posted_lower_request=0. if pooled and float(record.lower) == mandatory else float(record.lower),
                      conversion_pass=float(record.convert))
        for field in ledger_view.COUNTER_NAMES:
            checks[field + '_all_passes'] = sum(getattr(step, field) for step in result.walk)
            checks[field + '_settled_pass'] = getattr(result.walk[-1], field)
        for field, value in checks.items():
            if cells['Funding_Detail', row, columns[field]] != value:
                raise ValueError(f'Incorrect {field} at {row}.')
        if first_short is None and cells['Funding_Detail', row, columns['short']]:
            first_short = cells['Funding_Detail', row, columns['age']]
        for field in ledger_view.COUNTER_NAMES:
            totals[field] += cells['Funding_Detail', row, columns[field + '_all_passes']]
        reason = None
        if result.unfunded and 0 < result.nominal_shortfall < annual.SHORTFALL:
            reason = ('between whole dollars' if result.walk[-1].between_dollars else 'shortfall under one cent')
        if cells['Funding_Detail', row, columns['shortfall_reason']] != reason:
            raise ValueError('Shortfall reason does not agree with the settled pass.')
        capital = float(cells['Projection', row, 'BH']) + draw('BO')
        actual = cells['Projection', row + 1, 'BP']
        if i == 0 or capital == 0:
            if actual is not None:
                raise ValueError(f'Expected a blank return at {row + 1}.')
            blanks += 1
            continue
        expected = draw('BH') / capital - 1.
        if capital >= 1 and not any(result.ledger['rates']) and abs(expected) <= math.ulp(1.):
            expected = 0.
        if actual != expected:
            raise ValueError(f'Wrong implied return at {row + 1}.')
        if abs(capital) < 1:
            small_capital.append(dict(year=result.year, capital=capital, implied_return=actual))
    counters = path.walk
    if first_short != path.first_failure_age or any(
            totals[name] != getattr(counters, name) for name in ledger_view.COUNTER_NAMES):
        raise ValueError('Published shortfall age or pass totals differ from the path.')
    return dict(blank_returns=blanks, small_capital=small_capital, legal=dict(legal), exceptions=exceptions,
                unfunded_zero=zero_gaps, first_short=first_short, totals=dict(totals))


def price(inputs: Any) -> tuple[Any, annual.PathResult]:
    """Independently run the annual model with the base returns and obtain written rows."""
    model = annual.AnnualModel.from_facts(inputs, plan_facts(inputs))
    path = model.run(model.baseline_returns, audit=True)
    return ledger_view.written_view(model, path.years), path


def check_shape(cells: saved.Cells, years: int, first: float, last: float) -> None:
    """Only literal shape numbers and two genuinely empty cells can describe the publication."""
    for row, expected in enumerate((None, None, years + 1, first, last), 6):
        value, formula = cells.get(('Engine_State', f'B{row}'), (None, None))
        if formula is not None or value != expected or (expected is not None and type(value) not in (int, float)):
            raise ValueError(f'Unexpected publication shape at B{row}.')


Comparison = dict[tuple[str, str], str | float | None]
COMPARISON_KEYS = {('Engine_State', col + '105') for col in 'BCDEFGHIJ'}


def compares(source: str | None = None) -> bool:
    """Use the same runner source verified against the packaged candidate; reject half-wired phases."""
    if source is None:
        from vba_modules import ENGINE

        source = next(module.path for module in ENGINE if module.name == 'EngineRunner').read_text('ascii')
    phase = len(re.findall(r'^Public Function EngineRunner_LastPhases\(', source, re.M))
    call = len(re.findall(r'^\s*note = EngineCompare_Block\(kinds, values, ledgers\)', source, re.M))
    if (phase, call) not in ((0, 0), (1, 1)):
        raise ValueError('Unexpected comparison wiring in the verified runner.')
    return bool(phase)


def comparison_for(inputs: Any) -> Comparison:
    """The conversion reference was added with the two-phase runner. Preserve earlier base-only checks."""
    if not compares():
        return {}
    from conversion_reference import detail_cells

    return detail_cells(inputs)


def empty_comparison(cells: saved.Cells, expected: Comparison) -> None:
    """The first save must have no grid, summary, custom data or stored comparison identity."""
    if cells['Engine_State', 'B101'][0] != 'none' or any(
            cells.get(key, (None, None)) != (None, None) for key in expected.keys() | COMPARISON_KEYS):
        raise ValueError('Unexpected prior comparison in the fresh candidate.')


def check_comparison(cells: saved.Cells, expected: Comparison, status: str, prior: saved.Cells | None = None,
                     *, calc_changes: list[str] | None = None) -> saved.Cells:
    """Check every slot and the entire stored key. Calc amounts are checked by bits before serialization."""
    state = 'Engine_State'
    if len(expected) != 1210 or cells[state, 'B101'][0] != status:
        raise ValueError('Incomplete or incorrectly marked comparison.')
    frozen = {key: cells.get(key, (None, None)) for key in expected.keys() | COMPARISON_KEYS}
    if status == 'stale' and (not prior or frozen != prior):
        raise ValueError('The prior comparison changed during a base edit or fault.')
    for col in 'BCDEFGHIJ':
        held, formula = frozen[state, col + '105']
        if not isinstance(held, str) or not held or formula is not None:
            raise ValueError(f'Missing comparison literal at {col}105.')
        if status == 'current':
            identity = (cells[state, col + '14'][0] if col != 'J'
                        else ''.join(f'vn{n:.14E}|' for n in (0., 0., 250000.)))
            if held != cells[state, col + '104'][0] or identity != held:
                raise ValueError(f'Comparison identity changed at {col}105.')
    for key, value in expected.items():
        actual, expression = frozen[key]
        numeric = type(actual) in (float, int) and type(value) in (float, int)
        if expression is None and saved_ledger.same(value, actual):
            continue
        if expression is None and numeric and calc_changes is not None:
            calc_changes.append(f'{key[0]}!{key[1]}: {value!r} saved as {actual!r}')
            continue
        raise ValueError(f'{key}: expected comparison literal {value!r}, got {frozen[key]!r}.')
    return frozen


def check_live_comparison(folder: Path, expected: Comparison) -> None:
    """Read the entire Calc grid, including the hidden rows, before the document is saved."""
    keys = [('Conversion Detail', row, col) for row in range(5, 60) for col in 'ABCDEFGHIJKLMNOPQRSTUV']
    desired = {k: expected[k[0], f'{k[2]}{k[1]}'] for k in keys}
    rectangle(folder / 'conversion.txt', keys, desired)


def check_saved(folder: Path, keys: set[Key], view: Any, comparison: Comparison, changes: list[str]) -> int:
    """Permit only verified base and comparison ranges and their stored identities."""
    before, after = (saved.read_cells(folder / (tag + '.xlsx')) for tag in ('before', 'after'))
    state = 'Engine_State'
    if after[state, 'B2'][0] != 'current' or after[state, 'B3'][0] not in ('', None):
        raise ValueError('Status or banner after publication is incorrect.')
    for letter in 'BCDEFGHI':
        current = after[state, letter + '13'][0]
        stored, expression = after[state, letter + '14']
        if not isinstance(current, str) or not current or current != stored or expression is not None:
            raise ValueError(f'Published context differs at {letter}14.')
    check_shape(after, view.rows, view.cells['Projection', 5, 'C'], view.cells['Projection', 5 + view.rows, 'C'])
    permitted = {(sheet, f'{col}{r}') for sheet, r, col in keys}
    permitted.update((state, f'B{r}') for r in range(6, 11))
    permitted.update((state, col + '14') for col in 'BCDEFGHI')
    if comparison:
        empty_comparison(before, comparison)
        permitted.update(check_comparison(after, comparison, 'current', calc_changes=changes))
    if saved.read_protection(folder / 'before.xlsx') != saved.read_protection(folder / 'after.xlsx'):
        raise ValueError('Sheet protection changed.')
    return unchanged(before, after, permitted)


def check_zero_notice(message: str, locations: Sequence[Key]) -> None:
    """Require each normalized cell, with its count, and no invented notice."""
    places = Counter(f'{s}!{col}{row}' for s, row, col in locations)
    notices = re.findall(r'\b([0-9]+) negative zeros written as zero at ([^.]+)\.', message)
    if (message.count('negative zeros written') != int(bool(places)) or len(notices) != int(bool(places))
            or places and (int(notices[0][0]) != len(locations) or Counter(notices[0][1].split(', ')) != places)):
        raise ValueError('The zero disclosure does not name the normalized cells.')


def verify_plan(folder: Path, plan: Path, name: str, message: str) -> dict[str, Any]:
    """Read independent plan data, actual input blocks and all live values, then both saves."""
    inputs = load_plan_inputs(plan)
    view, path = price(inputs)
    recorded = recorded_inputs(name)
    if recorded.state_policy.jurisdiction != inputs.state_policy.jurisdiction:
        raise ValueError(f'{name}: wrong jurisdiction.')
    reference, _ = price(recorded)
    check_zero_notice(message, reference.negative_zeros)
    if view.cells.keys() != reference.cells.keys() or any(
            fixture.encode_cell(value) != fixture.encode_cell(reference.cells[key]) for key, value in view.cells.items()):
        raise ValueError(f'{name}: plan differs from the recorded case.')
    blocks = fixture.base_blocks(recorded)
    fixture.write_blocks(folder / 'want.txt', blocks)
    fixture.write_blocks(folder / 'input.txt', fixture.base_blocks(inputs))
    if (folder / 'input.txt').read_bytes() != (folder / 'want.txt').read_bytes():
        raise ValueError(f'{name}: candidate input blocks differ from the recorded plan.')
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
    if len(cells) != 58968 or cells.keys() != view.cells.keys():
        raise ValueError('Incomplete report coverage.')
    counts = Counter(fixture.encode_cell(value)[0] for value in cells.values())
    comparison = comparison_for(inputs)
    if comparison:
        check_live_comparison(folder, comparison)
    changes: list[str] = []
    outside = check_saved(folder, set(cells), view, comparison, changes)
    return dict(name=name, years=len(path.years), differing=0, cells=len(cells), by_sheet=by_sheet, types=dict(counts),
                comparison_cells=len(comparison),
                loaded=len(want) - len(blocks), **financial_checks(cells, path),
                outside=outside, comparison_save_changes=changes, negative_zeros=len(view.negative_zeros))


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
    if compares():
        commands.append('reports Conversion_Detail 5 59 1 22 conversion.txt')
    result = calc.run_commands(profile, plan, run, [*commands, 'save after.xlsx'], limit=420)
    if result.outcome.status != 'done' or not any(
            item.startswith('call CalculatePlan -> done|') for item in result.results) or 'status posted current' not in result.results:
        raise ValueError(result)
    message, = (line for line in result.results if line.startswith('call CalculatePlan -> done|'))
    record = verify_plan(run, plan, name, message)
    record.update(message=message, seconds=result.outcome.seconds, workbook=sha256(plan.read_bytes()).hexdigest())
    return record


def require_full(reports: list[dict[str, Any]]) -> None:
    """Validate completed cases independently of the requested list."""
    expected = {'texas-example': 60}
    for state in ('ca', 'fl', 'tx', 'ks', 'mo', 'or'):
        for profile in ('single', 'joint'):
            expected[f'{state}-{profile}'] = {'ks': 4, 'or': 36}.get(state, 60)
    if len(reports) != 13 or {r['name']: r['years'] for r in reports} != expected:
        raise ValueError('Missing, repeated or changed household projection.')
    sizes = {sheet: 126 * len(cols) for sheet, cols in candidate_layout.headers().items()}
    expected_comparison = 1210 if compares() else 0
    for result in reports:
        if (result.get('comparison_cells', 0) != expected_comparison or result['cells'] != 58968 or result['loaded'] != 3411 or result['differing'] != 0 or
                result['by_sheet'] != sizes or sum(result['types'].values()) != result['cells']):
            raise ValueError(f"Incomplete publication for {result['name']}.")


def run(out: Path, names: list[str]) -> None:
    """Record per-plan evidence. A selection is always identified as partial coverage."""
    chosen = names or list(cases())
    if len(set(chosen)) != len(chosen) or set(chosen) - cases().keys():
        raise ValueError('Unknown or repeated plan.')
    out.mkdir(parents=True, exist_ok=False)
    book = candidate.candidate()
    before = sha256(book.read_bytes()).hexdigest()
    tree = candidate.tree_hash()
    tools = engine_quote_fixture.tools_tree()
    if tools.endswith('+uncommitted'):
        raise ValueError('The engine source differs from the recorded commit.')
    reports = []
    for name in chosen:
        result = run_one(book, name, out / name)
        reports.append(result)
        print(result, flush=True)
    if sha256(book.read_bytes()).hexdigest() != before or tree != candidate.tree_hash():
        raise ValueError('The source workbook or build inputs changed.')
    if tools != engine_quote_fixture.tools_tree():
        raise ValueError('The tools tree changed.')
    complete = set(chosen) == cases().keys()
    if complete:
        require_full(reports)
    receipt = dict(build=before, tree=tree, tools=tools, platform=platform.platform(),
                   host=parity.soffice_version(), complete=complete, differing=sum(r['differing'] for r in reports),
                   reports=reports, cells=sum(row['cells'] for row in reports), years=sum(row['years'] for row in reports))
    with (out / 'receipt.json').open('x') as handle:
        json.dump(receipt, handle, indent=2)


if __name__ == '__main__':
    run(Path(sys.argv[1]).resolve(), sys.argv[2:])
