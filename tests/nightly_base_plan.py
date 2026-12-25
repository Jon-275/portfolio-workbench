"""Nightly K6 base-plan sheet parity, one fresh product copy per recorded plan.

The candidate, build inputs and tools tree stay fixed for the shard. Only completed
CalculatePlan runs supply a reader dump, live rectangles and two saved copies. Compare
the reader with the unmodified recorded transport before judging output differences.
"""

from __future__ import annotations

from collections import Counter
from hashlib import sha256
import math
from pathlib import Path
from tempfile import TemporaryDirectory
import time
from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:
    import nightly_parity

# The live output total includes the conversion block. B7 inputs are a separate count.
PINS = {'plans': 13, 'years': 620, 'read': 44213, 'cells': 782964, 'comparison_cells': 15730, 'compared': 798694}


def _loaded(found: nightly_parity.Measured, name: str, file: Path, blocks: dict[str, Any]) -> int:
    """Match the exact ordered transport, including blanks, logical types and the sign of zero."""
    from engine_fixture import decode_cell, encode_cell

    tokens = iter(file.read_text('ascii').splitlines())
    count = 0
    for block, rows in blocks.items():
        if next(tokens, None) != f'block {block} {len(rows)} {len(rows[0])}':
            raise ValueError(f'{name}: wrong loaded block or size at {block}.')
        for row, values in enumerate(rows, 1):
            for col, value in enumerate(values, 1):
                expected = encode_cell(value)
                actual = next(tokens, None)
                if actual is None or encode_cell(decode_cell(actual)) != actual:
                    raise ValueError(f'{name}: missing or invalid input at {block}!R{row}C{col}.')
                if actual != expected:
                    found.changed_on_read.append(f'{name} {block}!R{row}C{col}: {expected} -> {actual}')
                count += 1
    if next(tokens, None) is not None:
        raise ValueError(f'{name}: extra loaded inputs.')
    return count


def _impact(field: str, unit: str, expected: Any, actual: Any) -> str:
    """Use the ledger's own unit for monetary display differences and preserve status priority."""
    import nightly_parity as nightly

    if 'status' in field or 'request' in field:
        return nightly.IMPACTS[0]
    if 'shortfall_age' in field or 'failing' in field:
        return nightly.IMPACTS[1]
    if unit not in ('usd_nominal', 'usd_real'):
        return nightly.IMPACTS[2]
    if type(expected) not in (int, float) or type(actual) not in (int, float):
        return nightly.IMPACTS[2]
    for digits, impact in enumerate(nightly.IMPACTS[3:5]):
        if nightly.shown(float(expected), digits) != nightly.shown(float(actual), digits):
            return impact
    return nightly.IMPACTS[5]


def _rectangle(found: nightly_parity.Measured, name: str, file: Path, sheet: str, columns: dict[str, Any],
               rows: range, expected: dict[tuple[str, int, str], Any],
               summary: dict[tuple[int, str], Any] | None = None) -> dict[tuple[str, int, str], Any]:
    """Compare every live token, retaining each difference instead of stopping at the first one."""
    from engine_fixture import decode_cell, encode_cell

    lines = file.read_text('ascii').splitlines()
    if len(lines) != len(columns) * len(rows):
        raise ValueError(f'{name}: incomplete or extra cells in {file.name}.')
    tokens = iter(lines)
    year_col = next((c for c, field in columns.items() if field.unit == 'year'), None)
    cells = {}
    for row in rows:
        for col, default in columns.items():
            spec = summary.get((row, col)) if summary is not None and row >= 58 else default
            field = spec.name if spec else f'{sheet}!{col}{row}'
            key = sheet, row, col
            token = next(tokens)
            cells[key] = decode_cell(token)
            want = encode_cell(expected[key])
            found.compared += 1
            found.compared_by_field[field] = found.compared_by_field.get(field, 0) + 1
            if token != want:
                impact = _impact(field, spec.unit if spec else '', expected[key], cells[key])
                year = expected[sheet, row, year_col] if year_col else expected[sheet, 58, 'B']
                found.differ(f'{name} {sheet}!{col}{row}', int(year or 0), field, want, token, impact)
    return cells


def _measure(found: nightly_parity.Measured, folder: Path, plan: Path, name: str, message: str) -> dict[str, Any]:
    """Apply base_population's independent plan, live publication and whole-copy checks."""
    import base_population as base
    from ledger_fields import comparison_fields

    recorded = base.python_baseline_model.inputs(base.baseline.read(name))
    inputs = base.load_plan_inputs(plan)
    blocks = base.fixture.base_blocks(recorded)
    base.fixture.write_blocks(folder / 'want.txt', blocks)
    base.fixture.write_blocks(folder / 'input.txt', base.fixture.base_blocks(inputs))
    if (inputs.state_policy.jurisdiction != recorded.state_policy.jurisdiction or
            (folder / 'input.txt').read_bytes() != (folder / 'want.txt').read_bytes()):
        raise ValueError(f'{name}: candidate inputs differ from the recorded case.')
    loaded = _loaded(found, name, folder / 'loaded.txt', blocks)
    view, path = base.price(inputs)
    reference, _ = base.price(recorded)
    base.check_zero_notice(message, reference.negative_zeros)
    if view.cells.keys() != reference.cells.keys() or any(
            base.fixture.encode_cell(value) != base.fixture.encode_cell(reference.cells[key])
            for key, value in view.cells.items()):
        raise ValueError(f'{name}: candidate differs from the recorded case.')
    before = found.differing
    cells = {}
    by_sheet = {}
    for sheet, fields in base.ledger.COLUMNS.items():
        columns = {field.column: field for field in fields}
        if list(columns) != [col for col, _ in base.candidate_layout.headers()[sheet]]:
            raise ValueError(f'{sheet}: the ledger field order differs from the candidate.')
        actual = _rectangle(found, name, folder / (sheet + '.txt'), sheet, columns, range(5, 131), view.cells)
        by_sheet[sheet] = len(actual)
        cells.update(actual)
    if cells.keys() != view.cells.keys():
        raise ValueError(f'{name}: incomplete report coverage.')
    comparison = base.comparison_for(inputs)
    expected = {(sheet, int(place[1:]), place[0]): value for (sheet, place), value in comparison.items()}
    detail = _rectangle(found, name, folder / 'conversion.txt', 'Conversion Detail',
                        {f.column: f for f in comparison_fields() if not f.row}, range(5, 60), expected,
                        {(f.row, f.column): f for f in comparison_fields() if f.row})
    changes: list[str] = []
    differing = found.differing - before
    if not differing:
        financial = base.financial_checks(cells, path)
        base.check_saved(folder, set(cells), view, comparison, changes)
        for year in financial['unfunded_zero']:
            found.named.append(f'{name} {year}: unfunded with zero shortfall')
        found.counts['unfunded_zero'] = found.counts.get('unfunded_zero', 0) + len(financial['unfunded_zero'])
    else:
        found.named.append(f'{name}: financial and saved-copy checks withheld after {differing} live differences.')
    found.named.extend(f'{name}: zero normalized at {s}!{col}{row}' for s, row, col in view.negative_zeros)
    kinds = Counter(base.fixture.encode_cell(value)[0] for value in cells.values())
    return dict(name=name, years=len(path.years), cells=len(cells), comparison_cells=len(detail), loaded=loaded,
                negative_zeros=len(view.negative_zeros), comparison_save_changes=changes, by_sheet=by_sheet,
                types=dict(kinds), differing=differing)


def run(shard: int, of: int, limit: float) -> nightly_parity.Measured:
    """Build or verify the real candidate, then exercise the entire product matrix in one timed shard."""
    import nightly_parity as nightly

    if (shard, of) != (1, 1) or not math.isfinite(limit) or limit <= 0:
        raise ValueError('The base-plan matrix requires one shard and a finite positive limit.')
    found = nightly.Measured()
    try:
        stop = _run(found, time.monotonic() + limit)
    except Exception as error:
        if not found.changed_on_read:
            raise
        found.state = 'error'
        found.detail = f'{type(error).__name__}: {error}'
    else:
        if stop is not None:
            found.state, found.detail = stop.state, stop.detail
    found.counts['changed_on_read'] = len(found.changed_on_read)
    found.first.sort(key=lambda item: nightly.IMPACTS.index(item['impact']))
    return found


def _run(found: nightly_parity.Measured, deadline: float) -> nightly_parity.Measured | None:
    """Collect live evidence while retaining earlier changes if the host stops later."""
    import base_population as base
    import nightly_parity as nightly

    if not base.compares():
        raise ValueError('The base-plan candidate must include the comparison phase.')
    tools = base.engine_quote_fixture.tools_tree()
    if tools.endswith('+uncommitted'):
        raise ValueError('Uncommitted tools tree.')
    tree = base.candidate.tree_hash()
    book = base.candidate.candidate()
    digest = sha256(book.read_bytes()).hexdigest()
    found.named.append(f'candidate {digest}, build tree {tree}, tools {tools}')
    commands = ['save before.xlsx', 'call CalculatePlan', 'inputs loaded.txt', 'status posted']
    commands.extend(f'reports {sheet} 5 130 1 {len(cols)} {sheet}.txt'
                    for sheet, cols in base.candidate_layout.headers().items())
    commands += ['reports Conversion_Detail 5 59 1 22 conversion.txt', 'save after.xlsx']
    reports = []
    for name, overrides in base.cases().items():
        with TemporaryDirectory(prefix='nightly-base-') as scratch:
            root = Path(scratch).resolve()
            plan, profile, folder = root / 'plan.xlsm', root / 'profile', root / 'captured'
            base.write_values(book, plan, overrides)
            base.verify_engine_candidate(plan)
            left = deadline - time.monotonic()
            if left <= 0:
                return nightly.Measured(state='timeout', detail=f'{name}: no time left to start Calc.')
            created = base.parity.create_profile(profile, limit=min(left, base.parity.PROFILE_LIMIT))
            if created.status != 'done':
                return nightly.from_outcome(created)
            base.calc_binary.install(profile)
            left = deadline - time.monotonic()
            if left <= 0:
                return nightly.Measured(state='timeout', detail=f'{name}: no time left to run CalculatePlan.')
            result = base.calc.run_commands(profile, plan, folder, commands, limit=min(left, 420.))
            if result.outcome.status != 'done':
                return nightly.from_outcome(result.outcome)
            messages = [line for line in result.results if line.startswith('call CalculatePlan -> ')]
            statuses = [line for line in result.results if line.startswith('status posted ')]
            if (len(messages) != 1 or not messages[0].startswith('call CalculatePlan -> done|') or
                    statuses != ['status posted current']):
                raise ValueError(f'{name}: publication failed or stale: {result.results}')
            reports.append(_measure(found, folder, plan, name, messages[0]))
    if (sha256(book.read_bytes()).hexdigest() != digest or base.candidate.tree_hash() != tree or
            base.engine_quote_fixture.tools_tree() != tools):
        raise ValueError('The candidate, build inputs or tools changed during the run.')
    if not found.differing:
        base.require_full(reports)
    found.counts.update(plans=len(reports), compared=found.compared,
                        read=sum(r['loaded'] for r in reports))
    for key in ('years', 'cells', 'comparison_cells', 'negative_zeros'):
        found.counts[key] = sum(r[key] for r in reports)
    for report in reports:
        for field, count in report['by_sheet'].items():
            found.counts[field] = found.counts.get(field, 0) + count
        for code, field in (('n', 'numbers'), ('b', 'blanks'), ('t', 'texts'), ('l', 'logicals')):
            found.counts[field] = found.counts.get(field, 0) + report['types'].get(code, 0)
        found.named.extend(f"{report['name']} saved: {change}" for change in report['comparison_save_changes'])
    found.counts['comparison_save_changes'] = sum(len(r['comparison_save_changes']) for r in reports)
    return None
