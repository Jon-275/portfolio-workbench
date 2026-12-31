"""Read product market results directly from a disposable Calc document.

The plan is the candidate's first household, aged forward to one remaining year.
The reference is built from its edited entry cells, never from the trial results.
The only observed inputs to the reference are the formula context and run clock.
"""

from collections.abc import Sequence
from dataclasses import dataclass, replace
from datetime import datetime
from hashlib import sha256
from pathlib import Path
import re

from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.utils.datetime import to_excel

import base_population
import calc_binary
import candidate_layout
from cell_numbers import CellNumbers
import engine_fixture as fixture
import engine_fixture_workbook as saved
import engine_parity as parity
import engine_state_calc as calc
import input_order
from risk_engine import market_batch as native
from package_macro import verify_engine_candidate
from risk_engine.facts import plan_facts
from risk_engine.plan_inputs import PlanInputs, load_plan_inputs
from shared_state_baseline import zero_returns
from xlsx_values import write_values

Cells = dict[tuple[str, str], str | float]
ORIGINAL = 137
CHANGED = 138
LIVE = ('Engine_State', 'BB3')
KEY = ('Risk_Data', 'Z8')
STAMP = ('Risk_Data', 'Z7')
EDIT = calc.command(('set', 'Risk_Settings', 'B30', CHANGED))
UNDO = calc.command(('set', 'Risk_Settings', 'B30', ORIGINAL))


@dataclass(frozen=True)
class Step:
    """What action to take and which batch must remain visible on return."""

    tag: str
    action: str
    seed: int
    status: str
    outcome: str = ''
    required: tuple[str, ...] = ()


STEPS = (
    Step('base', 'call CalculatePlan', ORIGINAL, 'missing', 'done'),
    Step('first', 'call CalculateMarket', ORIGINAL, 'current', 'done'),
    Step('edit', EDIT, CHANGED, 'stale'),
    Step('undo', UNDO, ORIGINAL, 'current'),
    Step('between', 'run 103 2', ORIGINAL, 'current', 'cancelled', ('Cancelled after path 1.', 'No cells changed.')),
    Step('last', 'run 103 39', ORIGINAL, 'current', 'cancelled', ('Cancelled after path 1.', 'No cells changed.')),
    Step('compute', 'run 102 2', ORIGINAL, 'current', 'failed', ('Injected fault before market path 1001.',)),
    Step('change', EDIT, CHANGED, 'stale'),
    Step('slots', 'run 105 6', CHANGED, 'stale', 'failed',
         ('prior results were restored', 'the write stopped after 6 sheets.')),
    Step('rollback', 'run 105 7', CHANGED, 'stale', 'failed', ('prior results were restored', 'the context was written.')),
    Step('lost', 'run 106 3', CHANGED, 'stale', 'failed',
         ('results are marked as not current.', 'the write stopped after 3 sheets.')),
    Step('retry', 'call CalculateMarket', CHANGED, 'current', 'done'),
    Step('return', UNDO, ORIGINAL, 'stale'),
    Step('abandon', 'run 108 7', ORIGINAL, 'stale', 'failed', ('nothing was put back.', 'the context was written.')),
    Step('final', 'call CalculateMarket', ORIGINAL, 'current', 'done'),
)
YIELD_TAGS = ('first', 'last', 'retry', 'final')
SAVES = ('base', 'first', 'rollback', 'final')
AREAS = (
    '?Engine_State!B2', '?Report_Data!Q2', '?Engine_State!AL3', '?Engine_State!BB3',
    '?Risk_Data!Z1', '?Risk_Data!Z5', 'Risk_Settings!B29:B30',
    '?Engine_State!B13:I13', 'Engine_State!B14:I14', 'Engine_State!B6:B10',
    *(f'{sheet}!A5:{cols[-1][0]}130' for sheet, cols in candidate_layout.headers().items()),
    'Risk_Data!Z6:Z14', 'Risk_Trials!A8:JZ42', '-Risk_Trials!A43:JZ2040', 'Funding_Path_Data!A8:GBH10',
)


def commands() -> list[str]:
    """Read the live state before a save can hide a stale cache or change precision."""
    rows = []
    for step in STEPS:
        rows.extend((step.action, ' '.join(('capture', step.tag, *AREAS))))
        if step.tag in ('base', 'first'):
            rows.append(f'inputs {step.tag}-loaded.txt')
        if step.tag in YIELD_TAGS:
            rows.append(f'yields {step.tag}')
        if step.tag in SAVES:
            rows.append(f'save {step.tag}.xlsx')
    return rows


def check_success(line: str, action: str) -> None:
    """A successful Calc action must never conceal a warning about refresh or cleanup."""
    sizes = {'CalculatePlan': ((8, 2), (2,)), 'CalculateMarket': ((3,),), 'ViewPath': ((1,),)}
    notice = 'The detailed protection settings of {} sheets could not be read, so they were protected again without them.'
    allowed = {''} | {'  '.join(notice.format(n) for n in counts) for counts in sizes[action]}
    if line not in {f'call {action} -> done|{text}' for text in allowed}:
        raise ValueError(f'Unexpected result for {action}: {line!r}.')


def outcomes(lines: Sequence[str]) -> None:
    """Require the planned fault, including the exact path or publication boundary."""
    yields = [line for line in lines if line.startswith('yields ')]
    for tag, line in zip(YIELD_TAGS, yields, strict=True):
        if not re.fullmatch(f'yields {tag} [1-9][0-9]*', line):
            raise ValueError(f'{tag}: missing final yield.')
    runs = [line for line in lines if not line.startswith(('save ', 'yields '))]
    for step, line in zip((s for s in STEPS if s.outcome), runs, strict=True):
        if (not line.startswith(f'{step.action} -> {step.outcome}|')
                or any(part not in line for part in step.required)
                or any(part in line for part in ('Could not refresh', 'could not be marked',
                                                 'Excel settings could not be restored', 'sheets could not be restored'))):
            raise ValueError(f'{step.tag}: unexpected run outcome {line!r}')


def parse(lines: Sequence[str], areas: Sequence[str] = AREAS) -> tuple[str, Cells]:
    """Expand each sparse rectangle, keeping literal text and exact binary numbers distinct. A ~ in an area is a space."""
    iterator = iter(lines)
    protection = next(iterator, '')
    if not re.fullmatch(r'protected [01]+', protection):
        raise ValueError('Missing protection record.')
    cells: Cells = {}
    header = next(iterator, '')
    for area in areas:
        if header != area:
            raise ValueError(f'Expected {area}, got {header[:80]}.')
        sheet, coordinates = area.lstrip('?-').replace('~', ' ').split('!')
        left, top, right, bottom = range_boundaries(coordinates)
        header = next(iterator, '')
        while header[:1].isdigit():
            r, c, token = header.split(' ', 2)
            row, col = int(r), int(c)
            key = (sheet, get_column_letter(col) + r)
            if key in cells or area.startswith('-') or not (top <= row <= bottom and left <= col <= right):
                raise ValueError(f'Unexpected {key} in {area}.')
            if token.startswith('t ') and token[2:]:
                cells[key] = token[2:]
            elif token.startswith('n '):
                cells[key] = fixture.decode(token[2:].split())
            else:
                raise ValueError(f'Invalid token at {key}.')
            header = next(iterator, '')
    if header != 'end' or next(iterator, None) is not None:
        raise ValueError('Missing or duplicate receipt trailer.')
    return protection, cells


def identical(tag: str, expected: Cells, actual: Cells) -> None:
    """Absent means empty. A text lookalike or even one changed bit fails."""
    for key in sorted(expected.keys() | actual.keys()):
        a, b = expected.get(key), actual.get(key)
        if a != b or (a == 0 and fixture.encode_cell(a) != fixture.encode_cell(b)):
            raise ValueError(f'{tag}: {key} expected {str(a)[:120]!r}, found {str(b)[:120]!r}.')


def plan_copy(candidate: Path, plan: Path) -> PlanInputs:
    """Change only ordered example entries and batch settings, retaining verified VBA."""
    entries = input_order.fixture_entries({
        'D8': 124, 'D10': 124, 'D53': 125, **zero_returns('D', joint=False, opening=2026)})
    write_values(candidate, plan, {'Plan Inputs': entries, 'Risk_Settings': {'B29': 1, 'B30': ORIGINAL, 'B32': 0}})
    verify_engine_candidate(plan)
    inputs = load_plan_inputs(plan)
    if ((inputs.values[8], inputs.values[10], inputs.values[53]) != (124, 124, 125)
            or (inputs.risk.pairs, inputs.risk.seed, inputs.risk.vary_inflation) != (1, ORIGINAL, False)):
        raise ValueError('Expected the one-year, one-pair household.')
    return inputs


def reference(inputs: PlanInputs, seed: int, context: str, stamp: float) -> Cells:
    """Price all 35 records and all three funding audits with the Python release builder."""
    risk = replace(inputs.risk, seed=seed)
    inputs = replace(inputs, risk=risk)
    settings = native.RunSettings(risk.pairs, seed, risk.volatility, risk.vary_inflation, risk.inflation_sd,
                                  risk.persistence, risk.inflation_lower, risk.inflation_upper)
    calendar = native.NativeAnnualModel.from_facts(inputs, plan_facts(inputs))
    captures = native.build_captures(calendar, settings, 125, context, stamp, progress=None)
    from market_full import rank_cells
    captures['Risk_Data'].update(rank_cells(captures))
    numbers = CellNumbers()
    return {(sheet, address): value if isinstance(value, str) else numbers.cell(f'{sheet}!{address}', float(value))
            for sheet, data in captures.items() for address, value in data.items()}


def base_cells(inputs: PlanInputs, first: Cells) -> Cells:
    """Pin all seven base ledgers, summary, display count, and both rows of context."""
    view, _ = base_population.price(inputs)
    if len(view.cells) != 58968 or view.rows != 1:
        raise ValueError('Incomplete base coverage.')
    cells = {(s, f'{c}{r}'): v for (s, r, c), v in view.cells.items() if v is not None}
    cells.update({('Engine_State', 'B2'): 'current', ('Report_Data', 'Q2'): 2.,
                  ('Engine_State', 'AL3'): 'OK', ('Risk_Settings', 'B29'): 1.,
                  ('Engine_State', 'B8'): 2., ('Engine_State', 'B9'): 124., ('Engine_State', 'B10'): 125.})
    for col in 'BCDEFGHI':
        chunk = first['Engine_State', col + '13']
        if not isinstance(chunk, str) or not chunk:
            raise ValueError('Missing base key component.')
        for row in ('13', '14'):
            cells['Engine_State', col + row] = chunk
    return cells


def verify_live(inputs: PlanInputs, folder: Path, earliest: float, latest: float) -> set[tuple[str, str]]:
    """Check every in-memory receipt, including which slots an intentionally failed restore left."""
    keys: dict[int, str] = {}
    prior: Cells = {}
    for step in STEPS:
        tag = step.tag
        flags, observed = parse((folder / f'{tag}.txt').read_text('ascii').splitlines())
        if tag == 'base':
            protection = flags
            base = base_cells(inputs, observed)
        if flags != protection:
            raise ValueError(f'{tag}: protection changed.')
        live = observed[LIVE]
        if (not isinstance(live, str) or not live.startswith('native-risk-v6|') or len(live) > 32767
                or keys.setdefault(step.seed, live) != live or len(set(keys.values())) != len(keys)):
            raise ValueError(f'{tag}: inconsistent live assumption key.')
        if step.action == 'call CalculateMarket' or tag in ('lost', 'abandon'):
            stamp = observed[STAMP]
            if not isinstance(stamp, float) or not earliest <= stamp <= latest:
                raise ValueError(f'{tag}: invalid publication time {stamp}.')
            current = reference(inputs, step.seed, live, stamp)
            if tag == 'lost':
                # The hook stops after Trials, IDs and Header. Funding and Details are still old.
                current.update({k: v for k, v in prior.items() if k[0] == 'Funding_Path_Data'
                                or (k[0] == 'Risk_Data' and k[1] in ('Z9', 'Z10', 'Z11', 'Z12', 'Z13', 'Z14'))})
            if tag in ('lost', 'abandon'):
                del current[KEY]
            prior = current
        # Z5 checks the trial rows alone, while Z1 also requires Z8 and the funding rows.
        complete = prior.get(('Risk_Trials', 'B8')) == live
        controls = {LIVE: live, ('Risk_Settings', 'B30'): float(step.seed), ('Risk_Data', 'Z1'): step.status,
                    ('Risk_Data', 'Z5'): 'current' if complete else 'incomplete'}
        identical(tag, base | prior | controls, observed)
    return set(prior)


def verify_saved(folder: Path, permitted: set[tuple[str, str]]) -> int:
    """Check whole sheets, formula expressions and protection, ignoring only calculated caches."""
    files = {tag: folder / f'{tag}.xlsx' for tag in SAVES}
    protection = saved.read_protection(files['base'])
    if any(saved.read_protection(files[tag]) != protection for tag in SAVES[1:]):
        raise ValueError('Protection attributes changed during market publication.')
    first = saved.read_cells(files['first'])
    outside = base_population.unchanged(saved.read_cells(files['base']), first, permitted)
    base_population.unchanged(first, saved.read_cells(files['rollback']), {('Risk_Settings', 'B30')})
    base_population.unchanged(first, saved.read_cells(files['final']), permitted)
    return outside


def verify_loaded(folder: Path, inputs: PlanInputs) -> None:
    """Compare the typed store after each public action, with no test-side reload."""
    blocks = fixture.base_blocks(inputs)
    for name in ('base', 'first'):
        if name == 'first':
            blocks['Market'] = fixture.plan_blocks(inputs, [float(inputs.values[14])])['Market']
        expected = folder / f'{name}-expected.txt'
        fixture.write_blocks(expected, blocks)
        actual = folder / f'{name}-loaded.txt'
        if expected.read_text('ascii').splitlines() != actual.read_text('ascii').splitlines():
            raise ValueError(f'{name}: typed input blocks differ from the edited candidate.')


def run(candidate: Path, root: Path) -> str:
    """Run the product entry points and fault seam on a fresh verified copy only."""
    before = sha256(candidate.read_bytes()).digest()
    profile, plan, folder = root / 'profile', root / 'plan.xlsm', root / 'captured'
    inputs = plan_copy(candidate, plan)
    created = parity.create_profile(profile)
    if created.status != 'done':
        raise ValueError(created)
    calc_binary.install(profile, market=True)
    start = to_excel(datetime.now()) - 2 / 86400
    result = calc.run_commands(profile, plan, folder, commands(), limit=1800)
    stop = to_excel(datetime.now()) + 2 / 86400
    if before != sha256(candidate.read_bytes()).digest():
        raise ValueError('Source candidate changed.')
    if result.outcome.status != 'done':
        raise ValueError(result)
    outcomes(result.results)
    verify_loaded(folder, inputs)
    permitted = verify_live(inputs, folder, start, stop)
    outside = verify_saved(folder, permitted)
    return (f'{len(STEPS)} live checks, 35 trials, 3 funding audits, {len(permitted)} populated market cells, '
            f'{outside} other cells checked in {result.outcome.seconds:.1f}s.')
