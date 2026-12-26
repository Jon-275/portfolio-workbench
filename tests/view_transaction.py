"""A disposable product test of Path_Ledger using the market transaction driver's unmodified capture mode."""
from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass, replace
from datetime import datetime
from hashlib import sha256
from pathlib import Path

from openpyxl.utils.datetime import to_excel

import base_population
import calc_binary
from cell_numbers import CellNumbers
import engine_fixture_workbook as saved
import engine_parity as parity
import engine_state_calc as calc
import market_transaction as market
from market_transaction import Cells
from risk_engine import market_batch as bootstrap
from risk_engine.facts import assumptions, plan_facts
from risk_engine.market import path_model, path_specs
from risk_engine.paths import Guardrail
from risk_engine.plan_inputs import PlanInputs

SHEET = 'Path_Ledger'
SELECTOR = SHEET, 'B3'
FIRST = market.ORIGINAL
SECOND = market.CHANGED
ALTERED = 'Risk_Trials', 'AI9'
TAMPER = 12345.
AREAS = (*market.AREAS, 'Path_Ledger!B3', '?Path_Ledger!E3', '?Path_Ledger!H3', '?Path_Ledger!A4',
         'Path_Ledger!K3:N3', 'Path_Ledger!A7:H131')
SAVES = ('first', 'fixed', 'rollback', 'lost', 'stress', 'rebatch', 'final')
BANNERS = {
    'none': 'Choose View path after calculating market results.',
    'current': 'The table shows the displayed code. Changing B3 only selects the next path.',
    'stale': 'These results are stale. Refresh the plan and market results, then choose View path.',
}
NEEDS_BATCH = 'Calculate the plan and market results before requesting a path.'
RESTORED = 'The prior display was restored.'


@dataclass(frozen=True)
class Step:
    """An optional edit precedes the action. The oracle retains the earlier view until a successful write."""

    tag: str
    action: str
    outcome: str
    required: tuple[str, ...] = ()
    select: float | str | None = None


STEPS = (
    Step('base', 'call CalculatePlan', 'done'),
    Step('missing', 'run 200 0', 'failed', (NEEDS_BATCH,)),
    Step('first', 'call CalculateMarket', 'done'),
    Step('fixed', 'call ViewPath', 'done'),
    Step('badcode', 'run 200 0', 'failed', ('Code outside the batch.',), 2.),
    Step('badtype', 'run 200 0', 'failed', ('Enter a numeric path code',), '1'),
    Step('selected', calc.command(('set', *SELECTOR, 2001)), '', select=2001.),
    Step('read', 'run 201 0', 'failed', ('after reading the selected path.',)),
    Step('cancel', 'run 203 1', 'cancelled', ('Calculation cancelled.', 'prior results are unchanged.')),
    Step('compute', 'run 202 1', 'failed', ('before replaying the selected path.',)),
    Step('review', 'run 204 1', 'failed', ('selected path needs review.', 'prior view is unchanged.')),
    Step('invalidstage', 'run 209 0', 'failed', ('Unknown path test stage.',)),
    Step('invalidboundary', 'run 205 3', 'failed', ('Unknown path write boundary.',)),
    Step('clear', 'run 205 0', 'failed', (RESTORED, 'the write stopped after 0 sheets.')),
    Step('grid', 'run 205 1', 'failed', (RESTORED, 'the write stopped after 1 sheets.')),
    Step('rollback', 'run 205 2', 'failed', (RESTORED, 'the context was written.')),
    Step('lost', 'run 206 1', 'failed', ('Its key is blank.', 'the write stopped after 1 sheets.')),
    Step('stress', 'run 207 1', 'done'),
    Step('abandon', 'run 208 2', 'failed', ('nothing was put back.', 'the context was written.'), 1.),
    Step('recover', 'run 200 0', 'done'),
    Step('edit', market.EDIT, ''),
    Step('stale', 'run 200 0', 'failed', (NEEDS_BATCH,)),
    Step('rebatch', 'call CalculateMarket', 'done'),
    Step('final', 'call ViewPath', 'done', select=1001.),
    Step('tamper', 'run 200 0', 'failed', ('Selected trial changed at column 35.',)),
)


def commands() -> list[str]:
    """Read cached formula values and the trial immediately after each action, before any save."""
    result = []
    for step in STEPS:
        if step.select is not None and step.tag != 'selected':
            kind = 'text' if isinstance(step.select, str) else 'set'
            result.append(calc.command((kind, *SELECTOR, step.select)))
        if step.tag == 'tamper':
            result.append(calc.command(('set', *ALTERED, TAMPER)))
        result.extend((step.action, ' '.join(('capture', step.tag, *AREAS))))
        if step.tag in ('base', 'first', 'fixed'):
            result.append(f'inputs {step.tag}-loaded.txt')
        if step.tag in SAVES:
            result.append(f'save {step.tag}.xlsx')
    return result


def outcomes(lines: Sequence[str]) -> None:
    """Require the exact checkpoint and verify cleanup on every view attempt."""
    runs = (line for line in lines if not line.startswith('save '))
    for step, line in zip((s for s in STEPS if s.outcome), runs, strict=True):
        if (not line.startswith(f'{step.action} -> {step.outcome}|')
                or any(part not in line for part in step.required)
                or any(part in line for part in ('Could not refresh', 'could not be restored or marked stale',
                                                 'Excel settings could not be restored', 'sheets could not be restored'))):
            raise ValueError(f'{step.tag}: unexpected path outcome {line!r}')


def annual(plan: PlanInputs, seed: int, code: int) -> Cells:
    """Independently reprice the selected specification, never using retained balances to compute a view."""
    inputs = replace(plan, risk=replace(plan.risk, seed=seed))
    spec = next(s for s in path_specs(inputs, assumptions(inputs), pairs=inputs.risk.pairs) if s.code == code)
    options = {}
    if spec.flexible:
        calendar = bootstrap.NativeAnnualModel.from_facts(inputs, plan_facts(inputs))
        options = dict(guardrail=Guardrail(*inputs.risk.guardrail), planned_openings=bootstrap.planned_openings(inputs, calendar))
    path = path_model(inputs, spec).run(spec.returns, audit=True, **options)
    ledger: Cells = {}
    prior = path.opening_balance
    numbers = CellNumbers()
    for r, year in enumerate(path.years, 7):
        values = (year.age, year.year, prior, year.real_balance, year.nominal_balance,
                  year.real_shortfall, year.real_cut, int(year.short))
        for letter, value in zip('ABCDEFGH', values, strict=True):
            cell = f'{letter}{r}'
            ledger[SHEET, cell] = numbers.cell(f'{SHEET}!{cell}', float(value))
        prior = year.nominal_balance
    if len(ledger) != 8:
        raise ValueError('Expected one full annual row.')
    return ledger


def simulate(inputs: PlanInputs, base: Cells, contexts: dict[int, str], stamps: dict[int, float]) -> dict[str, Cells]:
    """Apply the intended write boundaries to independent Python output. No observed display is fed forward."""
    trials: Cells = {}
    grid: Cells = {}
    key: Cells = {}
    selected = 1.
    seed = FIRST
    expected = {}
    for step in STEPS:
        if step.select is not None:
            selected = step.select
        if step.tag == 'edit':
            seed = SECOND
        live = contexts[seed]
        if step.tag in ('first', 'rebatch'):
            trials = market.reference(inputs, seed, live, stamps[seed])
        if step.tag == 'tamper':
            if trials[ALTERED] == TAMPER:
                raise ValueError('The planted trial edit would not change its value.')
            trials[ALTERED] = TAMPER
        batch_status = 'missing' if not trials else 'current' if trials[market.KEY] == live else 'stale'
        if step.tag in ('fixed', 'stress', 'recover', 'final', 'lost', 'abandon'):
            grid = annual(inputs, seed, int(selected))
            if step.tag in ('lost', 'abandon'):
                key = {}
            else:
                key = {(SHEET, 'E3'): selected, (SHEET, 'K3'): selected, (SHEET, 'L3'): live,
                       (SHEET, 'M3'): 1., (SHEET, 'N3'): float(seed)}
        status = 'none' if not grid else 'current' if key.get((SHEET, 'L3')) == live else 'stale'
        controls = {market.LIVE: live, ('Risk_Settings', 'B30'): float(seed), ('Risk_Data', 'Z1'): batch_status,
                    ('Risk_Data', 'Z5'): 'current' if batch_status == 'current' else 'incomplete',
                    SELECTOR: selected, (SHEET, 'A4'): BANNERS[status], (SHEET, 'H3'): status}
        expected[step.tag] = base | trials | controls | grid | key
    return expected


def verify(inputs: PlanInputs, receipts: dict[str, tuple[str, Cells]], earliest: float, latest: float) -> None:
    """Use only the live key, real clock and the market kit's base context from observed cells."""
    if set(receipts) != {s.tag for s in STEPS}:
        raise ValueError('Missing or extra path receipt.')
    flags, first = receipts['base']
    contexts, stamps = {}, {}
    for seed, tag in [(FIRST, 'first'), (SECOND, 'rebatch')]:
        cells = receipts[tag][1]
        stamp = cells[market.STAMP]
        context = cells[market.LIVE]
        if not isinstance(context, str) or not context.startswith('native-risk-v6|') or len(context) > 32767:
            raise ValueError(f'{tag}: invalid market identity.')
        if not isinstance(stamp, float) or not earliest <= stamp <= latest:
            raise ValueError(f'{tag}: invalid publication time.')
        contexts[seed], stamps[seed] = context, stamp
    if contexts[FIRST] == contexts[SECOND]:
        raise ValueError('Seed edit did not invalidate the prior key.')
    for tag, wanted in simulate(inputs, market.base_cells(inputs, first), contexts, stamps).items():
        protection, actual = receipts[tag]
        if protection != flags:
            raise ValueError(f'{tag}: protection changed.')
        market.identical(tag, wanted, actual)


def verify_saved(folder: Path) -> int:
    """Check every formula and unrelated literal in saved copies of the same batch."""
    files = {tag: folder / f'{tag}.xlsx' for tag in SAVES}
    flags = saved.read_protection(files['first'])
    if flags.get(SHEET, {}).get('sheet') not in ('1', 'true') or any(saved.read_protection(path) != flags for path in files.values()):
        raise ValueError('Protection changed or the path sheet was not protected.')
    grid = {(SHEET, f'{letter}7') for letter in 'ABCDEFGH'}
    key = {(SHEET, f'{letter}3') for letter in 'KLMN'}
    prior = saved.read_cells(files['first'])
    outside = 0
    for tag, allowed in [('fixed', grid | key), ('rollback', {SELECTOR}), ('lost', grid | key), ('stress', key)]:
        later = saved.read_cells(files[tag])
        outside += base_population.unchanged(prior, later, allowed)
        prior = later
    return outside + base_population.unchanged(saved.read_cells(files['rebatch']), saved.read_cells(files['final']),
                                               grid | key | {SELECTOR})


def run(candidate: Path, root: Path) -> str:
    """Use the existing product host kit without patching the selection, status or transaction routines."""
    before = sha256(candidate.read_bytes()).digest()
    profile, plan, folder = root / 'profile', root / 'view.xlsm', root / 'captured'
    inputs = market.plan_copy(candidate, plan)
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
    market.verify_loaded(folder, inputs)
    if (folder / 'first-loaded.txt').read_bytes() != (folder / 'fixed-loaded.txt').read_bytes():
        raise ValueError('Path replay used different typed inputs from the batch.')
    receipts = {step.tag: market.parse((folder / f'{step.tag}.txt').read_text('ascii').splitlines(), AREAS) for step in STEPS}
    verify(inputs, receipts, start, stop)
    outside = verify_saved(folder)
    return f'{len(STEPS)} view receipts and {outside} other saved cells checked in {result.outcome.seconds:.1f}s.'
