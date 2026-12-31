"""Follow a single protected candidate from a fresh plan through edits, faults and recovery."""
from __future__ import annotations

from dataclasses import dataclass
from hashlib import sha256
from pathlib import Path
from unittest.mock import patch

import calc_binary
import candidate_layout
import engine_fixture as fixture
import engine_parity as parity
import engine_state_calc as calc
from engine_state_cases import ABANDON, BUSY, CANCEL, COMPUTE, READ, RESTORE, WRITE
from input_order import ROWS
import market_transaction as capture

AREAS = ('Engine_State!B6:B10', 'Engine_State!B14:I14', '?Engine_State!B2',
         *(f'{sheet}!A5:{columns[-1][0]}130' for sheet, columns in candidate_layout.headers().items()))
Snapshot = tuple[str, capture.Cells]


@dataclass(frozen=True)
class Action:
    """An edit and optional macro call, followed by an exact workbook checkpoint."""
    name: str
    status: str
    stage: int | None = None
    count: int = 0
    outcome: str = 'done'
    reason: str = ''
    before: tuple[str, ...] = ()
    same: str = ''


def end_age(age: int) -> str:
    """Change the Example's requested horizon on the visible entry sheet."""
    return f'plan 4 {ROWS[53]} n {fixture.encode(age)}'


CASES = (
    Action('fresh', 'none'),
    Action('base', 'current', 0),
    Action('risk', 'current', before=(calc.command(('set', 'Risk_Settings', 'B30', 138)),), same='base'),
    Action('law', 'stale', before=(calc.command(('set', 'Tax_Tables', 'B6', .101)),), same='base'),
    Action('undo', 'current', before=(calc.command(('set', 'Tax_Tables', 'B6', .1)),), same='base'),
    Action('edited', 'stale', before=(end_age(93),), same='base'),
    Action('read', 'stale', READ, 0, 'failed', 'after reading the inputs', same='base'),
    Action('compute', 'stale', COMPUTE, 0, 'failed', 'the base plan stopped', same='base'),
    Action('cancel', 'stale', CANCEL, 0, 'cancelled', 'prior results are unchanged', same='base'),
    *(Action(f'write{n}', 'stale', WRITE, n, 'failed', 'prior results were restored', same='base')
      for n in (0, 1, 3, 6, 7, 8, 9)),
    Action('short', 'current', BUSY),
    Action('restore', 'none', RESTORE, 3, 'failed', 'marked as not current', before=(end_age(95),)),
    *(step for n in (1, 7, 9) for step in (
        Action(f'recover{n}', 'current', BUSY, before=(end_age(93),), same='short'),
        Action(f'break{n}', 'none', ABANDON, n, 'failed', 'nothing was put back', before=(end_age(95),)))),
    Action('retry', 'current', 0, same='base'),
    Action('invalid', 'invalid', 0, 0, 'failed', 'Check the active plan inputs.', before=(end_age(30),), same='base'),
    Action('cap', 'invalid', 0, 0, 'failed', 'InputAboveCap: Inputs!B12 is above the cap.',
           before=(end_age(95), f'plan 4 {ROWS[12]} n {fixture.encode(1000000000001)}'), same='base'),
    Action('normal', 'current', before=(f'plan 4 {ROWS[12]} n {fixture.encode(95000)}',), same='base'),
)


def commands() -> list[str]:
    """Capture intact numeric values and blanks before any spreadsheet serialization."""
    rows: list[str] = []
    for case in CASES:
        rows.extend(case.before)
        if case.stage is not None:
            rows.append(f'run {case.stage} {case.count}')
        rows.append(f'status {case.name}')
        rows.append(' '.join(('capture', case.name, *AREAS)))
    return [*rows, 'precedence']


def precedence() -> list[str]:
    """Invalid inputs dominate an absent result, a differing identity and a review marker."""
    rows = []
    for mask in range(16):
        status = 'current'
        if mask & 1:
            status = 'review'
        if mask & 2:
            status = 'stale'
        if not mask & 4:
            status = 'none'
        if mask & 8:
            status = 'invalid'
        rows.append(f'precedence {mask} {status}')
    return rows


def instrument(driver: str) -> str:
    """Install an isolated final edit, after all product actions, in the disposable driver."""
    mark = '        Case "run"'
    if driver.count(mark) != 1:
        raise ValueError('Unexpected state driver.')
    return (driver.replace(mark, '        Case "precedence"\n            CheckPrecedence\n' + mark)
            + '\n' + Path(__file__).with_name('product_status.bas').read_text('ascii'))


def validate(lines: list[str]) -> None:
    """Match each outcome, injected reason and status to its own step."""
    pending = iter(lines)
    for case in CASES:
        if case.stage is not None:
            row = next(pending, '')
            action, _, message = row.partition('|')
            if action != f'run {case.stage} {case.count} -> {case.outcome}' or case.reason not in message:
                raise ValueError(f'{case.name} expected {case.outcome} {case.reason}, observed {row!r}.')
        status = next(pending, '')
        if status != f'status {case.name} {case.status}':
            raise ValueError(f'{case.name} expected {case.status}, observed {status!r}.')
    if next(pending, None) is not None:
        raise ValueError('Unexpected extra outcome.')


def unchanged(before: Snapshot, after: Snapshot) -> None:
    """Only the live status may change without a publication."""
    if before[0] != after[0]:
        raise ValueError('Protection changed.')
    left, right = (dict(item[1]) for item in (before, after))
    for values in (left, right):
        values.pop(('Engine_State', 'B2'), None)
    capture.identical('Base publication', left, right)


def verify(run: Path) -> dict[str, Snapshot]:
    """Verify restoration, inactive tails, shape and protection at every boundary."""
    lines = (run / 'results.txt').read_text(encoding='ascii').splitlines()
    if lines[-16:] != precedence():
        raise ValueError(f'Wrong status precedence: {lines[-16:]}')
    validate(lines[:-16])
    checked: dict[str, Snapshot] = {}
    for case in CASES:
        lines = (run / f'{case.name}.txt').read_text(encoding='ascii').splitlines()
        snapshot = capture.parse(lines, AREAS)
        protection, cells = snapshot
        if cells.get(('Engine_State', 'B2')) != case.status:
            raise ValueError(f'{case.name} status does not match its capture.')
        if checked and protection != checked['fresh'][0]:
            raise ValueError(f'{case.name} changed protection.')
        if case.same:
            unchanged(checked[case.same], snapshot)
        if case.status == 'none' and any(('Engine_State', f'{col}14') in cells for col in 'BCDEFGHI'):
            raise ValueError(f'{case.name} retained an identity.')
        if case.name == 'fresh' and len(cells) != 1:
            raise ValueError('The fresh plan already has results.')
        if case.name in ('base', 'short'):
            last = 95 if case.name == 'base' else 93
            shape = [cells.get(('Engine_State', f'B{i}')) for i in range(6, 11)]
            if shape != [None, None, last - 34, 35, last]:
                raise ValueError(f'Unexpected {case.name} metadata {shape}.')
            if not all(isinstance(cells.get(('Engine_State', f'{col}14')), str) for col in 'BCDEFGHI'):
                raise ValueError('Missing committed context.')
            for sheet in candidate_layout.headers():
                final = 5 + last - 35 - int(sheet in candidate_layout.ENGINE_SHEETS)
                rows = {int(address.lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ')) for name, address in cells if name == sheet}
                if rows != set(range(5, final + 1)):
                    raise ValueError(f'Unfilled or uncleared rows on {sheet}.')
        checked[case.name] = snapshot
    return checked


def execute(book: Path, root: Path) -> dict[str, Snapshot]:
    """Run only on fresh disposable copies, never on the source file."""
    profile, run = root / 'profile', root / 'captured'
    before = sha256(book.read_bytes()).digest()
    host = parity.create_profile(profile)
    if host.status != 'done':
        raise RuntimeError(host)
    driver = root / 'product.bas'
    driver.write_text(instrument(calc.DRIVER.read_text('ascii')), encoding='ascii')
    with patch.object(calc, 'DRIVER', driver):
        calc_binary.install(profile, market=True)
    result = calc.run_commands(profile, book, run, commands(), limit=2400)
    if result.outcome.status != 'done' or sha256(book.read_bytes()).digest() != before:
        raise RuntimeError(result)
    return verify(run)
