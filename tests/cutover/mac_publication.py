"""Exercise a disposable copy of the shipped example with the native engine on Excel for Mac."""
from __future__ import annotations

import json
from pathlib import Path
import subprocess
from time import monotonic

import candidate_layout
from engine_state_mac import Excel
from input_order import ENTRIES
from native_base_plan import Trial
from xlsx_read import Cell
from cutover.shipped_ledger import require_cell


def require_transition(outcome: str, phases: str, live: str, last: int, count: int, *, end_age: int) -> None:
    """A skipped base or a comparison for the preceding horizon is not a successful calculation."""
    if (outcome.split('|')[0] != 'done' or phases != 'base=done;compare=done'
            or live.split('|')[:3] != ['current', 'current', 'none']
            or last != end_age or count != end_age - 35 + 1):
        raise ValueError(f'Plan through age {end_age}: {outcome}, {phases}, {live}, {count} rows through {last}')


def read_blocks(trial: Trial, args: list[str], output: Path | None = None) -> list:
    """Read Value2 blocks in one operation without converting numbers to display text."""
    if trial.excel.pid() != trial.pid:
        raise ValueError('Excel session ended')
    command = ['/usr/bin/osascript', str(Path(__file__).with_suffix('.applescript')), str(trial.book), *args]
    shape, *blocks = json.loads(subprocess.check_output(command, timeout=100))
    if output is not None:
        with output.open('x') as file:
            json.dump([shape, *blocks], file)
    return [shape, *blocks]


def live_ledger(trial: Trial, view, output: Path | None = None) -> dict:
    """Read and check every live ledger position, including unused rows."""
    args = []
    for sheet, columns in candidate_layout.headers().items():
        args.extend([sheet, f'A5:{columns[-1][0]}130'])
    return compare_ledger(view, read_blocks(trial, args, output))


def compare_ledger(view, captured: list) -> dict:
    """Independently compare the typed capture to the same-host expected values."""
    shape, *blocks = captured
    headers = candidate_layout.headers()
    # Excel for Mac returns "" for an empty cell in an Apple event Value2 range.
    metadata = [None if row[0] == '' else row[0] for row in shape]
    if metadata[:3] != [None, None, view.rows + 1] or metadata[3:] != [35, 35 + view.rows]:
        raise ValueError(f'Wrong plan shape {metadata}')
    differences, count = [], 0
    for (sheet, columns), block in zip(headers.items(), blocks, strict=True):
        for index, cells in zip(range(5, 131), block, strict=True):
            for (column, _), value in zip(columns, cells, strict=True):
                count += 1
                try:
                    expected = view.cells[sheet, index, column]
                    if value == '' and expected is None:
                        value = None
                    require_cell(sheet, Cell(f'{column}{index}', value, 'value2'), expected)
                except ValueError as exc:
                    differences.append(str(exc))
    if count != 60_228:
        raise ValueError(f'Incomplete live export of {count} cells')
    return dict(positions=count, shape=metadata, differences=len(differences), first=differences[:6])


def change_plan(trial: Trial, view, *, end_age: int, output: Path | None = None,
                product: bool = False) -> dict:
    """Use the real button for qualification and the no-fault diagnostic route for previews."""
    if end_age not in (93, 95):
        raise ValueError('Expected the shortened or restored example')
    initial = trial.call('settings')
    if Excel().call('edit', trial.book, 'Plan Inputs', ENTRIES['D53'], str(end_age)) != 'edited':
        raise ValueError('Could not edit end age')
    if trial.call('observe').split('|')[0] != 'stale':
        raise ValueError('The input edit did not invalidate the base plan')
    start = monotonic()
    outcome = trial.call('call', 'CalculatePlan') if product else trial.call('run', '0', '0')
    seconds = monotonic() - start
    phases, live = trial.call('phases'), trial.call('observe')
    if trial.call('settings') != initial:
        raise ValueError('Excel settings or sheet protection changed')
    ledger = live_ledger(trial, view, output)
    require_transition(outcome, phases, live, ledger['shape'][4], ledger['shape'][2], end_age=end_age)
    return dict(end_age=end_age, seconds=seconds, outcome=outcome, phases=phases, live=live, ledger=ledger)
