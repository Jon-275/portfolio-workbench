"""Exercise the product writer on a private Excel copy, including rollback, save and reopen.

Use PYTHONPATH=tools:tests python tests/native_base_plan.py NEW_FOLDER. The native lead
reserves Excel. Saved cell equality is separate from the live in-memory check in VBA.
"""

from __future__ import annotations

from collections.abc import Iterator, Mapping
from contextlib import contextmanager
from dataclasses import dataclass
import json
from pathlib import Path
import subprocess
import sys
from typing import Any

import base_population
import engine_candidate_workbook as candidate
import engine_fixture_workbook as saved
import engine_state_mac as native
from engine_state_cases import WRITE, CANCEL, RESTORE, ABANDON
from engine_fixture import encode_cell
from input_order import ENTRIES
from mac_funding_proof_driver import copy_new, discard_working_copy, excel_working_copy
from risk_engine.plan_inputs import load_plan_inputs


@dataclass
class Trial:
    """A single owned workbook in one existing empty Excel process."""

    excel: native.Excel
    book: Path
    pid: str
    opened: str

    def call(self, action: str, *args: str) -> str:
        """Use only the launcher operations that check the session path."""
        if self.excel.pid() != self.pid:
            raise ValueError('Excel changed processes.')
        return self.excel.call(action, self.book, *args)

    def run(self, stage: int, count: int, expected: str, phrase: str = '') -> str:
        """Call the product engine without user dialogs and compare all protection and app settings."""
        before = self.call('settings')
        result = self.call('run', str(stage), str(count))
        changed = native.changed_lines(before, self.call('settings'))
        if not before or changed:
            raise ValueError(f'Excel settings or protection changed: {changed}.')
        if not result.startswith(expected + '|') or phrase not in result:
            raise ValueError(f'Unexpected outcome: {result}.')
        return result

    def capture(self, folder: Path, name: str) -> None:
        """Save the active owned copy before preserving its exact bytes as independent evidence."""
        self.call('save')
        copy_new(self.book, folder / (name + '.xlsm'))


@contextmanager
def session(excel: native.Excel, book: Path) -> Iterator[Trial]:
    """Never reopen a failed workbook, and never discard a session without a confirmed close."""
    opened = excel.call('open', book, native.digest(book))
    try:
        pid = excel.pid()
        if not pid:
            raise ValueError('No single Excel process.')
        yield Trial(excel, book, pid, opened)
    finally:
        excel.call('close', book)


def compare_saved(cells: saved.Cells, expected: Mapping[base_population.Key, Any]) -> dict[str, Any]:
    """Count every changed saved token, retaining examples and refusing any formula substitution."""
    different = []
    for (sheet, row, column), value in expected.items():
        address = f'{column}{row}'
        held, expression = cells.get((sheet, address), (None, None))
        if expression is not None:
            raise ValueError(f'Unexpected formula at {sheet}!{address}.')
        if type(held) is int:
            held = float(held)
        if encode_cell(held) != encode_cell(value):
            different.append((sheet, address, encode_cell(value), encode_cell(held)))
    return dict(total=len(expected), different=len(different), first=different[:10])


def capture(book: Path, out: Path) -> dict[str, Any]:
    """Save fresh, current, stale, replaced, unrecoverable and abandoned results and the reopened copy."""
    excel = native.Excel()
    log = {}
    with session(excel, book) as trial:
        build = native.excel_build(trial.opened)
        trial.capture(out, 'fresh')
        log['original'] = trial.run(0, 0, 'done')
        trial.capture(out, 'original')
        trial.call('edit', 'Plan Inputs', ENTRIES['D53'], '93')
        log['cancel'] = trial.run(CANCEL, 0, 'cancelled')
        trial.capture(out, 'cancel')
        for count in (1, 7, 8, 9):
            name = f'fault{count}'
            log[name] = trial.run(WRITE, count, 'failed', 'prior results were restored')
            trial.capture(out, name)
        log['short'] = trial.run(0, 0, 'done')
        trial.capture(out, 'short')
    with session(excel, book) as trial:
        if build != native.excel_build(trial.opened):
            raise ValueError('Excel build changed after reopening.')
        trial.capture(out, 'reopened')
        log['failed_restore'] = trial.run(RESTORE, 3, 'failed')
        trial.capture(out, 'failed_restore')
        log['replaced'] = trial.run(0, 0, 'done')
        log['abandoned'] = trial.run(ABANDON, 9, 'failed')
        trial.capture(out, 'abandoned')
    return dict(build=build, outcomes=log)


def verify(out: Path) -> dict[str, Any]:
    """Require all six saved chunks, correct worksheet status, exact rollback and protection throughout."""
    protected = saved.read_protection(out / 'fresh.xlsm')
    result = {}
    expected = {}
    for tag in ('original', 'cancel', 'fault1', 'fault7', 'fault8', 'fault9', 'short', 'reopened',
                'failed_restore', 'abandoned'):
        path = out / f'{tag}.xlsm'
        if saved.read_protection(path) != protected:
            raise ValueError(f'{tag}: different sheet protection.')
        if tag in ('original', 'short'):
            view, _ = base_population.price(load_plan_inputs(path))
            expected = view.cells
        cells = saved.read_cells(path)
        status = cells['Engine_State', 'B2'][0]
        context = [cells.get(('Engine_State', c + '14'), (None, None))[0] for c in 'BCDEFG']
        if tag in ('failed_restore', 'abandoned'):
            if status != 'none' or context != [None] * 6:
                raise ValueError(f'{tag}: failed to invalidate.')
            result[tag] = dict(status=status)
            continue
        current = tag in ('original', 'short', 'reopened')
        if status != ('current' if current else 'stale') or not all(context):
            raise ValueError(f'{tag}: wrong saved status or incomplete context.')
        if current and context != [cells['Engine_State', c + '13'][0] for c in 'BCDEFG']:
            raise ValueError(f'{tag}: saved context differs.')
        if tag in ('original', 'short'):
            prior = context
        if context != prior:
            raise ValueError(f'{tag}: prior context was not restored.')
        result[tag] = dict(status=status, **compare_saved(cells, expected))
    return result


def main(out: Path) -> None:
    """Exercise only a clean, freshly identified local product candidate."""
    if subprocess.check_output(['git', 'status', '--porcelain'], cwd=candidate.ROOT):
        raise ValueError('Use a clean local commit.')
    source = candidate.candidate(build=False)
    out.mkdir(parents=True, exist_ok=False)
    before = native.digest(source)
    book = excel_working_copy('base-plan.xlsm')
    copy_new(source, book)
    if native.digest(book) != before:
        raise ValueError('Working copy differs.')
    record = capture(book, out)
    discard_working_copy(book)
    record.update(commit=native.commit(), source=before, macos=native.macos_build(), script=native.digest(native.SCRIPT),
                  captures={path.name: native.digest(path) for path in out.glob('*.xlsm')})
    with (out / 'capture.json').open('x') as file:
        json.dump(record, file, indent=2)
    comparison = verify(out)
    with (out / 'saved.json').open('x') as file:
        json.dump(comparison, file, indent=2)
    if native.digest(source) != before or any(v.get('different') for v in comparison.values()):
        raise ValueError('Source or saved results differ. See saved.json.')


if __name__ == '__main__':
    main(Path(sys.argv[1]).resolve())
