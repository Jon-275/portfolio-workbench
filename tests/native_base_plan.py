"""Exercise the product writer on a private Excel copy, including rollback, save and reopen.

Use PYTHONPATH=tools:tests python tests/native_base_plan.py NEW_FOLDER. The native lead
reserves Excel. Saved cell equality is separate from the live in-memory check in VBA.
"""

from __future__ import annotations

from collections.abc import Iterator, Mapping
from contextlib import contextmanager
from dataclasses import dataclass
from itertools import zip_longest
import argparse
import json
from pathlib import Path
import subprocess
from typing import Any

from pyopenvba import ExcelFile

from package_macro import verify_engine_candidate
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
    pid = excel.pid()
    if not pid:
        raise ValueError('No single Excel process.')
    opened = excel.call('open', book, native.digest(book))
    try:
        if excel.pid() != pid:
            raise ValueError('Excel changed while opening.')
        yield Trial(excel, book, pid, opened)
    finally:
        if excel.pid() != pid:
            raise ValueError(f'Excel changed processes. No close attempted. Retained {book.parent}.')
        excel.call('close', book)


def read_modules(path: Path) -> dict[str, str]:
    """Read source before Excel opens the copy and after each saved state."""
    with ExcelFile(path) as workbook:
        if workbook.forms():
            raise ValueError(f'{path.name}: unexpected VBA forms.')
        return dict(workbook.vba_modules())


def module_changes(expected: Mapping[str, str], actual: Mapping[str, str]) -> dict[str, str | list[int]]:
    """Report exact differing lines, ignoring only line endings as in the package audit."""
    changes: dict[str, str | list[int]] = {}
    for name in sorted(set(expected) | set(actual)):
        if name not in expected:
            changes[name] = 'added'
        elif name not in actual:
            changes[name] = 'missing'
        else:
            pairs = zip_longest(expected[name].splitlines(), actual[name].splitlines())
            different = [n for n, (a, b) in enumerate(pairs, 1) if a != b]
            if different:
                changes[name] = different
    return changes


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


def precision_status(trial: Trial, original: float) -> list[str]:
    """Read status after edits without clicking Calculate. Restore the exact opening literal last."""
    result = []
    checks = [('status', 'current'), ('literal', 'stale')]
    for exponent in (47, 46):
        for sign in ('-', '+'):
            checks.extend([(f'=62{sign}2^-{exponent}', 'invalid'), ('=62', 'stale')])
    for action, expected in [*checks, ('restore', 'current')]:
        status = trial.call('precision', ENTRIES['D26'], action, str(original))
        if status != expected:
            raise ValueError(f'{action} returned {status!r}, expected {expected!r}.')
        result.append(status)
    return result


def probe_sources() -> dict[str, str]:
    """Bind both ends of the live test to a clean checkout and the same automation code."""
    if subprocess.check_output(['git', 'status', '--porcelain'], cwd=candidate.ROOT):
        raise ValueError('Commit the input checks first.')
    return dict(commit=native.commit(), script=native.digest(native.SCRIPT), driver=native.digest(Path(__file__)))


def check_input_guard(out: Path) -> None:
    """Use a separate unsaved copy so status checks cannot depend on Excel file serialization."""
    sources = probe_sources()
    source = candidate.candidate(build=False)
    out.mkdir(parents=True, exist_ok=False)
    before = native.digest(source)
    book = excel_working_copy('input-check.xlsm')
    copy_new(source, book)
    verify_engine_candidate(book)
    if native.digest(book) != before:
        raise ValueError('The working copy changed.')
    initial = load_plan_inputs(book).values[26]
    if type(initial) not in (int, float) or initial != int(initial):
        raise ValueError('Expected a whole-dollar balance.')
    with session(native.Excel(), book) as trial:
        build = native.excel_build(trial.opened)
        trial.run(0, 0, 'done')
        observed = precision_status(trial, int(initial))
    if native.digest(book) != before or native.digest(source) != before:
        raise ValueError('An unsaved input check changed a file.')
    discard_working_copy(book)
    if sources != probe_sources():
        raise ValueError('The checkout or test driver changed during the input check.')
    evidence = dict(**sources, source=before, build=build, statuses=observed)
    with (out / 'precision.json').open('x') as file:
        json.dump(evidence, file, indent=2)
        file.write('\n')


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
        trial.capture(out, 'edited')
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


def require_shape(cells: saved.Cells, tag: str) -> None:
    """Check the edited literal independently from the last committed plan shape."""
    intended = 95 if tag == 'original' else 93
    if cells.get(('Plan Inputs', ENTRIES['D53'])) != (intended, None):
        raise ValueError(f'{tag}: end age changed.')
    shape = [cells.get(('Engine_State', f'B{r}'), (None, None)) for r in range(6, 11)]
    end = 93 if tag in ('short', 'reopened') else 95
    if shape != [(value, None) for value in (None, None, end - 34, 35, end)]:
        raise ValueError(f'{tag}: shape differs.')


def expected_plans(source: Path) -> tuple[Any, Any]:
    """Price both versions from the verified unmodified source before Excel starts."""
    original, _ = base_population.price(load_plan_inputs(source))
    short, _ = base_population.price(load_plan_inputs(source, overrides={'Plan Inputs': {ENTRIES['D53']: 93}}))
    if (original.rows, short.rows) != (60, 58):
        raise ValueError('Unexpected verification plan horizons.')
    return original, short


def verify(out: Path, original: Any, short: Any) -> dict[str, Any]:
    """Require all six saved chunks, correct worksheet status, exact rollback and protection throughout."""
    protected = saved.read_protection(out / 'fresh.xlsm')
    result = {}
    fresh = saved.read_cells(out / 'fresh.xlsm')
    permitted = {(sheet, f'{col}{row}') for sheet, row, col in original.cells}
    permitted.update(('Engine_State', f'B{r}') for r in range(6, 11))
    permitted.update(('Engine_State', c + '14') for c in 'BCDEFG')
    for tag in ('original', 'edited', 'cancel', 'fault1', 'fault7', 'fault8', 'fault9', 'short', 'reopened',
                'failed_restore', 'abandoned'):
        path = out / f'{tag}.xlsm'
        if saved.read_protection(path) != protected:
            raise ValueError(f'{tag}: different sheet protection.')
        cells = saved.read_cells(path)
        allowed = permitted if tag == 'original' else permitted | {('Plan Inputs', ENTRIES['D53'])}
        base_population.unchanged(fresh, cells, allowed)
        if any(cells.get(('Engine_State', c + '14'), (None, None))[1] is not None for c in 'BCDEFG'):
            raise ValueError(f'{tag}: context must contain literals only.')
        status = cells['Engine_State', 'B2'][0]
        context = [cells.get(('Engine_State', c + '14'), (None, None))[0] for c in 'BCDEFG']
        if tag in ('failed_restore', 'abandoned'):
            if status != 'none' or context != [None] * 6:
                raise ValueError(f'{tag}: failed to invalidate.')
            result[tag] = dict(status=status)
            continue
        require_shape(cells, tag)
        view = short if tag in ('short', 'reopened') else original
        current = tag in ('original', 'short', 'reopened')
        if status != ('current' if current else 'stale') or not all(context):
            raise ValueError(f'{tag}: wrong saved status or incomplete context.')
        if current and context != [cells['Engine_State', c + '13'][0] for c in 'BCDEFG']:
            raise ValueError(f'{tag}: saved context differs.')
        captured = {(s, r, c): cells.get((s, f'{c}{r}'), (None, None)) for s, r, c in view.cells}
        if tag in ('original', 'short'):
            prior = context
            prior_values = captured
        if captured != prior_values:
            raise ValueError(f'{tag}: the saved report changed after publication.')
        if context != prior:
            raise ValueError(f'{tag}: prior context was not restored.')
        result[tag] = dict(status=status, **compare_saved(cells, view.cells))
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
    verify_engine_candidate(book)
    modules = read_modules(book)
    original, short = expected_plans(book)
    record = capture(book, out)
    discard_working_copy(book)
    record.update(commit=native.commit(), source=before, macos=native.macos_build(), script=native.digest(native.SCRIPT),
                  captures={path.name: native.digest(path) for path in out.glob('*.xlsm')})
    changes = {name: module_changes(modules, read_modules(out / name)) for name in record['captures']}
    record.update(module_count=len(modules), module_changes=changes)
    with (out / 'capture.json').open('x') as file:
        json.dump(record, file, indent=2)
    for tag, view in [('original', original), ('short', short), ('replaced', short)]:
        base_population.check_zero_notice(record['outcomes'][tag], view.negative_zeros)
    comparison = verify(out, original, short)
    with (out / 'saved.json').open('x') as file:
        json.dump(comparison, file, indent=2)
    if native.digest(source) != before or any(v.get('different') for v in comparison.values()):
        raise ValueError('Source or saved results differ. See saved.json.')
    if any(changes.values()):
        raise ValueError('Saved VBA source differs. See module_changes in capture.json.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    parser.add_argument('--precision', action='store_true', help='Check live input status on an unsaved copy.')
    options = parser.parse_args()
    operation = check_input_guard if options.precision else main
    operation(options.folder.resolve())
