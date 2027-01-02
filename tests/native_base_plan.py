"""Exercise the product writer on a private Excel copy, including rollback, save and reopen.

Use PYTHONPATH=tools:tests python tests/native_base_plan.py NEW_FOLDER. The native lead
reserves Excel. Saved cell equality is separate from the live in-memory check in VBA.
"""

from __future__ import annotations

from collections.abc import Iterator, Mapping
from contextlib import contextmanager
from dataclasses import dataclass, field
from itertools import zip_longest
import argparse
import json
from pathlib import Path
import subprocess
import time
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
from excel_session import copy_new, discard_working_copy, excel_working_copy
from risk_engine.plan_inputs import load_plan_inputs
from workbook_formulas import FormulaView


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
        if (not result.startswith(expected + '|') or phrase not in result
                or 'Excel settings could not be restored' in result or 'Could not refresh the workbook' in result):
            raise ValueError(f'Unexpected outcome: {result}.')
        return result


@contextmanager
def session(excel: native.Excel, book: Path, *, owner: str | None = None,
            pinned: str | None = None) -> Iterator[Trial]:
    """Never reopen a failed workbook, and never discard a session without a confirmed close."""
    pid = excel.pid()
    if not pid:
        raise ValueError('No single Excel process.')
    digest = native.digest(book)
    if (owner is not None and pid != owner) or (pinned is not None and digest != pinned):
        raise ValueError('Excel process or working copy changed before open.')
    opened = excel.call('open', book, digest)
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


def transfers(trial: Trial, original: float) -> list[dict[str, str]]:
    """Re-enter both immediate binary neighbours by Value2, retaining the user's clipboard."""
    if original != 20000 or ENTRIES['D26'] != 'D29':
        raise ValueError('Expected the original pre-tax opening balance at Plan Inputs!D29.')
    records = []
    for direction in ('-1', '1'):
        value = original + int(direction) * 1. / 274877906944.
        if float(f'{value:.16g}') == value or float(f'{value:.17g}') != value:
            raise ValueError('The witness no longer needs 17 digits.')
        record = {}
        for phase in ('formula', 'literal', 'after'):
            if phase == 'after':
                record['outcome'] = trial.run(0, 0, 'failed', 'Plan Inputs!D29')
            line = trial.call('precision-transfer', trial.pid, phase, direction)
            kind = 'formula' if phase == 'formula' else 'literal'
            if line != f'{kind}|{direction}|invalid|#N/A|0':
                raise ValueError(f'Wrong live {phase} precision witness: {line}.')
            record[phase] = line
        record['restored'] = trial.call('precision', ENTRIES['D26'], 'restore', '20000')
        if record['restored'] != 'current':
            raise ValueError('The original literal did not recover its prior results.')
        records.append(record)
    return records


LOGICAL_STEPS = {
    'boolean': 'logical|vl1|stale|0',
    'committed': 'logical|vl1|current|61',
    'text': 'text|vt4:TRUE|stale|0',
    'restored': 'logical|vl1|current|61',
    'error': 'error|#N/A|invalid|0',
    'after': 'error|#N/A|invalid|0',
    'retry': 'logical|vl1|current|61',
}


def validate_logical(record: object) -> None:
    """Require typed observations, a successful commit and the exact input diagnostic on refusal."""
    if not isinstance(record, dict) or record.keys() != LOGICAL_STEPS.keys() | {'commit', 'refusal'}:
        raise ValueError('Missing or unexpected logical entry evidence.')
    for phase, expected in LOGICAL_STEPS.items():
        if record[phase] != expected:
            raise ValueError(f'Unexpected logical entry at {phase}: {record[phase]!r}.')
    outcome = record['commit']
    if (not isinstance(outcome, str) or not outcome.startswith('done|') or 'could not be restored' in outcome
            or 'Could not refresh' in outcome):
        raise ValueError(f'Logical entry did not commit cleanly: {outcome!r}.')
    if record['refusal'] != 'failed|Calculation stopped. Calculation error at Inputs!B25 fed by Plan Inputs!E28':
        raise ValueError(f"Wrong error for the inactive entry: {record['refusal']!r}.")


def logical_transfer(trial: Trial) -> dict[str, str]:
    """Commit a literal logical, then verify text and error edits without saving or recalculating by hand."""
    record = {}
    for phase, expected in LOGICAL_STEPS.items():
        if phase == 'committed':
            record['commit'] = trial.run(0, 0, 'done')
        elif phase == 'after':
            record['refusal'] = trial.run(0, 0, 'failed', 'Plan Inputs!E28')
        line = trial.call('logical-transfer', trial.pid, phase)
        if line != expected:
            raise ValueError(f'Wrong live {phase} logical witness: {line!r}, expected {expected!r}.')
        record[phase] = line
    validate_logical(record)
    return record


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
    with session(native.Excel(), book, pinned=before) as trial:
        build = native.excel_build(trial.opened)
        trial.run(0, 0, 'done')
        observed = precision_status(trial, int(initial))
        evidence_rows = transfers(trial, initial)
        logical = logical_transfer(trial)
    if native.digest(book) != before or native.digest(source) != before:
        raise ValueError('An unsaved input check changed a file.')
    discard_working_copy(book)
    if sources != probe_sources():
        raise ValueError('The checkout or test driver changed during the input check.')
    evidence = dict(**sources, source=before, build=build, statuses=observed, transfers=evidence_rows,
                    logical=logical, macos=native.macos_build())
    with (out / 'precision.json').open('x') as file:
        json.dump(evidence, file, indent=2)
        file.write('\n')


STATES = {
    'fresh': ('none', 0), 'original': ('current', 61), 'edited': ('stale', 0), 'cancel': ('stale', 0),
    'fault1': ('stale', 0), 'fault7': ('stale', 0), 'fault8': ('stale', 0), 'fault9': ('stale', 0),
    'short': ('current', 59), 'reopened': ('current', 59), 'failed_restore': ('none', 0), 'abandoned': ('none', 0),
}


def observe(trial: Trial, tag: str) -> str:
    """Read the owned workbook without editing, saving or asking Excel to calculate."""
    line = trial.call('base-state', trial.pid)
    status, rows, flag = line.split('|')
    if (status, float(rows)) != STATES[tag] or flag not in ('saved', 'dirty'):
        raise ValueError(f'{tag}: unexpected live state {line!r}.')
    return line


def wait_for_save(trial: Trial, tag: str, before: str) -> str:
    """Wait for an in-app save of the same file. A clean opening still needs fresh formula caches."""
    if tag != 'fresh' and before.endswith('|saved'):
        return before
    original = native.digest(trial.book)
    print(f'{tag}: Save {trial.book} in Excel now. Leave it open.', flush=True)
    deadline = time.monotonic() + 600
    while time.monotonic() < deadline:
        time.sleep(1)
        answer = observe(trial, tag)
        if answer.endswith('|saved') and (tag != 'fresh' or native.digest(trial.book) != original):
            return answer
    raise ValueError(f'{tag}: no confirmed in-app save within 10 minutes.')


def protection_flags(flags: dict[str, dict[str, str]]) -> dict[str, dict[str, str]]:
    """Excel omits explicit false flags for selecting locked and unlocked cells on save."""
    return {sheet: {key: value for key, value in attrs.items()
                    if not (key in ('selectLockedCells', 'selectUnlockedCells') and value == '0')}
            for sheet, attrs in flags.items()}


def check_file(path: Path, tag: str, pinned: str, modules: dict[str, str],
               protection: dict[str, dict[str, str]]) -> None:
    """Bind an Excel-written package to its exact bytes, verified module sources, protection and caches."""
    if native.digest(path) != pinned:
        raise ValueError(f'{tag}: saved copy changed.')
    changed = module_changes(modules, read_modules(path))
    if changed:
        raise ValueError(f'{tag}: saved VBA source changed: {changed}.')
    if protection_flags(saved.read_protection(path)) != protection_flags(protection):
        raise ValueError(f'{tag}: saved protection differs from the candidate.')
    with FormulaView(path) as view:
        status, rows = view.cell('Engine_State', 'B2'), view.cell('Report_Data', 'Q2')
        if (not status.is_formula or not rows.is_formula or type(rows.value) not in (int, float)
                or (status.value, rows.value) != STATES[tag]):
            raise ValueError(f'{tag}: incorrect saved state or row count {status.value!r}, {rows.value!r}.')


@dataclass
class Matrix:
    """A single candidate, Excel process and source set for every capture and independent reopening."""

    out: Path
    excel: native.Excel
    pid: str
    modules: dict[str, str]
    protection: dict[str, dict[str, str]]
    in_app_save: bool
    build: str = ''
    settings: str = ''
    hashes: dict[str, str] = field(default_factory=dict)
    observations: dict[str, dict[str, str]] = field(default_factory=dict)

    def require_settings(self, trial: Trial) -> None:
        """Check application and live sheet protection against the verified candidate's first opening."""
        current = trial.call('settings')
        if not current or native.changed_lines(self.settings, current):
            raise ValueError('Application settings or protection changed across saves.')

    @contextmanager
    def opened(self, book: Path, pinned: str) -> Iterator[Trial]:
        """Keep one Excel build and the same session owner across all phases."""
        with session(self.excel, book, owner=self.pid, pinned=pinned) as trial:
            build = native.excel_build(trial.opened)
            if not self.build:
                self.build = build
                self.settings = trial.call('settings')
            if not build or build != self.build:
                raise ValueError('Excel build changed.')
            self.require_settings(trial)
            yield trial
            self.require_settings(trial)
        if self.excel.pid() != self.pid:
            raise ValueError('Excel changed during close.')

    def save(self, trial: Trial, tag: str) -> None:
        """Record live witnesses on both sides of the save, then verify the captured file separately."""
        before = observe(trial, tag)
        if self.in_app_save:
            after = wait_for_save(trial, tag, before)
        else:
            trial.call('save')
            after = observe(trial, tag)
        if not after.endswith('|saved'):
            raise ValueError(f'{tag}: Excel still has unsaved changes.')
        self.require_settings(trial)
        pin = native.digest(trial.book)
        path = self.out / f'{tag}.xlsm'
        copy_new(trial.book, path)
        check_file(path, tag, pin, self.modules, self.protection)
        if native.digest(trial.book) != pin:
            raise ValueError(f'{tag}: workbook changed during capture.')
        self.hashes[path.name] = pin
        self.observations[tag] = dict(before=before, after=after)

    def reopen(self) -> None:
        """Open fresh private copies of all twelve captures and read their live formulas without saving."""
        if set(self.observations) != STATES.keys() or len(self.hashes) != len(STATES):
            raise ValueError('Incomplete base capture matrix.')
        for tag in STATES:
            path = self.out / f'{tag}.xlsm'
            pin = self.hashes[path.name]
            book = excel_working_copy('base-plan.xlsm')
            copy_new(path, book)
            check_file(book, tag, pin, self.modules, self.protection)
            with self.opened(book, pin) as trial:
                self.observations[tag]['reopened'] = observe(trial, tag)
            if native.digest(book) != pin or native.digest(path) != pin:
                raise ValueError(f'{tag}: a read-only check changed the file.')
            discard_working_copy(book)


def capture(book: Path, matrix: Matrix, source: str) -> dict[str, Any]:
    """Save fresh, current, stale, replaced, unrecoverable and abandoned results and the reopened copy."""
    log = {}
    with matrix.opened(book, source) as trial:
        matrix.save(trial, 'fresh')
        if matrix.hashes['fresh.xlsm'] == source:
            raise ValueError('Excel did not save the fresh candidate.')
        log['original'] = trial.run(0, 0, 'done')
        matrix.save(trial, 'original')
        trial.call('edit', 'Plan Inputs', ENTRIES['D53'], '93')
        matrix.save(trial, 'edited')
        log['cancel'] = trial.run(CANCEL, 0, 'cancelled')
        matrix.save(trial, 'cancel')
        for count in (1, 7, 8, 9):
            name = f'fault{count}'
            log[name] = trial.run(WRITE, count, 'failed', 'prior results were restored')
            matrix.save(trial, name)
        log['short'] = trial.run(0, 0, 'done')
        matrix.save(trial, 'short')
    with matrix.opened(book, matrix.hashes['short.xlsm']) as trial:
        matrix.save(trial, 'reopened')
        log['failed_restore'] = trial.run(RESTORE, 3, 'failed', 'results are marked as not current')
        matrix.save(trial, 'failed_restore')
        log['replaced'] = trial.run(0, 0, 'done')
        log['abandoned'] = trial.run(ABANDON, 9, 'failed', 'nothing was put back')
        matrix.save(trial, 'abandoned')
    return dict(build=matrix.build, outcomes=log)


def require_shape(cells: saved.Cells, tag: str) -> None:
    """Check the edited literal independently from the last committed plan shape."""
    intended = 95 if tag == 'original' else 93
    if cells.get(('Plan Inputs', ENTRIES['D53'])) != (intended, None):
        raise ValueError(f'{tag}: end age changed.')
    shape = [cells.get(('Engine_State', f'B{r}'), (None, None)) for r in range(6, 11)]
    end = 93 if tag in ('short', 'reopened', 'failed_restore', 'abandoned') else 95
    if shape != [(value, None) for value in (None, None, end - 34, 35, end)]:
        raise ValueError(f'{tag}: shape differs.')


def expected_plans(source: Path) -> tuple[Any, Any, dict[str, base_population.Comparison]]:
    """Price both versions from the verified unmodified source before Excel starts."""
    inputs = {'original': load_plan_inputs(source),
              'short': load_plan_inputs(source, overrides={'Plan Inputs': {ENTRIES['D53']: 93}})}
    original, _ = base_population.price(inputs['original'])
    short, _ = base_population.price(inputs['short'])
    if (original.rows, short.rows) != (60, 58):
        raise ValueError('Unexpected verification plan horizons.')
    return original, short, {tag: base_population.comparison_for(plan) for tag, plan in inputs.items()}


def verify(out: Path, original: Any, short: Any, comparisons: dict[str, base_population.Comparison]) -> dict[str, Any]:
    """Require all eight saved chunks, correct worksheet status, exact rollback and protection throughout."""
    protected = saved.read_protection(out / 'fresh.xlsm')
    result = {}
    fresh = saved.read_cells(out / 'fresh.xlsm')
    if fresh.get(('Plan Inputs', ENTRIES['D53'])) != (95, None):
        raise ValueError('Fresh plan has the wrong age.')
    empty = [f'B{row}' for row in range(6, 11)] + [c + '14' for c in 'BCDEFGHI']
    if any(fresh.get(('Engine_State', cell), (None, None)) != (None, None) for cell in empty):
        raise ValueError('Fresh workbook already has a published state.')
    permitted = {(sheet, f'{col}{row}') for sheet, row, col in original.cells}
    permitted.update(('Engine_State', f'B{r}') for r in range(6, 11))
    permitted.update(('Engine_State', c + '14') for c in 'BCDEFGHI')
    prior_comparison = None
    compares = base_population.compares()
    if compares:
        base_population.empty_comparison(fresh, comparisons['original'])
    for tag in ('original', 'edited', 'cancel', 'fault1', 'fault7', 'fault8', 'fault9', 'short', 'reopened',
                'failed_restore', 'abandoned'):
        path = out / f'{tag}.xlsm'
        if saved.read_protection(path) != protected:
            raise ValueError(f'{tag}: different sheet protection.')
        cells = saved.read_cells(path)
        allowed = permitted if tag == 'original' else permitted | {('Plan Inputs', ENTRIES['D53'])}
        if compares:
            expected = comparisons['short' if tag in ('short', 'reopened', 'failed_restore', 'abandoned') else 'original']
            state = 'current' if tag in ('original', 'short', 'reopened') else 'stale'
            frozen = base_population.check_comparison(cells, expected, state, prior_comparison)
            if tag == 'reopened' and frozen != prior_comparison:
                raise ValueError('Comparison changed on reopening.')
            prior_comparison = frozen
            allowed = allowed | set(frozen)
        base_population.unchanged(fresh, cells, allowed)
        if any(cells.get(('Engine_State', c + '14'), (None, None))[1] is not None for c in 'BCDEFGHI'):
            raise ValueError(f'{tag}: context must contain literals only.')
        status = cells['Engine_State', 'B2'][0]
        context = [cells.get(('Engine_State', c + '14'), (None, None))[0] for c in 'BCDEFGHI']
        require_shape(cells, tag)
        if tag in ('failed_restore', 'abandoned'):
            if status != 'none' or context != [None] * 8:
                raise ValueError(f'{tag}: failed to invalidate.')
            result[tag] = dict(status=status, comparison_cells=1210 if compares else 0)
            continue
        view = short if tag in ('short', 'reopened') else original
        current = tag in ('original', 'short', 'reopened')
        if status != ('current' if current else 'stale') or not all(context):
            raise ValueError(f'{tag}: wrong saved status or incomplete context.')
        if current and context != [cells['Engine_State', c + '13'][0] for c in 'BCDEFGHI']:
            raise ValueError(f'{tag}: saved context differs.')
        captured = {(s, r, c): cells.get((s, f'{c}{r}'), (None, None)) for s, r, c in view.cells}
        if tag in ('original', 'short'):
            prior = context
            prior_values = captured
        if captured != prior_values:
            raise ValueError(f'{tag}: the saved report changed after publication.')
        if context != prior:
            raise ValueError(f'{tag}: prior context was not restored.')
        result[tag] = dict(status=status, comparison_cells=1210 if compares else 0, **compare_saved(cells, view.cells))
    return result


def main(out: Path, *, in_app_save: bool = False) -> None:
    """Exercise only a clean, freshly identified local product candidate."""
    start = probe_sources()
    source = candidate.candidate(build=False)
    out.mkdir(parents=True, exist_ok=False)
    before = native.digest(source)
    book = excel_working_copy('base-plan.xlsm')
    copy_new(source, book)
    if native.digest(book) != before:
        raise ValueError('Working copy differs.')
    verify_engine_candidate(book)
    modules = read_modules(book)
    original, short, comparisons = expected_plans(book)
    excel = native.Excel()
    owner = excel.pid()
    if not owner:
        raise ValueError('Use one reserved Excel process.')
    matrix = Matrix(out, excel, owner, modules, saved.read_protection(source), in_app_save)
    record = capture(book, matrix, before)
    discard_working_copy(book)
    record.update(**start, source=before, macos=native.macos_build(), captures=matrix.hashes,
                  in_app_save=in_app_save, observations=matrix.observations, not_checked=native.NOT_CHECKED)
    changes = {name: module_changes(modules, read_modules(out / name)) for name in record['captures']}
    record.update(module_count=len(modules), module_changes=changes)
    with (out / 'capture.json').open('x') as file:
        json.dump(record, file, indent=2)
    for tag, view in [('original', original), ('short', short), ('replaced', short)]:
        base_population.check_zero_notice(record['outcomes'][tag], view.negative_zeros)
    comparison = verify(out, original, short, comparisons)
    with (out / 'saved.json').open('x') as file:
        json.dump(comparison, file, indent=2)
    if native.digest(source) != before or any(v.get('different') for v in comparison.values()):
        raise ValueError('Source or saved results differ. See saved.json.')
    if any(changes.values()):
        raise ValueError('Saved VBA source differs. See module_changes in capture.json.')
    if start != probe_sources():
        raise ValueError('The checkout changed before reopening.')
    matrix.reopen()
    final = {path.name: native.digest(path) for path in out.glob('*.xlsm')}
    if final != matrix.hashes or native.digest(source) != before or start != probe_sources():
        raise ValueError('The checkout, source or saved files changed during reopening.')
    with (out / 'reopened.json').open('x') as file:
        json.dump(record, file, indent=2)
    print(f'All twelve Excel states passed. Evidence in {out}')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    modes = parser.add_mutually_exclusive_group()
    modes.add_argument('--precision', action='store_true', help='Check live input status on an unsaved copy.')
    modes.add_argument('--in-app-save', action='store_true', help='Wait for an in-app Save on each dirty copy.')
    options = parser.parse_args()
    if options.precision:
        check_input_guard(options.folder.resolve())
    else:
        main(options.folder.resolve(), in_app_save=options.in_app_save)
