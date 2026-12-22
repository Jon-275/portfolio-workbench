"""Test base calculation with a second active workbook in a reserved, empty Excel for Mac session."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import subprocess

from openpyxl import Workbook

import engine_candidate_workbook as candidate
import engine_state_mac as native
from input_order import ENTRIES
from excel_session import copy_new, discard_working_copy, excel_working_copy
from package_macro import verify_engine_candidate

SCRIPT = Path(__file__).with_suffix('.applescript')
MODES = ('manual', 'automatic')
STEPS = (
    ('current', 61, 'done|', ''),
    ('stale', 0, 'cancelled|', 'prior results are unchanged'),
    ('stale', 0, 'failed|', 'prior results were restored'),
    ('none', 0, 'failed|', 'results are marked as not current'),
    ('current', 59, 'done|', ''),
)


def verify(mode: str, lines: list[str]) -> None:
    """Check the five live observations before accepting the session as a pass."""
    if mode not in MODES or len(lines) != len(STEPS) + 2 or not lines[0].startswith('build|/') or lines[-1] != 'closed':
        raise ValueError(f'{mode} did not complete. Last observation: {lines[-1:]!r}')
    for step, (status, rows, prefix, phrase) in enumerate(STEPS, 1):
        index, before, after, state, count, *trace, outcome = lines[step].split('|', 10)
        jurisdiction = 'TX' if step == 1 else 'FL'
        # The entered state, its segment of the market assumption record, then readiness, status and message.
        if trace != [jurisdiction] * 2 + ['OK', 'missing', '']:
            raise ValueError(f'{mode} step {step} has an incorrect state mirror or market indicators: {trace}')
        expected = 11 if mode == 'manual' else 21 + step
        if (index, float(before), float(after), state, float(count)) != (str(step), expected, expected, status, rows):
            raise ValueError(f'{mode} step {step} changed the sentinel or has wrong state or report length.')
        fault = {3: 'Injected fault: the context was written.',
                 4: 'Injected fault: the write stopped after 3 sheets.'}.get(step, '')
        if (not outcome.startswith(prefix) or phrase not in outcome or fault not in outcome
                or 'Excel settings could not be restored' in outcome or 'Could not refresh the workbook' in outcome):
            raise ValueError(f'{mode} step {step}: {outcome}')


def control_book(path: Path) -> None:
    """Create a macro-free workbook with one dependent formula and no links to the plan."""
    control = Workbook()
    control.active.title = 'Control'
    control.active['A1'] = 1
    control.active['B1'] = '=A1+1'
    with path.open('xb') as output:
        control.save(output)
    control.close()


def exercise(out: Path, source: Path, pinned: str, pid: str, mode: str) -> str:
    """Run one isolated mode and retain diagnostics even when a witness fails."""
    plan = excel_working_copy('isolation.xlsm')
    control = plan.with_name('control.xlsx')
    copy_new(source, plan)
    verify_engine_candidate(plan)
    control_book(control)
    control_hash = native.digest(control)
    if native.digest(plan) != pinned or native.Excel().pid() != pid:
        raise ValueError('Working copy or Excel process changed before launch.')
    process = subprocess.run(['/usr/bin/osascript', str(SCRIPT), pid, str(plan), pinned, str(control), control_hash,
                              ENTRIES['D53'], ENTRIES['D136'], mode], capture_output=True, text=True)
    lines = process.stdout.splitlines()
    with (out / f'{mode}.json').open('x') as file:
        json.dump(dict(control=control_hash, source=pinned, lines=lines, stderr=process.stderr,
                       returncode=process.returncode), file, indent=2)
    if process.returncode or native.Excel().pid() != pid:
        raise ValueError(f'{mode} session did not close reliably. See {out}. Retained {plan.parent}.')
    if native.digest(plan) != pinned or native.digest(control) != control_hash:
        raise ValueError(f'An unsaved copy changed. Retained {plan.parent}.')
    if lines and (lines[-1] == 'closed' or lines[-1].startswith('failed|')):
        discard_working_copy(plan)
    verify(mode, lines)
    return native.excel_build(lines[0])


def identity() -> dict[str, str]:
    """Bind the evidence to the clean checkout and exact launcher."""
    if subprocess.check_output(['git', 'status', '--porcelain'], cwd=candidate.ROOT):
        raise ValueError('Use a clean checkout.')
    return dict(commit=native.commit(), script=native.digest(SCRIPT), driver=native.digest(Path(__file__)))


def main(out: Path) -> None:
    """Check the same candidate in both modes with no save, reopen or security-policy changes."""
    start = identity()
    source = candidate.candidate(build=False)
    before = native.digest(source)
    pid = native.Excel().pid()
    if not pid:
        raise ValueError('One existing empty Excel session is required.')
    out.mkdir(parents=True, exist_ok=False)
    with (out / 'started.json').open('x') as file:
        json.dump(dict(**start, source=before, modes=MODES), file, indent=2)
    builds = [exercise(out, source, before, pid, mode) for mode in MODES]
    if builds[0] != builds[1] or identity() != start or native.digest(source) != before:
        raise ValueError('Excel build, checkout or candidate changed.')
    with (out / 'passed.json').open('x') as file:
        json.dump(dict(**start, source=before, build=builds[0], modes=MODES, macos=native.macos_build(),
                       not_checked=native.NOT_CHECKED), file, indent=2)
    print(f'Both calculation modes passed. Evidence in {out}')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    main(parser.parse_args().folder.resolve())
