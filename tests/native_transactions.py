"""Exercise four product actions on one disposable Mac Excel candidate. No builds or scripted saves.

With the verified candidate cached, use PYTHONPATH=tools:tests python tests/native_transactions.py NEW_FOLDER.
Start with one empty Excel process in Automatic mode. Save once in-app when prompted and leave it open.
--short uses 124 to 125 instead of 35 to 95. --buttons calls the public wrappers (dismiss three dialogs).
The default invokes the same runner without dialogs, including real cancellation between paired legs.
--verify rechecks the captured workbook and receipt without Excel on the same clean revision.
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from datetime import datetime
import json
from pathlib import Path
from subprocess import check_output
import time
from typing import Any

from openpyxl.utils.cell import get_column_letter
from openpyxl.utils.datetime import to_excel

import base_population
from cell_numbers import CellNumbers
from conversion_reference import detail_cells
from conversion_transaction import segments, summary
import engine_candidate_workbook as candidate
import engine_fixture_workbook as saved
import engine_state_mac as native
from input_order import fixture_entries
from excel_session import copy_new, discard_working_copy, excel_working_copy
from market_transaction import KEY, LIVE, STAMP
import native_base_plan as base
from risk_engine import market_batch as bootstrap
from package_macro import verify_engine_candidate
from risk_engine.facts import assumptions, plan_facts
from risk_engine.market import path_model, path_specs
from risk_engine.paths import Guardrail
from risk_engine.plan_inputs import PlanInputs, load_plan_inputs
from saved_ledger import same
from shared_state_baseline import zero_returns
from view_transaction import BANNERS, NEEDS_BATCH, SHEET
from workbook_formulas import Cell, FormulaView

SCRIPT = Path(__file__).with_suffix('.applescript')
STATE = 'Engine_State'
TARGET = 'Income_Targeting'
SETTINGS = (0., 1235., 250000.)
Coord = tuple[str, str]
Record = dict[str, Any]


def inputs(short: bool) -> dict[str, dict[str, Any]]:
    """Only these edits differentiate this proof from the packaged example."""
    changes: dict[str, dict[str, Any]] = {'Risk_Settings': {'B29': 1, 'B30': 137}, TARGET: {'B21': 1234}}
    if short:
        changes['Plan Inputs'] = fixture_entries({
            'D8': 124, 'D10': 124, 'D53': 125, **zero_returns('D', joint=False, opening=2026)})
    return changes


@dataclass(frozen=True)
class Step:
    """A deterministic live witness, independent of all observed workbook cells."""

    tag: str
    args: tuple[str, ...]
    outcome: str = ''
    required: tuple[str, ...] = ()
    phases: str = ''
    amount: int = 1235
    stale_comparison: bool = False
    market: str = 'current'
    code: int | None = 1
    request: int = 1001

    def expected(self, rows: int) -> str:
        """Read requested and displayed codes independently. A selector edit never commits a view."""
        marker = str(self.code) if self.code else '-'
        view = self.market if self.code else 'none'
        compare = 'stale' if self.stale_comparison else 'current'
        return '|'.join(('current', compare, self.market, view, str(self.request), marker, marker,
                         BANNERS[view], str(rows), '138' if self.market == 'stale' else '137',
                         str(self.amount), '-' if self.stale_comparison else str(self.amount),
                         'current' if self.market == 'current' else 'incomplete', 'OK'))


def steps(buttons: bool) -> tuple[Step, ...]:
    """Test both stale domains, replacement, invalid requests, cancellation and idle CancelCalculate."""
    def action(stage: int, name: str) -> tuple[str, ...]:
        """Use the public dialog wrapper only when explicitly requested."""
        return ('call', name) if buttons else ('run', str(stage), '0')

    amount = ('edit', TARGET, 'B21')
    seed = ('edit', 'Risk_Settings', 'B30')
    select = ('edit', SHEET, 'B3')
    return (
        Step('plan', action(0, 'CalculatePlan'), 'done', phases='base=done;compare=done', amount=1234,
             market='missing', code=None, request=1),
        Step('market', action(100, 'CalculateMarket'), 'done', code=None, request=1, amount=1234),
        Step('between', ('run', '103', '2'), 'cancelled', ('Cancelled after path 1.', 'No cells changed.'),
             code=None, request=1, amount=1234),
        Step('fixed', action(200, 'ViewPath'), 'done', request=1, amount=1234),
        Step('changed', (*amount, '1235'), stale_comparison=True, request=1),
        Step('restored', (*amount, '1234'), amount=1234, request=1),
        Step('again', (*amount, '1235'), stale_comparison=True, request=1),
        Step('interrupted', ('run', '303', '1'), 'cancelled', ('Comparison cancelled.',),
             phases='base=skipped;compare=cancelled', stale_comparison=True, request=1),
        Step('comparison', ('run', '300', '0'), 'done', phases='base=skipped;compare=done', request=1),
        Step('selected', (*select, '1001')),
        Step('cancel', ('run', '203', '1'), 'cancelled', ('Calculation cancelled.', 'prior results are unchanged.')),
        Step('invalid', (*select, '2'), request=2),
        Step('badcode', ('run', '200', '0'), 'failed', ('Code outside the batch.',), request=2),
        Step('reselect', (*select, '1001')),
        Step('stale', (*seed, '138'), market='stale'),
        Step('blocked', ('run', '200', '0'), 'failed', (NEEDS_BATCH,), market='stale'),
        Step('undo', (*seed, '137')),
        Step('flexible', ('run', '200', '0'), 'done', code=1001),
        Step('marker', (*select, '1'), code=1001, request=1),
        Step('idle', ('call', 'CancelCalculate'), 'done', code=1001, request=1),
    )


def check_live(observations: list[Record], short: bool, buttons: bool) -> None:
    """Reject a missing event, unexpected transition, changed marker or cleanup failure."""
    for step, row in zip(steps(buttons), observations, strict=True):
        check_step(step, row, short)


def check_step(step: Step, row: Record, short: bool) -> None:
    """Check an individual action immediately and again from the receipt."""
    outcome = row['outcome']
    if (row['tag'] != step.tag or row['args'] != list(step.args) or row['phases'] != step.phases
            or row['live'] != step.expected(2 if short else 61)
            or (not outcome.startswith(step.outcome + '|') if step.outcome else outcome != 'edited')
            or any(message not in outcome for message in step.required)
            or any(message in outcome.lower() for message in (
                'could not refresh', 'could not be restored', 'could not be marked',
                'results are marked as not current', 'sheets could not be read'))):
        raise ValueError(f'{step.tag}: unexpected live receipt {row!r}.')


def check_cell(key: Coord, cell: Cell, value: object, *, formula: bool = False) -> None:
    """Compare exact numbers, strings, blanks and provenance. A formula cannot replace an engine output."""
    if cell.is_formula != formula or cell.kind in ('e', 'b') or not same(value, cell.value):
        raise ValueError(f'{key}: expected {"formula" if formula else "literal"} {str(value)[:100]!r}, '
                         f'found {cell.kind!r} {str(cell.value)[:100]!r}.')


def market_cells(plan: PlanInputs, live: str, stamp: float, *,
                 tape: bootstrap.MarketTapeReceipt | None = None) -> dict[Coord, str | float]:
    """Compute the trial and funding records to the plan horizon with the release Python builder."""
    risk = plan.risk
    settings = bootstrap.RunSettings(risk.pairs, risk.seed, risk.volatility, risk.vary_inflation, risk.inflation_sd,
                                     risk.persistence, risk.inflation_lower, risk.inflation_upper)
    calendar = bootstrap.NativeAnnualModel.from_facts(plan, plan_facts(plan))
    captures = bootstrap.build_captures(calendar, settings, calendar.ages[-1], live, stamp, progress=None, tape=tape)
    from market_full import rank_cells
    captures['Risk_Data'].update(rank_cells(captures))
    numbers = CellNumbers()
    return {(sheet, address): value if isinstance(value, str) else numbers.cell(f'{sheet}!{address}', float(value))
            for sheet, data in captures.items() for address, value in data.items()}


def path_cells(plan: PlanInputs) -> dict[Coord, float | None]:
    """Independently replay the flexible path including prior nominal openings and every unused slot."""
    spec = next(s for s in path_specs(plan, assumptions(plan), pairs=1) if s.code == 1001)
    calendar = bootstrap.NativeAnnualModel.from_facts(plan, plan_facts(plan))
    path = path_model(plan, spec).run(spec.returns, audit=True, guardrail=Guardrail(*plan.risk.guardrail),
                                     planned_openings=bootstrap.planned_openings(plan, calendar))
    cells: dict[Coord, float | None] = {(SHEET, f'{c}{r}'): None for r in range(7, 132) for c in 'ABCDEFGH'}
    prior = path.opening_balance
    numbers = CellNumbers()
    for row, year in enumerate(path.years, 7):
        values = (year.age, year.year, prior, year.real_balance, year.nominal_balance,
                  year.real_shortfall, year.real_cut, int(year.short))
        for col, value in zip('ABCDEFGH', values, strict=True):
            cells[SHEET, f'{col}{row}'] = numbers.cell(f'{SHEET}!{col}{row}', float(value))
        prior = year.nominal_balance
    if len(path.years) != len(calendar.ages):
        raise ValueError('Unexpected path length.')
    return cells


def verify_values(book: FormulaView, plan: PlanInputs, window: list[float]) -> dict[str, int]:
    """Only the run clock and live formula keys come from Excel. Independently price all four grids."""
    live, stamp = book.cell(*LIVE), book.cell(*STAMP)
    if (not live.is_formula or not isinstance(live.value, str) or not live.value.startswith('native-risk-v6|')
            or len(live.value) > 32767 or not isinstance(stamp.value, float)
            or not window[0] <= stamp.value <= window[1] or window[1] - window[0] > 605 / 86400):
        raise ValueError('Unexpected market context or run clock.')
    view, _ = base_population.price(plan)
    detail = detail_cells(plan, SETTINGS)
    path = path_cells(plan)
    batch = market_cells(plan, live.value, stamp.value)
    if (len(view.cells), len(detail), len(path)) != (58968, 1210, 1000) or batch[KEY] != live.value:
        raise ValueError('Unexpected output coverage.')
    literals: dict[Coord, object] = {(s, f'{c}{r}'): v for (s, r, c), v in view.cells.items()}
    literals.update(detail)
    literals.update(path)
    literals.update({(SHEET, 'B3'): 1., (SHEET, 'K3'): 1001., (SHEET, 'L3'): live.value, (SHEET, 'M3'): 1.,
                     (SHEET, 'N3'): 137., (STATE, 'J105'): ''.join(segments(SETTINGS))})
    for row, value in enumerate((None, None, view.rows + 1, plan.values[8], plan.values[53]), 6):
        literals[STATE, f'B{row}'] = value
    formulas: dict[Coord, object] = {(STATE, 'B2'): 'current', (STATE, 'B101'): 'current',
                                     (STATE, 'J104'): ''.join(segments(SETTINGS)), ('Report_Data', 'Q2'): view.rows + 1,
                                     ('Risk_Data', 'Z1'): 'current', ('Risk_Data', 'Z5'): 'current',
                                     ('Engine_State', 'AL3'): 'OK', (SHEET, 'E3'): 1001., (SHEET, 'H3'): 'current',
                                     (SHEET, 'A4'): BANNERS['current'], (SHEET, 'K4'): 1.}
    for i in range(3):
        formulas['Risk_Data', f'AX{i + 5}'] = batch['Funding_Path_Data', f'A{i + 8}']
    for letter in 'BCDEFGHI':
        chunk = book.cell(STATE, letter + '13')
        if not chunk.is_formula or not isinstance(chunk.value, str) or not chunk.value:
            raise ValueError(f'Base context missing at {letter}13.')
        literals[STATE, letter + '14'] = literals[STATE, letter + '105'] = chunk.value
        formulas[STATE, letter + '104'] = chunk.value
    for address, value in zip(('B29', 'B30', 'B32'), (1, 137, 0), strict=True):
        literals['Risk_Settings', address] = value
    for address, value in zip(('B5', 'B21', 'B36'), SETTINGS, strict=True):
        literals[TARGET, address] = value
    block = {address: v for (_, address), v in detail.items() if v is not None}
    formulas.update({(TARGET, a): v for a, v in summary(block).items()})
    for key, value in literals.items():
        check_cell(key, book.cell(*key), value)
    for key, value in formulas.items():
        check_cell(key, book.cell(*key), value, formula=True)
    slots = 0
    for sheet, start, finish, first, last in (('Risk_Trials', 8, 2040, 1, 286),
                                              ('Funding_Path_Data', 8, 10, 1, 4792),
                                              ('Risk_Data', 6, 11, 26, 26)):
        for row in range(start, finish + 1):
            for col in range(first, last + 1):
                key = sheet, get_column_letter(col) + str(row)
                check_cell(key, book.cell(*key), batch.pop(key, None))
                slots += 1
    for address in ('Z12', 'Z13', 'Z14'):
        key = 'Risk_Data', address
        check_cell(key, book.cell(*key), batch.pop(key))
    if batch:
        raise ValueError(f'Market reference overflow: {next(iter(batch))}.')
    return dict(literals=len(literals), reports=len(formulas), market_slots=slots, rank_ids=3, years=view.rows)


class Guarded(native.Excel):
    """Restrict each event to one PID, exact workbook path and fixed proof operations."""

    def __init__(self, owner: str, book: Path) -> None:
        """Bind the same path for opening, closing and rechecking the saved workbook."""
        self.owner, self.book = owner, book

    def call(self, action: str, workbook: Path, *arguments: str) -> str:
        """Check both outside and inside the bridge. Never close another file after an exception."""
        if (workbook != self.book or workbook.name != candidate.NAME or workbook.is_symlink()
                or self.pid() != self.owner or action not in ('open', 'close', 'settings', 'edit', 'observe',
                                                             'run', 'call', 'phases', 'saved')):
            raise ValueError('Unexpected Excel file, process or operation.')
        result = check_output(['/usr/bin/osascript', str(SCRIPT), action, self.owner, workbook.name, str(workbook),
                               *arguments], text=True).strip()
        if self.pid() != self.owner:
            raise ValueError('Excel changed during operation.')
        return result


def wait_for_save(trial: base.Trial, original: str) -> str:
    """A single owner-initiated save must write new bytes to the owned path."""
    print(f'Save {trial.book} once in Excel now and leave it open.', flush=True)
    deadline = time.monotonic() + 600
    while time.monotonic() < deadline:
        time.sleep(1)
        if trial.call('saved') == 'saved':
            digest = native.digest(trial.book)
            if digest != original:
                return digest
    raise ValueError('No confirmed save within 10 minutes.')


def exercise(trial: base.Trial, matrix: base.Matrix, short: bool, buttons: bool) -> Record:
    """Collect exact live transitions before any save. Fail immediately at the first discrepancy."""
    for sheet, changes in inputs(short).items():
        for address, value in changes.items():
            if trial.call('edit', sheet, address, str(value)) != 'edited':
                raise ValueError(f'Unable to prepare {sheet}!{address}.')
    seen: list[Record] = []
    earliest = latest = 0.
    for step in steps(buttons):
        if step.tag == 'market':
            earliest = to_excel(datetime.now()) - 2 / 86400
        outcome = trial.call(*step.args)
        if step.tag == 'market':
            latest = to_excel(datetime.now()) + 2 / 86400
        matrix.require_settings(trial)
        phases = trial.call('phases') if step.phases else ''
        row = dict(tag=step.tag, args=list(step.args), outcome=outcome, phases=phases, live=trial.call('observe'))
        seen.append(row)
        check_step(step, row, short)
        print(f'{step.tag}: {outcome}', flush=True)
    if seen[-1]['outcome'] != seen[-3]['outcome']:
        raise ValueError('Idle cancellation changed the last outcome.')
    return dict(steps=seen, window=[earliest, latest], short=short, buttons=buttons)


def identity(source: Path) -> Record:
    """Bind the driver, VBA sources, verified candidate and actual revision to one clean tree."""
    if check_output(['git', '-C', str(candidate.ROOT), 'status', '--porcelain'], text=True).strip():
        raise ValueError('Use a clean checkout.')
    if source.name != candidate.NAME:
        raise ValueError('Unexpected candidate filename.')
    before = native.digest(source)
    verify_engine_candidate(source)
    if native.digest(source) != before:
        raise ValueError('Candidate changed during verification.')
    return dict(commit=native.commit(), source=before, modules=native.module_hashes(),
                driver=native.digest(Path(__file__)), script=native.digest(SCRIPT), tree=candidate.tree_hash())


def verify(folder: Path, short: bool, buttons: bool) -> dict[str, int]:
    """Replay the receipt offline. Recheck the exact capture, inputs, modules, protection and every result."""
    source = candidate.candidate(build=False)
    receipt = folder / 'receipt.json'
    if native.digest(receipt) != (folder / 'receipt.sha256').read_text().strip():
        raise ValueError('Receipt checksum mismatch.')
    report = json.loads(receipt.read_text())
    observed = folder / candidate.NAME
    if (report['identity'] != identity(source) or report['saved'] != native.digest(observed)
            or report['saved'] == report['identity']['source'] or report['short'] is not short
            or report['buttons'] is not buttons or not report['build'] or not report['settings']
            or not report['pid'].isdigit() or not report['os']):
        raise ValueError('Unexpected receipt identity.')
    check_live(report['steps'], short, buttons)
    final = report['steps'][-1]['live']
    if (report['after'] != final or report['reopened'] != final
            or report['steps'][-1]['outcome'] != report['steps'][-3]['outcome']):
        raise ValueError('Idle cancellation, saved or reopened result changed.')
    changed = base.module_changes(base.read_modules(source), base.read_modules(observed))
    if changed or (base.protection_flags(saved.read_protection(source))
                   != base.protection_flags(saved.read_protection(observed))):
        raise ValueError(f'Changed VBA or protection: {changed}.')
    plan = load_plan_inputs(source, overrides=inputs(short))
    if (load_plan_inputs(observed) != plan or plan.values[53] - plan.values[8] != (1 if short else 60)
            or (plan.risk.seed, plan.risk.pairs, plan.risk.vary_inflation) != (137, 1, False)):
        raise ValueError('Saved inputs differ from the known household.')
    with FormulaView(observed) as workbook:
        counts = verify_values(workbook, plan, report['window'])
    if native.digest(observed) != report['saved'] or native.digest(source) != report['identity']['source']:
        raise ValueError('Workbook changed during verification.')
    return counts


def capture(folder: Path, short: bool, buttons: bool) -> None:
    """Operate only on an exclusive same-name copy and leave uncertain sessions intact."""
    source = candidate.candidate(build=False)
    fingerprint = identity(source)
    pid = native.Excel().pid()
    if not pid:
        raise ValueError('Start with exactly one existing, empty Excel process.')
    folder.mkdir(parents=True)
    book = excel_working_copy(source.name)
    copy_new(source, book)
    print(f'Disposable session {book}', flush=True)
    matrix = base.Matrix(folder, Guarded(pid, book), pid, base.read_modules(source), saved.read_protection(source), True)
    with matrix.opened(book, fingerprint['source']) as trial:
        report = exercise(trial, matrix, short, buttons)
        if native.digest(book) != fingerprint['source'] or trial.call('saved') != 'dirty':
            raise ValueError('Workbook was already saved or changed.')
        pinned = wait_for_save(trial, fingerprint['source'])
        report['after'] = trial.call('observe')
        if report['after'] != report['steps'][-1]['live']:
            raise ValueError('Live results changed during save.')
        copy_new(book, folder / source.name)
    if (native.digest(folder / source.name) != pinned or base.module_changes(matrix.modules, base.read_modules(book))
            or base.protection_flags(saved.read_protection(book)) != base.protection_flags(matrix.protection)):
        raise ValueError('Saved identity changed before reopen.')
    with matrix.opened(book, pinned) as trial:
        report['reopened'] = trial.call('observe')
    if native.digest(book) != pinned or identity(source) != fingerprint:
        raise ValueError('Workbook or checkout changed during the session.')
    discard_working_copy(book)
    report.update(identity=fingerprint, pid=pid, build=matrix.build, os=native.macos_build(),
                  settings=matrix.settings, saved=pinned)
    receipt = folder / 'receipt.json'
    with receipt.open('x') as stream:
        stream.write(json.dumps(report, indent=2) + '\n')
    with (folder / 'receipt.sha256').open('x') as stream:
        stream.write(native.digest(receipt) + '\n')


def main() -> None:
    """The verifier is host-free and can recheck the same immutable evidence directory."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    parser.add_argument('--short', action='store_true')
    parser.add_argument('--buttons', action='store_true')
    parser.add_argument('--verify', action='store_true')
    options = parser.parse_args()
    if not options.verify:
        capture(options.folder, options.short, options.buttons)
    print(json.dumps(verify(options.folder, options.short, options.buttons), indent=2))


if __name__ == '__main__':
    main()
