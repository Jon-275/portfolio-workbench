"""Recheck the four additional real Calc sessions from the K8b product complement."""
from __future__ import annotations

from collections.abc import Callable
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from devloop_partition import digest, require
import market_transaction as market
import product_context as context
import product_faults as faults
import product_review as review
import product_state_receipts as state
import shown_verdict
from workbook_formulas import FormulaView


def driver(folder: Path, install: Callable[[Path], None]) -> None:
    """Recreate the exact disposable instrumentation without starting Calc."""
    profile = folder / 'profile'
    stamp = profile / 'user/extensions/buildid'
    require(stamp.read_bytes() == state.HOST.split()[-1].encode('ascii'), 'Wrong Calc build.')

    def modules(path: Path) -> dict[str, bytes]:
        return {p.name: p.read_bytes() for p in (path / 'user/basic/Standard').iterdir()
                if p.suffix in ('.xba', '.xlb')}

    with TemporaryDirectory() as temp:
        fresh = Path(temp)
        (fresh / 'user').mkdir()
        install(fresh)
        expected = modules(fresh)
        require(bool(expected) and modules(profile) == expected, 'Wrong product driver.')


def check_review(book: Path, folder: Path, protected: str) -> None:
    """Require the exact decision, stale withholding, full posted prefix and macro-free reopen."""
    driver(folder, review.install)
    raw = folder / 'capture'
    require(digest(raw / book.name) == digest(book), 'Review candidate changed.')
    cells = review.gates(book)
    lines, _, _ = state.execution(raw, book.name, review.commands(cells))
    for line in lines:
        state.check_cleanup(line)
    require(len(lines) == 5 and lines[0].startswith('call CalculatePlan -> done|')
            and lines[1:3] == ['status edited stale', 'status restored current']
            and lines[3].startswith('call CalculatePlan -> review|The plan needs review.')
            and 'The comparison was not run.' in lines[3] and lines[4] == 'save review.xlsx -> automatic calculation True',
            'Incomplete review sequence.')
    with ZipFile(raw / 'review.xlsx') as saved:
        require(not any('vbaproject' in name.lower() for name in saved.namelist()), 'Macros in review snapshot.')
    for tag in ('prior', 'live', 'reopened'):
        require(review.read_state(raw, tag) == protected, 'Wrong review protection.')
    for tag in ('stale', 'live', 'reopened'):
        observed = (raw / f'{tag}-gates.txt').read_text('ascii').splitlines()
        require(review.withheld(observed, cells) == review.COUNTS, 'Wrong review withholding.')
    inputs = review.load_plan_inputs(book)
    view = review.expected(review.annual.AnnualModel.from_facts(inputs, review.facts.plan_facts(inputs)))
    counts = review.check_ledgers(raw, view, review.base_population.comparison_for(inputs))
    require(review.STOP[:2] == (2029, 'StepBudget') and review.STOP[4] == 7 and view.rows == 2
            and counts['base_cells_per_read'] == 58968 and counts['comparison_cells_per_read'] == 1210,
            'Wrong review prefix.')


def reader_order(root: Path) -> None:
    """Require the four registered edit orders in addition to the matrix's full multiset replay.

    The registered list of each group gives its number of edits, so a lost, added or moved edit fails.
    """
    from test_product_reader_groups import probes

    for i in range(4):
        lines = (root / f'group-{i}/cases/commands.txt').read_text('ascii').splitlines()
        names = [line[6:] for line in lines if line.startswith('proof ') and not line.startswith('proof restore-')]
        require(bool(names) and names == [case.name for case in probes(str(i))], f'Wrong reader group {i} order or size.')


def replay(book: Path, folder: Path) -> None:
    """Base, conversion, native and reader replay remain required from the original state matrix."""
    reader_order(folder.parent / 'reader')
    with FormulaView(book) as sheets:
        protected = 'protected ' + '1' * len(sheets.sheetnames)
    for module, name in ((faults, 'faults'), (context, 'context')):
        lane = folder / name / 'product' / name
        raw = lane / 'captured'
        driver(lane, module.install)
        with TemporaryDirectory() as temp:
            plan = Path(temp) / 'plan.xlsm'
            if name == 'faults':
                inputs = market.plan_copy(book, plan)
            else:
                context.prepare(book, Path(temp))
                state.same_parts(Path(temp) / 'staged.xlsm', lane / 'staged.xlsm')
            state.same_parts(plan, lane / plan.name)
        require(digest(lane / plan.name) == digest(raw / plan.name), 'Changed prepared plan.')
        commands = module.commands()
        result, _, _ = state.execution(raw, plan.name, commands)
        for line in result:
            state.check_cleanup(line)
        for line in commands:
            if line.startswith('capture '):
                with (raw / (line.split()[1] + '.txt')).open('r', encoding='ascii') as stream:
                    require(stream.readline().rstrip() == protected, 'Wrong protection.')
        if name == 'faults':
            faults.check_outcomes(result)
            faults.verify(inputs, raw)
        else:
            context.verify(lane)
    check_review(book, folder / 'review/product/review', protected)
    shown_verdict.verify_capture(book, folder / 'review/product/shown', 'following')
