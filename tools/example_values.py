"""Write one complete Python base plan and mark its source after the last Calc save.

Start from a fresh engine draft. No market run or selected path may be present.
The Calc adapter copies the live context after calculation and restores exact
formula caches after saving. Only publish after the final exact ledger rewrite.
"""
from __future__ import annotations

from collections.abc import Callable, Mapping
from dataclasses import asdict, dataclass
from hashlib import sha256
import json
import os
from pathlib import Path
import platform
import subprocess
import sys
from tempfile import TemporaryDirectory

from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries

import candidate_layout as layout
import conversion_context
from cell_numbers import CellNumbers
import engine_context as state
import engine_market_layout as market
import engine_view_layout as paths
from risk_engine import annual, ledger_view
from risk_engine.facts import plan_facts
from risk_engine.plan_inputs import load_plan_inputs
from xlsx_values import CacheNumbers, formula_pins, write_cached_results, write_values

ROOT = Path(__file__).resolve().parents[1]
STAMP = 'B12'
NOT_RUN = 'Market risk has not been run. Run market risk to include results.'
EMPTY_STATUS = {'Z1': 'none', 'Z5': 'incomplete', 'AB3': 0}


@dataclass(frozen=True)
class ExampleReceipt:
    """Count final ledger positions once, including the empty tail and opening."""

    stamp: dict[str, object]
    years: int
    positions: int
    negative_zeros: tuple[str, ...]
    cache_type_changes: tuple[str, ...] = ()

    @property
    def negative_zero_count(self) -> int:
        """The count covers both ledger cells and formula caches."""
        return len(self.negative_zeros)


def host_key() -> dict[str, object]:
    """Use the platform-specific I1 key, including enabled ARM Linux features."""
    key: dict[str, object] = dict(machine=platform.machine(), python=platform.python_version())
    if platform.system() == 'Darwin':
        build = subprocess.check_output(['/usr/bin/sw_vers', '-buildVersion'], text=True).strip()
        key.update(macos=platform.mac_ver()[0], build=build)
    elif platform.system() == 'Linux':
        libc, version = platform.libc_ver()
        if libc != 'glibc':
            raise ValueError('A Linux build needs the glibc host key.')
        key.update(glibc=version)
        lines = Path('/proc/cpuinfo').read_text().splitlines()
        if key['machine'] == 'aarch64':
            label, features = 'Features', ('fp', 'asimd')
        else:
            label, features = 'flags', ('fma', 'avx2')
        flags = [line.partition(':')[2].split() for line in lines if line.partition(':')[0].strip() == label]
        if not flags:
            raise ValueError(f'Missing CPU {label}.')
        key.update({name: all(name in cpu for cpu in flags) for name in features})
    else:
        raise ValueError('Unknown build host.')
    return key


def build_stamp(owner_pin: Mapping[str, object] | None) -> dict[str, object]:
    """An unpinned build is always provisional, including on a Mac."""
    def git(*args: str) -> str:
        """Read the build checkout rather than the caller's working directory."""
        return subprocess.check_output(['git', *args], cwd=ROOT, text=True).strip()

    commit, tree = git('rev-parse', 'HEAD', 'HEAD^{tree}').splitlines()
    key = host_key()
    status = 'not for release'
    if owner_pin is not None:
        if key != owner_pin or key['machine'] != 'arm64' or 'macos' not in key:
            raise ValueError('The release build requires the pinned owner Mac.')
        if git('status', '--porcelain', '--untracked-files=all'):
            raise ValueError('Release values need a clean build checkout.')
        status = 'owner Mac'
    return dict(schema=1, commit=commit, tree=tree, host_key=key, status=status)


def base_view(source: Path) -> ledger_view.View:
    """Read only entered inputs and rules. Any annual refusal or review stops the build."""
    inputs = load_plan_inputs(source)
    model = annual.AnnualModel.from_facts(inputs, plan_facts(inputs))
    result = model.run(model.baseline_returns, audit=True)
    if len(result.years) != len(model.periods):
        raise ValueError('Incomplete base run.')
    return ledger_view.written_view(model, result.years)


def literals(view: ledger_view.View) -> dict[str, dict[str, ledger_view.Value]]:
    """Place the whole K6 rectangle, including blanks, with its publication metadata."""
    if view.review is not None or not 1 <= view.rows <= layout.LAST_ROW - layout.FIRST_ROW:
        raise ValueError('Cannot publish an incomplete or review plan.')
    values: dict[str, dict[str, ledger_view.Value]] = {}
    for name, headers in layout.headers().items():
        # Pass raw signed zeros through CellNumbers in both writes.
        values[name] = {f'{col}{row}': view.values[name, row, col]
                        for row in range(layout.FIRST_ROW, layout.LAST_ROW + 1) for col, _ in headers}
    if set(values) != set(layout.SHEETS) or sum(map(len, values.values())) != len(view.values):
        raise ValueError('The base view does not match the seven ledgers.')
    first = layout.FIRST_ROW
    summary = (None, None, view.rows + 1, view.cells['Projection', first, 'C'],
               view.cells['Projection', first + view.rows, 'C'])
    values[state.STATE_SHEET] = {state.CELLS[key]: value for key, value in zip(state.STORED, summary, strict=True)}
    return values


def verify_empty_comparison(path: Path) -> None:
    """Read the comparison status and both stored ranges defined by the product."""
    book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        for key in ('Engine_ConversionStatus', 'Engine_ConversionContext', 'Engine_Out_Conversion_Detail'):
            sheet, area = conversion_context.NAMES[key].replace('$', '').split('!')
            sheet = sheet.strip("'")
            if key == 'Engine_ConversionStatus':
                if book[sheet][area].value != 'none':
                    raise ValueError(f'{sheet}!{area} must show an unrun comparison.')
                continue
            left, top, right, bottom = range_boundaries(area)
            for row in book[sheet].iter_rows(min_row=top, max_row=bottom, min_col=left, max_col=right):
                for cell in row:
                    if cell.value not in (None, ''):
                        raise ValueError(f'{sheet}!{cell.coordinate} holds a previous comparison.')
    finally:
        book.close()


def verify_empty_results(path: Path) -> None:
    """Check cached status and prompts plus the full writable rectangles, including IDs."""
    book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        data = book['Risk_Data']
        for address, expected in EMPTY_STATUS.items():
            actual = data[address].value
            if actual != expected or isinstance(actual, bool):
                raise ValueError(f'Unexpected unrun market status in Risk_Data!{address}.')
        areas = [*market.OUTPUTS.values(), 'Risk_Data!Z8:Z8',
                 f'{paths.SHEET}!{paths.GRID}', f'{paths.SHEET}!{paths.CONTEXT}']
        for area in areas:
            sheet, address = area.split('!')
            left, top, right, bottom = range_boundaries(address)
            for row in book[sheet].iter_rows(min_row=top, max_row=bottom, min_col=left, max_col=right):
                for cell in row:
                    if cell.value not in (None, ''):
                        raise ValueError(f'{sheet}!{cell.coordinate} has a stored path or market metadata.')
        for sheet, address in (('Summary', 'B31'), ('Risk Results', 'B3')):
            if book[sheet][address].value != NOT_RUN:
                raise ValueError(f'Missing market prompt in {sheet}!{address}.')
    finally:
        book.close()


def check_saved(path: Path, metadata: dict[str, ledger_view.Value]) -> None:
    """Do not certify a stale context, truncated run or partial publication."""
    book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        sheet = book[state.STATE_SHEET]
        if sheet[state.CELLS['Engine_BaseStatus']].value != 'current':
            raise ValueError('The saved base is not current.')
        for address, expected in metadata.items():
            if sheet[address].value != expected:
                raise ValueError(f'Changed base summary at {address}.')
        count = sheet[state.CELLS['Engine_ChunkCount']].value
        if type(count) not in (int, float) or int(count) != count or not 1 <= count < state.column_index(
                state.SEGMENT_SOURCE_COLUMN) - 1:
            raise ValueError('Invalid live context width.')
        live, stored = sheet.iter_rows(min_row=state.LIVE_ROW, max_row=state.STORED_ROW,
                                       min_col=2, max_col=int(count) + 1, values_only=True)
        if live != stored or any(not isinstance(value, str) or not value for value in live):
            raise ValueError('Incomplete or different stored base context.')
    finally:
        book.close()
    verify_empty_results(path)
    verify_empty_comparison(path)


def recalculate(initial: Path, saved: Path, *, soffice: str | None = None, timeout: int = 240,
                market_status: str = 'none') -> CacheNumbers:
    """Persist exact typed formula results after copying the calculated live context."""
    from example_uno import calculate

    pins = formula_pins(initial)
    with TemporaryDirectory(dir=saved.parent) as work:
        calculated = Path(work) / saved.name
        results = calculate(initial, calculated, soffice=soffice, timeout=timeout, market_status=market_status)
        report = write_cached_results(calculated, None, results, pins=pins)
        os.link(calculated, saved)
    return report


def write_example(source: Path, destination: Path, *, recalculate: Callable[[Path, Path], CellNumbers] = recalculate,
                  owner_pin: Mapping[str, object] | None = None) -> ExampleReceipt:
    """Stage exact ledgers, request calculated caches, then publish a new stamped file."""
    if destination.exists() or source.resolve() == destination.resolve():
        raise ValueError('Choose a new destination for the example.')
    stamp = build_stamp(owner_pin)
    view = base_view(source)
    values = literals(view)
    destination.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=destination.parent) as folder:
        initial, saved, final = (Path(folder) / (name + source.suffix) for name in ('initial', 'saved', 'final'))
        first = write_values(source, initial, values)
        caches = recalculate(initial, saved)
        check_saved(saved, values[state.STATE_SHEET])
        if stamp != build_stamp(owner_pin):
            raise ValueError('The build source or host changed during calculation.')
        values[state.STATE_SHEET][STAMP] = json.dumps(stamp, sort_keys=True, separators=(',', ':'))
        last = write_values(saved, final, values)
        expected = sorted(f'{sheet}!{col}{row}' for sheet, row, col in view.negative_zeros)
        if first.negative_zeros != last.negative_zeros or sorted(last.negative_zeros) != expected:
            raise ValueError('The writer and the base view disagree on negative zeros.')
        receipt = ExampleReceipt(stamp, view.rows, len(view.cells),
                                 tuple(last.negative_zeros + caches.negative_zeros),
                                 tuple(caches.type_changes) if isinstance(caches, CacheNumbers) else ())
        os.link(final, destination)
    return receipt


def build_example(draft: Path, destination: Path, *,
                  owner_pin: Mapping[str, object] | None = None) -> ExampleReceipt:
    """Prepare one engine example directly from the authored input and policy draft."""
    from engine_candidate import build
    from package_macro import package_engine_candidate

    if destination.exists():
        raise FileExistsError(destination)
    if draft.suffix.lower() != '.xlsx' or destination.suffix.lower() != '.xlsm':
        raise ValueError('Build the example from an .xlsx draft into a new .xlsm file.')
    destination.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=destination.parent) as work:
        engine, priced = (Path(work) / name for name in ('engine.xlsx', 'priced.xlsx'))
        build(draft, engine, distinguish_unrun=True)
        receipt = write_example(engine, priced, owner_pin=owner_pin)
        package_engine_candidate(priced, destination)
    return receipt


def build_from_template(template: Path, destination: Path, *,
                        owner_pin: Mapping[str, object] | None = None) -> ExampleReceipt:
    """Author once and publish just the audited macro workbook beside the temporary build."""
    from check_workbook_commit import audit_engine_candidate

    if destination.exists():
        raise FileExistsError(destination)
    if not template.is_file() or template.suffix.lower() != '.xlsx' or destination.suffix.lower() != '.xlsm':
        raise ValueError('Use an existing .xlsx build template and a new .xlsm output.')
    destination.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=destination.parent) as folder:
        plan, authored, draft, book = (Path(folder) / name for name in
                                      ('plan.json', 'authored.xlsx', 'draft.xlsx', 'portfolioworkbench-model.xlsm'))
        for tool, *args in (
            ('model_plan.py', '--test-ordered-state-catalog-runtime', template, plan),
            ('author_model.py', plan, authored),
            ('package_model.py', template, plan, authored, draft),
        ):
            subprocess.run([sys.executable, ROOT / 'tools' / tool, *args], check=True)
        receipt = build_example(draft, book, owner_pin=owner_pin)
        if audit_engine_candidate(book, shipped=True):
            raise ValueError('The engine workbook failed its publication audit.')
        os.link(book, destination)
    return receipt


def build_owner_release(template: Path, destination: Path, pin: Path, approval: Path) -> ExampleReceipt:
    """Build the release values on the setup named in a reviewed pin file, and write what the build is.

    The pin file is written and read before the build, so the build is never compared with itself. It
    holds the four host key fields: machine type, Python, macOS version and build. It shows the same
    setup, not the same Mac: another Mac with these four values passes. The approval file holds the stamp, the
    workbook's digest and each module's digest, which ``mac_qualification.py`` asks for.
    """
    from pyopenvba import ExcelFile
    from release_workbook import require_no_build_records

    key = json.loads(pin.read_text(encoding='utf-8'))
    if not isinstance(key, dict):
        raise ValueError('The pin file must hold the host key of the owner Mac.')
    if approval.exists():
        raise FileExistsError(approval)
    require_no_build_records(ROOT)
    receipt = build_from_template(template, destination, owner_pin=key)
    with ExcelFile(destination) as book:
        modules = {name: sha256(text.encode()).hexdigest() for name, text in book.vba_modules().items()}
    record = dict(stamp=receipt.stamp, sha256=sha256(destination.read_bytes()).hexdigest(), modules=modules)
    with approval.open('x', encoding='utf-8') as stream:
        stream.write(json.dumps(record, indent=2, sort_keys=True) + '\n')
    return receipt


if __name__ == '__main__':
    import argparse
    parser = argparse.ArgumentParser(description='Build a current base plan with both optional analyses unrun.')
    parser.add_argument('template', type=Path)
    parser.add_argument('destination', type=Path)
    parser.add_argument('--owner-mac', nargs=2, type=Path, metavar=('PIN', 'APPROVAL'),
                        help='Build the release: PIN is the reviewed setup (machine type, Python, macOS version '
                             'and build), APPROVAL a new file')
    args = parser.parse_args()
    built = (build_owner_release(args.template, args.destination, *args.owner_mac) if args.owner_mac
             else build_from_template(args.template, args.destination))
    print(json.dumps(asdict(built), sort_keys=True))
