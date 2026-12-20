"""Run the funding year parity in Excel for Mac and write the receipt (unit K-5d: the skeleton; K-5f adds the rest).

LibreOffice runs the VBA funding year on every population (``test_engine_funding_years``). Excel is the host the engine
ships in, so the same year mode runs there on the year controls and the regression cases, in a packaged workbook, one
Excel process at a time, and every value is compared with Python's by hex. The skeleton runs the years only; unit
K-5f adds the timing per year, the ``Long`` overflow mutant and the walk probes (design K-5 section 6.2).

    python tests/engine_funding_mac.py OUT_DIR            # package, export, run in Excel, write OUT_DIR/receipt.json
    python tests/engine_funding_mac.py --calc OUT_DIR     # the same route with LibreOffice in Excel's place
    python tests/engine_funding_mac.py --verify RECEIPT   # check a receipt against this commit

The route: package the test workbook of ``engine_facts_mac`` (every engine module and the harness modules), export
the years (``engine_funding_years.write_years``) into a new session folder inside Excel's container, open the
workbook through ``engine_state_mac.applescript`` (``open`` checks its SHA-256), call ``ParityFunding_RunIn`` with
the folder (``funding``), close it unsaved, then compare ``actual.txt`` with ``expected.txt`` and the receipts. Only
the lead runs the Excel route; ``--calc`` runs everywhere LibreOffice does.
"""

from __future__ import annotations

import json
import platform
import sys
import time
from argparse import ArgumentParser
from collections.abc import Mapping, Sequence
from pathlib import Path
from shutil import copytree
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tools'))
sys.path.insert(0, str(ROOT / 'tests'))

import engine_facts_mac as facts_mac
import engine_funding_years as years
import engine_parity as parity
import engine_state_mac
from engine_state_mac import commit, digest, macos_build, module_hashes
from parity_fields import YEAR_FIELDS

EXCEL = facts_mac.EXCEL
WORKBOOK = facts_mac.WORKBOOK
FIXTURE = 'fixture'
SOURCES = (Path(__file__), engine_state_mac.SCRIPT, Path(str(years.__file__)), Path(str(parity.__file__)))
# The years the route runs: the year controls, then the regression cases (test_engine_funding_years pins both).
YEARS = 17 + 261
LIMIT = 900.0


class FundingCalcHost(facts_mac.CalcHost):
    """Headless LibreOffice in Excel's place, running the funding mode of the packaged modules."""

    def run(self, workbook: Path, folder: Path) -> str:
        """Install the packaged text of every module LibreOffice runs, and run the funding mode."""
        from tempfile import TemporaryDirectory

        packaged = facts_mac.packaged_sources(workbook)
        with TemporaryDirectory(prefix='engine-funding-mac-calc-') as scratch:
            profile = Path(scratch) / 'profile'
            created = parity.create_profile(profile)
            if created.status != 'done':
                raise facts_mac.HostDidNotFinish(created)
            parity.install_profile(profile, {name: packaged[name] for name in parity.loader_sources()})
            outcome = parity.run_macro(profile, 'Standard.ParityFunding.ParityFunding_Run',
                                       {parity.FOLDER_VARIABLE: str(folder)}, done=folder / 'done.txt',
                                       limit=self.limit, started=folder / 'started.txt')
        if outcome.status in ('timeout', 'missing'):
            raise facts_mac.HostDidNotFinish(outcome)
        return parity.soffice_version()


class FundingExcelHost(facts_mac.ExcelHost):
    """The real Excel for Mac, driven through the state cases' AppleScript launcher (run by the lead only)."""

    def run(self, workbook: Path, folder: Path) -> str:
        """Open the one workbook, run the funding mode, close it unsaved; one Excel process throughout."""
        excel = engine_state_mac.Excel()
        opened = excel.call('open', workbook, digest(workbook))
        pid = excel.pid()
        try:
            excel.call('funding', workbook, str(folder))
            if excel.pid() != pid:
                raise ValueError('The run changed Excel processes.')
        finally:
            excel.call('close', workbook)
        return engine_state_mac.excel_build(opened)


def route_years() -> list[years.Year]:
    """The years of the route: the year controls, then the regression cases."""
    return [*years.controls(), *years.regression()]


def run_route(out: Path, host: facts_mac.Host, found: Sequence[years.Year] | None = None) -> dict[str, Any]:
    """Package, export, run on the host, compare and return the receipt; keep the fixture in ``out``."""
    if out.exists():
        raise FileExistsError('Use a new evidence directory.')
    out.mkdir(parents=True)
    chosen = list(route_years() if found is None else found)
    session = host.session(out)
    try:
        workbook = facts_mac.package(session)
        folder = session / FIXTURE
        years.write_years(folder, chosen)
        started = time.monotonic()
        build = host.run(workbook, folder)
        seconds = time.monotonic() - started
        status, detail, _ = facts_mac.outcome_of(folder)
        found_receipt = receipt(host.name, build, workbook, folder, chosen, status=status, detail=detail,
                                seconds=seconds)
        copytree(folder, out / FIXTURE)
        (out / WORKBOOK).write_bytes(workbook.read_bytes())
    finally:
        host.discard(session)
    return found_receipt


def receipt(host: str, build: str, workbook: Path, folder: Path, found: Sequence[years.Year], *, status: str,
            detail: str, seconds: float) -> dict[str, Any]:
    """The receipt of one run: the host, the sources, the years, the values compared and the run's own receipt."""
    report = parity.compare(folder / 'expected.txt', folder / 'actual.txt', YEAR_FIELDS) if status == 'done' \
        else None
    counts = {name: int(value) for name, value in (row.split(' ') for row in (folder / 'receipt.txt').read_text(
        encoding='ascii').splitlines())} if (folder / 'receipt.txt').exists() else {}
    expected = {name: int(value) for name, value in (row.split(' ') for row in (
        folder / 'receipt_expected.txt').read_text(encoding='ascii').splitlines())}
    return {
        'commit': commit(), 'host': host, 'host_build': build, 'macos_build': macos_build(),
        'architecture': platform.machine(), 'modules': module_hashes(),
        'sources': {path.resolve().relative_to(ROOT).as_posix(): digest(path) for path in SOURCES},
        'workbook': digest(workbook), 'outcome': status, 'detail': detail, 'years': len(found),
        'values': {'compared': report.compared if report else 0, 'differing': report.differing if report else 0,
                   'missing': report.missing if report else 0, 'extra': report.extra if report else 0,
                   'subnormal': report.subnormal if report else 0},
        'differences': [f'{d.year} {d.field}: {d.expected} != {d.actual}' for d in report.first] if report else [],
        'receipt': counts, 'receipt_expected': expected, 'seconds': round(seconds, 1),
    }


def verify(found: Mapping[str, Any]) -> list[str]:
    """Each reason a receipt does not show the route passing in Excel for Mac at this commit; empty when it does."""
    problems = []
    if found.get('host') != EXCEL:
        problems.append(f'The receipt names {found.get("host")!r}, not {EXCEL}.')
    if found.get('commit') != commit():
        problems.append('The receipt names another commit.')
    if found.get('modules') != module_hashes():
        problems.append('The receipt names other module sources.')
    if found.get('outcome') != 'done':
        problems.append(f'The run ended {found.get("outcome")!r}: {found.get("detail")}')
    if found.get('years') != YEARS:
        problems.append(f'The receipt holds {found.get("years")} years, not {YEARS}.')
    values = found.get('values', {})
    if any(values.get(name) for name in ('differing', 'missing', 'extra', 'subnormal')) or not values.get('compared'):
        problems.append(f'The values are not all equal by hex: {values}.')
    if found.get('receipt') != found.get('receipt_expected'):
        problems.append('The run\'s receipt is not Python\'s.')
    return problems


def main(argv: Sequence[str] | None = None) -> int:
    """Run the route in Excel (or LibreOffice with ``--calc``), or verify a receipt."""
    parser = ArgumentParser(description=__doc__.split('\n', 1)[0])
    parser.add_argument('path', type=Path)
    parser.add_argument('--calc', action='store_true')
    parser.add_argument('--verify', action='store_true')
    arguments = parser.parse_args(argv)
    if arguments.verify:
        problems = verify(json.loads(arguments.path.read_text(encoding='utf-8')))
        print('\n'.join(problems) or 'The receipt shows the funding year route passing in Excel for Mac.')
        return 1 if problems else 0
    host: facts_mac.Host = FundingCalcHost(LIMIT) if arguments.calc else FundingExcelHost()
    found = run_route(arguments.path, host)
    (arguments.path / 'receipt.json').write_text(json.dumps(found, indent=1) + '\n', encoding='utf-8')
    print(json.dumps({name: found[name] for name in ('host', 'outcome', 'years', 'values', 'receipt', 'seconds')}))
    return 0 if found['outcome'] == 'done' and not found['values']['differing'] else 1


if __name__ == '__main__':
    raise SystemExit(main())
