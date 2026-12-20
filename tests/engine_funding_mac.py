"""Run the funding year parity in Excel for Mac and write the receipt.

LibreOffice runs the VBA funding year on every population (``test_engine_funding_years``). Excel is the host the engine
ships in, so the same year mode runs there on the year controls and the regression cases, in a packaged workbook, one
Excel process at a time, and every value is compared with Python's by hex. This receipt covers isolated years. Continuous household checks,
walk fault injection and performance evidence have separate gates.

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
import math
import platform
import sys
import time
from argparse import ArgumentParser
from collections.abc import Mapping, Sequence
from pathlib import Path
from shutil import copytree
from tempfile import TemporaryDirectory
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
SOURCES = (Path(__file__), engine_state_mac.SCRIPT, Path(str(years.__file__)), Path(str(parity.__file__)),
           Path(facts_mac.__file__), Path(engine_state_mac.__file__), ROOT / 'tests' / 'parity_fields.py')
# The years the route runs: the year controls, then the regression cases (test_engine_funding_years pins both).
YEARS = 19 + 261
LIMIT = 900.0


class FundingCalcHost(facts_mac.CalcHost):
    """Headless LibreOffice in Excel's place, running the funding mode of the packaged modules."""

    def run(self, workbook: Path, folder: Path) -> str:
        """Install the packaged text of every module LibreOffice runs, and run the funding mode."""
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
        if outcome.status != 'done':
            raise facts_mac.HostDidNotFinish(outcome)
        return parity.soffice_version()


class FundingExcelHost(facts_mac.ExcelHost):
    """The real Excel for Mac, driven through the state cases' AppleScript launcher (run by the lead only)."""

    safe_to_discard = True

    def run(self, workbook: Path, folder: Path) -> str:
        """Open the one workbook, run the funding mode, close it unsaved; one Excel process throughout."""
        excel = engine_state_mac.Excel()
        self.safe_to_discard = False
        opened = excel.call('open', workbook, digest(workbook))
        try:
            pid = excel.pid()
            if not pid:
                raise ValueError('No single Excel process owns this run.')
            excel.call('funding', workbook, str(folder))
            if excel.pid() != pid:
                raise ValueError('The run changed Excel processes.')
        finally:
            excel.call('close', workbook)
            self.safe_to_discard = True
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
        observation = dict(host=host.name, host_build=build, seconds=round(seconds, 1),
                           macos_build=macos_build(), architecture=platform.machine())
        (folder / 'host.json').write_text(json.dumps(observation), encoding='utf-8')
        status, detail, _ = facts_mac.outcome_of(folder)
        found_receipt = receipt(host.name, build, workbook, folder, chosen, status=status, detail=detail,
                                seconds=seconds)
        copytree(folder, out / FIXTURE)
        (out / WORKBOOK).write_bytes(workbook.read_bytes())
    finally:
        if isinstance(host, FundingExcelHost) and not host.safe_to_discard:
            print(f'Excel did not confirm closure. Session preserved at {session}', file=sys.stderr)
        else:
            host.discard(session)
    return found_receipt


def unique(pairs: Sequence[tuple[str, Any]]) -> dict[str, Any]:
    """Reject duplicate JSON or text keys before they can collapse into one."""
    values: dict[str, Any] = {}
    for key, value in pairs:
        if key in values:
            raise ValueError(f'Duplicate receipt key {key!r}.')
        values[key] = value
    return values


def counts_from(path: Path) -> dict[str, int]:
    """Read each named counter exactly once."""
    return unique([(k, int(v)) for k, v in (line.split(' ') for line in path.read_text('ascii').splitlines())])


def artifacts(folder: Path) -> dict[str, str]:
    """Bind the actual host output and the full ordered fixture to the receipt."""
    return {p.name: digest(p) for p in folder.iterdir() if p.is_file()}


def source_hashes() -> dict[str, str]:
    """Identify the local driver, launcher and fixture sources."""
    return {path.resolve().relative_to(ROOT).as_posix(): digest(path) for path in SOURCES}


def receipt(host: str, build: str, workbook: Path, folder: Path, found: Sequence[years.Year], *, status: str,
            detail: str, seconds: float) -> dict[str, Any]:
    """The receipt of one run: the host, the sources, the years, the values compared and the run's own receipt."""
    report = parity.compare(folder / 'expected.txt', folder / 'actual.txt', YEAR_FIELDS) if status == 'done' \
        else None
    counts = counts_from(folder / 'receipt.txt') if (folder / 'receipt.txt').exists() else {}
    expected = counts_from(folder / 'receipt_expected.txt')
    recorded = json.loads((folder / 'host.json').read_text(encoding='utf-8'), object_pairs_hook=unique)
    return {
        'commit': commit(), 'host': host, 'host_build': build, 'macos_build': recorded['macos_build'],
        'architecture': recorded['architecture'], 'modules': module_hashes(),
        'sources': source_hashes(), 'artifacts': artifacts(folder),
        'workbook': digest(workbook), 'outcome': status, 'detail': detail, 'years': len(found),
        'values': {'compared': report.compared if report else 0, 'differing': report.differing if report else 0,
                   'missing': report.missing if report else 0, 'extra': report.extra if report else 0,
                   'repeated': report.repeated if report else 0, 'subnormal': report.subnormal if report else 0},
        'differences': [f'{d.year} {d.field}: {d.expected} != {d.actual}' for d in report.first] if report else [],
        'receipt': counts, 'receipt_expected': expected, 'seconds': round(seconds, 1),
    }


def verify(found: Mapping[str, Any], out: Path | None = None, *, host: str = EXCEL) -> list[str]:
    """Rebuild the expected route and re-read the packaged evidence before accepting a receipt."""
    problems: list[str] = []
    if found.get('host') != host:
        problems.append(f'The receipt names {found.get("host")!r}, not {host}.')
    if found.get('years') != YEARS:
        problems.append(f'The receipt holds {found.get("years")} years, not {YEARS}.')
    if not out:
        problems.append('Missing evidence folder.')
    if problems or out is None:
        return problems
    build, seconds = found.get('host_build'), found.get('seconds')
    if not isinstance(build, str) or not build.strip():
        return ['Missing host build.']
    if type(seconds) not in (float, int) or not math.isfinite(seconds) or seconds <= 0:
        return ['Missing or invalid run time.']
    folder, workbook = out / FIXTURE, out / WORKBOOK
    route = route_years()
    if len(route) != YEARS:
        return ['The canonical route changed length.']
    try:
        status, detail, errors = facts_mac.outcome_of(folder)
        if status != 'done' or detail or errors:
            return [f'Host did not finish cleanly: {status}, {detail}, {errors}']
        if found.get('artifacts') != artifacts(folder) or found.get('workbook') != digest(workbook):
            return ['The evidence files changed.']
        recorded = json.loads((folder / 'host.json').read_text(encoding='utf-8'), object_pairs_hook=unique)
        if facts_mac.read_text(folder / 'started.txt') != 'started' or (
                facts_mac.read_text(folder / 'answered.txt') != str(YEARS)):
            return ['Missing start or incorrect answered-year count.']
        system, machine = found.get('macos_build'), found.get('architecture')
        if not isinstance(system, str) or not system.strip() or not isinstance(machine, str) or not machine.strip():
            return ['Missing host system or architecture.']
        if host == EXCEL and not system[0].isdigit():
            return ['Expected native macOS host information.']
        if recorded != dict(host=host, host_build=build, seconds=seconds, macos_build=system, architecture=machine):
            return ['Host or timing differs from the recorded session.']
        with TemporaryDirectory() as tmp:
            expected = Path(tmp) / FIXTURE
            years.write_years(expected, route)
            for name, checksum in artifacts(expected).items():
                if digest(folder / name) != checksum:
                    return [f'The canonical route differs in {name}.']
        packaged = facts_mac.packaged_sources(workbook)
        for name, text in facts_mac.expected_sources().items():
            if packaged.get(name) != text:
                return [f'The workbook holds a different {name} module.']
        replay = receipt(host, build, workbook, folder, route, status=status, detail=detail, seconds=seconds)
    except (OSError, ValueError, KeyError, IndexError) as exc:
        return [f'Invalid evidence: {exc}']
    if json.dumps(found, sort_keys=True) != json.dumps(replay, sort_keys=True):
        problems.append('The receipt does not match this checkout, host and evidence.')
    if replay['receipt'] != years.year_receipt(route):
        problems.append('Host counters do not match the complete Python route.')
    if replay['values'] != dict(compared=len(years.year_ledger(route)), differing=0, missing=0,
                                extra=0, repeated=0, subnormal=0):
        problems.append(f'The values are not all equal by hex: {replay["values"]}.')
    return problems


def main(argv: Sequence[str] | None = None) -> int:
    """Run the route in Excel (or LibreOffice with ``--calc``), or verify a receipt."""
    parser = ArgumentParser(description=__doc__.split('\n', 1)[0])
    parser.add_argument('path', type=Path)
    parser.add_argument('--calc', action='store_true')
    parser.add_argument('--verify', action='store_true')
    arguments = parser.parse_args(argv)
    if arguments.verify:
        try:
            saved = json.loads(arguments.path.read_text(encoding='utf-8'), object_pairs_hook=unique)
            problems = verify(saved, arguments.path.parent) if isinstance(saved, dict) else ['Invalid receipt.']
        except (OSError, ValueError) as exc:
            problems = [str(exc)]
        print('\n'.join(problems) or 'The receipt shows the funding year route passing in Excel for Mac.')
        return 1 if problems else 0
    host: facts_mac.Host = FundingCalcHost(LIMIT) if arguments.calc else FundingExcelHost()
    found = run_route(arguments.path, host)
    (arguments.path / 'receipt.json').write_text(json.dumps(found, indent=1) + '\n', encoding='utf-8')
    print(json.dumps({name: found[name] for name in ('host', 'outcome', 'years', 'values', 'receipt', 'seconds')}))
    problems = verify(found, arguments.path, host=host.name)
    for problem in problems:
        print(problem)
    return int(bool(problems))


if __name__ == '__main__':
    raise SystemExit(main())
