"""Run a market mode of the parity harness in Excel for Mac and write the receipt for the pull request (unit K-7a).

The minimal Mac driver of design ``r3/design-k7.md`` (M19): mode ``hostmath`` measures Excel's ``Log``, ``Sqr``,
``Exp``, ``Cos`` and ``Sin`` and the shared ``log1p`` form on every operand class of a 1,000-pair batch, against
Python on the same Mac. LibreOffice runs the same probes on every pull request
(``test_engine_market_parity.HostMathInLibreOffice``); Excel is the host the engine ships in, and K-7 stops if any
class differs there.

    python tests/engine_market_mac.py --mode hostmath OUT_DIR          # package, export, run in Excel, receipt
    python tests/engine_market_mac.py --mode hostmath --calc OUT_DIR   # the same route with LibreOffice
    python tests/engine_market_mac.py --verify RECEIPT                 # check a receipt against this commit

The route follows ``engine_facts_mac``: package ``engine-market.xlsm`` (the engine fixture workbook with every
engine module and the harness modules, ``engine_facts_mac.package``), export the probes into a new session folder in
Excel's container, open the workbook through ``engine_state_mac.applescript`` (``open`` checks its SHA-256), call
``ParityMarket_RunIn`` on the folder (action ``market``), close it unsaved, compare every answer with Python's by hex
and keep the fixture and the workbook beside the receipt. One workbook and one Excel process throughout.

The receipt holds the commit, the host and its build, macOS's build, the architecture, the SHA-256 of every module
and of the files that decide the route, of the workbook and of the fixture; the probes by class, compared and
differing by class; the first differences; the outcome and the time. ``--verify`` exits 0 only for a receipt that
names Excel for Mac, this commit and these files, with the run done and every pinned probe compared and none
differing, missing, extra or repeated, and whose counts the files saved beside it give again. The host, its build
and the time are the run's own statement.
"""

from __future__ import annotations

import json
import platform
import sys
import time
from argparse import ArgumentParser
from collections import Counter
from collections.abc import Callable, Mapping, Sequence
from hashlib import sha256
from pathlib import Path
from shutil import copytree
from subprocess import SubprocessError
from tempfile import TemporaryDirectory
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tools'))
sys.path.insert(0, str(ROOT / 'tests'))

import engine_facts_mac
import engine_fixture
import engine_market_export as export
import engine_parity as parity
import engine_state_mac
from engine_state_mac import commit, digest, macos_build, module_hashes
from parity_fields import HOST_FIELDS

EXCEL = engine_facts_mac.EXCEL
WORKBOOK = 'engine-market.xlsm'
FIXTURE = 'fixture'
MODES = ('hostmath',)
# The probes this commit compares (test_engine_market_parity pins the same count).
PROBES = 1_040_318
FIXTURE_FILES = ('manifest.txt', 'probes.txt', 'expected.txt')
SOURCES = (Path(__file__), engine_state_mac.SCRIPT, Path(str(export.__file__)), Path(str(parity.__file__)),
           Path(str(engine_fixture.__file__)), Path(str(engine_facts_mac.__file__)))
SHOWN = 20
CALC_LIMIT = 900.0


class ExcelHost(engine_facts_mac.ExcelHost):
    """The real Excel for Mac: the facts driver's host, running the market mode."""

    def session(self, out: Path) -> Path:
        """A new folder inside Excel's container, so Excel asks for no file access."""
        from mac_funding_proof_driver import excel_working_copy

        return excel_working_copy(WORKBOOK).parent

    def run(self, workbook: Path, folder: Path) -> str:
        """Open the one workbook, run the market mode, close it unsaved; one Excel process throughout."""
        excel = engine_state_mac.Excel()
        opened = excel.call('open', workbook, digest(workbook))
        pid = excel.pid()
        try:
            excel.call('market', workbook, str(folder))
            if excel.pid() != pid:
                raise ValueError('The run changed Excel processes.')
        finally:
            excel.call('close', workbook)
        return engine_state_mac.excel_build(opened)

    def discard(self, session: Path) -> None:
        """Remove the session folder: only one the harness made in Excel's container."""
        from mac_funding_proof_driver import discard_working_copy

        discard_working_copy(session / WORKBOOK)


class CalcHost(engine_facts_mac.CalcHost):
    """Headless LibreOffice in Excel's place, running the packaged modules."""

    def run(self, workbook: Path, folder: Path) -> str:
        """Install the packaged text of every module LibreOffice runs, and run the market mode."""
        packaged = engine_facts_mac.packaged_sources(workbook)
        with TemporaryDirectory(prefix='engine-market-mac-calc-') as scratch:
            profile = Path(scratch) / 'profile'
            created = parity.create_profile(profile)
            if created.status != 'done':
                raise engine_facts_mac.HostDidNotFinish(created)
            parity.install_profile(profile, {name: packaged[name] for name in parity.loader_sources()})
            outcome = parity.run_macro(profile, 'Standard.ParityMarket.ParityMarket_Run',
                                       {parity.FOLDER_VARIABLE: str(folder)}, done=folder / 'done.txt',
                                       limit=self.limit, started=folder / 'started.txt')
        if outcome.status in ('timeout', 'missing'):
            raise engine_facts_mac.HostDidNotFinish(outcome)
        return parity.soffice_version()


def package(folder: Path) -> Path:
    """The facts driver's workbook (every engine and harness module), under this driver's name."""
    built = engine_facts_mac.package(folder)
    workbook = folder / WORKBOOK
    built.rename(workbook)
    return workbook


def probes() -> list[export.HostProbe]:
    """The M19 probes: the Texas Example's 1,000-pair batch, the other cases' parameters, the class near 1."""
    households = engine_fixture.fixture_households()
    return export.host_probes({name: households[name] for name in list(households)[:13]})


def fixture_digest(folder: Path) -> str:
    """One SHA-256 over the name and SHA-256 of every file that decides what is compared."""
    total = sha256()
    for name in FIXTURE_FILES:
        total.update(f'{name} {digest(folder / name)}\n'.encode('ascii'))
    return total.hexdigest()


def source_hashes() -> dict[str, str]:
    """The SHA-256 of each file that decides the route, by its path in the repository."""
    return {path.resolve().relative_to(ROOT).as_posix(): digest(path) for path in SOURCES}


def classes_of(folder: Path) -> list[str]:
    """The class of each probe, in order, from the probe file and Python's classes (by operation and operand)."""
    found = probes()
    written = (folder / 'probes.txt').read_text(encoding='ascii').splitlines()[1:]
    if len(written) != len(found):
        raise ValueError('The saved probes are not the ones this commit writes.')
    return [probe.check for probe in found]


def counts(folder: Path, classes: Sequence[str]) -> dict[str, Any]:
    """The comparison of a run: counts, and compared and differing by class, and the first differences."""
    report = parity.compare(folder / 'expected.txt', folder / 'actual.txt', HOST_FIELDS)
    differing = Counter(classes[d.year - 1] for d in report.first)
    return {'expected': len(classes), 'compared': report.compared, 'differing': report.differing,
            'missing': report.missing, 'extra': report.extra, 'repeated': report.repeated,
            'by_class': dict(sorted(Counter(classes).items())), 'differing_by_class': dict(sorted(differing.items())),
            'differences': [f'{classes[d.year - 1]} (probe {d.year}): {d.expected} != {d.actual}'
                            for d in report.first][:SHOWN]}


def outcome_of(folder: Path) -> tuple[str, str]:
    """How the macro ended (``done``, ``failed`` or ``no done-file``), and error.txt."""
    return (engine_facts_mac.read_text(folder / 'done.txt') or 'no done-file',
            engine_facts_mac.read_text(folder / 'error.txt'))


def run_route(out: Path, host: Any, mode: str = 'hostmath') -> dict[str, Any]:
    """Package, export, run on the host, compare and return the receipt; keep the fixture in ``out``."""
    if mode not in MODES:
        raise ValueError(f'The Mac driver runs the modes {", ".join(MODES)}, not {mode}.')
    if out.exists():
        raise FileExistsError('Use a new evidence directory.')
    out.mkdir(parents=True)
    session = host.session(out)
    try:
        workbook = package(session)
        folder = session / FIXTURE
        found = probes()
        export.write_host_probes(folder, found)
        started = time.monotonic()
        build = host.run(workbook, folder)
        seconds = time.monotonic() - started
        status, detail = outcome_of(folder)
        result = counts(folder, [probe.check for probe in found]) if status == 'done' else {}
        receipt = {
            'commit': commit(), 'host': host.name, 'host_build': build, 'macos_build': macos_build(),
            'architecture': platform.machine(), 'mode': mode, 'modules': module_hashes(),
            'sources': source_hashes(), 'workbook': digest(workbook), 'fixture': fixture_digest(folder),
            'probes': result, 'outcome': status, 'detail': detail, 'seconds': round(seconds, 1)}
        copytree(folder, out / FIXTURE)
        (out / WORKBOOK).write_bytes(workbook.read_bytes())
    finally:
        host.discard(session)
    return receipt


def current_fixture_digest() -> str:
    """The digest of the fixture this commit exports, from a fresh export."""
    with TemporaryDirectory(prefix='engine-market-mac-verify-') as scratch:
        folder = Path(scratch) / FIXTURE
        export.write_host_probes(folder, probes())
        return fixture_digest(folder)


def verify(found: Mapping[str, Any], *, fixture: Callable[[], str] | None = None) -> list[str]:
    """What is wrong with a receipt for this commit; an empty list when nothing is. ``fixture`` gives the digest the
    receipt must name; by default ``current_fixture_digest``, so that a test can replace it."""
    if fixture is None:
        fixture = current_fixture_digest
    problems: list[str] = []
    if found.get('host') != EXCEL:
        problems.append(f'The receipt is from {found.get("host")}, not {EXCEL}.')
    if found.get('commit') != commit():
        problems.append(f'The receipt is for commit {found.get("commit")}, not this one.')
    if found.get('mode') not in MODES:
        problems.append(f'The receipt is for mode {found.get("mode")}, not one of {", ".join(MODES)}.')
    if found.get('modules') != module_hashes():
        problems.append('A module source differs from the one the receipt was written for.')
    if found.get('sources') != source_hashes():
        problems.append('The driver, its script, the exporter or the comparison differ from the receipt\'s.')
    if found.get('fixture') != fixture():
        problems.append('The fixture files differ from the ones this commit exports.')
    if found.get('outcome') != 'done' or found.get('detail') != '':
        problems.append(f'The run did not finish done: {found.get("outcome")} {found.get("detail")}'.rstrip() + '.')
    result = found.get('probes') if isinstance(found.get('probes'), dict) else {}
    if result.get('expected') != PROBES or result.get('compared') != PROBES:
        problems.append(f'The receipt compared {result.get("compared")} of {result.get("expected")} probes, not the '
                        f'pinned {PROBES}.')
    for count in ('differing', 'missing', 'extra', 'repeated'):
        if result.get(count) != 0:
            problems.append(f'{result.get(count)} probes {count}.')
    for name in ('host_build', 'macos_build', 'architecture', 'workbook'):
        if not found.get(name):
            problems.append(f'The receipt names no {name}.')
    return problems


def check_evidence(out: Path, found: Mapping[str, Any]) -> list[str]:
    """What the files saved beside a receipt contradict in it; an empty list when nothing does."""
    folder, workbook = out / FIXTURE, out / WORKBOOK
    if not (folder / 'probes.txt').is_file() or not workbook.is_file():
        return ['The evidence folder holds no fixture or no workbook beside the receipt.']
    problems: list[str] = []
    if fixture_digest(folder) != found.get('fixture'):
        problems.append('The saved fixture is not the one the receipt names.')
    if digest(workbook) != found.get('workbook'):
        problems.append('The saved workbook is not the one the receipt names.')
    packaged = engine_facts_mac.packaged_sources(workbook)
    expected = engine_facts_mac.expected_sources()
    if {name: packaged.get(name) for name in expected} != expected:
        problems.append('The saved workbook does not hold every module as this commit writes it.')
    status, detail = outcome_of(folder)
    if (found.get('outcome'), found.get('detail')) != (status, detail):
        problems.append(f'The saved run files say {status} {detail}'.rstrip() + ', not what the receipt says.')
    if status == 'done' and found.get('probes') != counts(folder, classes_of(folder)):
        problems.append('The saved answers give other counts than the receipt.')
    return problems


def table(found: Mapping[str, Any]) -> str:
    """The receipt as the lines for the pull request."""
    result = found.get('probes') or {}
    rows = [f'Commit `{found["commit"]}`, {found["host"]} {found["host_build"]}, macOS {found["macos_build"]}, '
            f'{found["architecture"]}; mode {found["mode"]}.',
            f'Host math: {result.get("compared")} of {result.get("expected")} probes compared, '
            f'{result.get("differing")} differing, {result.get("missing")} missing, {result.get("extra")} extra, '
            f'{result.get("repeated")} repeated, in {found["seconds"]} s. Run: {found["outcome"]}'
            f'{" (" + found["detail"] + ")" if found["detail"] else ""}.']
    rows.extend(f'- {name}: {count:,} probes, {result.get("differing_by_class", {}).get(name, 0)} differing'
                for name, count in (result.get('by_class') or {}).items())
    rows.extend(f'- {line}' for line in result.get('differences') or [])
    return '\n'.join(rows) + '\n'


def main(argv: Sequence[str] | None = None) -> int:
    """Run a market mode in Excel for Mac (or LibreOffice), or verify a receipt. Exit 0 only for one that passes."""
    parser = ArgumentParser(description=(__doc__ or '').split('\n', maxsplit=1)[0])
    parser.add_argument('out', type=Path, nargs='?', help='a new folder for the fixture, the workbook and receipt.json')
    parser.add_argument('--mode', choices=MODES, default='hostmath', help='the market mode to run')
    parser.add_argument('--calc', action='store_true', help='run in headless LibreOffice in place of Excel')
    parser.add_argument('--verify', type=Path, help='check this receipt against the commit')
    options = parser.parse_args(argv)
    if options.verify is not None:
        found = json.loads(options.verify.read_text(encoding='utf-8'))
        problems = [*verify(found), *check_evidence(options.verify.parent, found)]
        print(table(found), end='')
        for problem in problems:
            print(problem)
        return 1 if problems else 0
    if options.out is None:
        parser.error('Name a new evidence folder, or use --verify.')
    if not options.calc and platform.system() != 'Darwin':
        parser.error('The market parity runs in Excel for Mac.')
    host = CalcHost(CALC_LIMIT) if options.calc else ExcelHost()
    try:
        found = run_route(options.out, host, options.mode)
    except (SubprocessError, OSError, ValueError) as error:
        parser.exit(1, f'{error}\n')
    (options.out / 'receipt.json').write_text(json.dumps(found, indent=2) + '\n', encoding='utf-8')
    print(table(found), end='')
    problems = [*verify(found), *check_evidence(options.out, found)]
    for problem in problems:
        print(problem)
    return 1 if problems else 0


if __name__ == '__main__':
    sys.exit(main())
