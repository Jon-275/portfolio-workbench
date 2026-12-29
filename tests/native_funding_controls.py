"""Additional Excel-only controls for the annual engine, on isolated disposable copies.

Run with PYTHONPATH=tools:tests python tests/native_funding_controls.py NEW_DIRECTORY.
The ordinary probes use the unmodified package. Each lab copy differs in one named module.
"""

from __future__ import annotations

import json
from pathlib import Path
import shutil
import subprocess
import sys
from typing import Any

import engine_facts_mac as facts
import engine_fixture as fixture
import engine_funding_export as export
import engine_funding_mac as annual
import engine_parity as parity
import engine_state_mac as native
import engine_year_opening as opening
from parity_fields import PROBE_FIELDS, ANNUAL_FIELDS, STATE_PLACES

BATCH = 8
CALL = '        ended = EngineKernel_Project(years, supplied, rates)'
TIMED = f"""        Dim trialIndex As Long
        Dim tickStart As Double
        Dim elapsedTicks As Double
        Dim clockFile As Integer
        Dim repetitions As Long
        repetitions = {BATCH}
        Do
            tickStart = Timer
            For trialIndex = 1 To repetitions
                ended = EngineKernel_Project(years, supplied, rates)
                If ended <> 0 Then Refuse "Failed timed projection."
            Next trialIndex
            elapsedTicks = Timer - tickStart
            If elapsedTicks < 0 Then elapsedTicks = elapsedTicks + 86400#
            If elapsedTicks >= 0.25 Then Exit Do
            If repetitions >= 2048 Then Refuse "Insufficient elapsed time."
            repetitions = repetitions * 2
        Loop
        clockFile = FreeFile
        Open folderName & "/times.txt" For Append As #clockFile
        Print #clockFile, CStr(h) & " " & CStr(repetitions) & " " & CStr(CLng(elapsedTicks * 256#))
        Close #clockFile"""


def overlay(original: dict[str, str], kind: str) -> dict[str, str]:
    """Apply precisely one reviewed change to one module, never both at once."""
    result = original.copy()
    if kind == 'plain':
        return result
    module, before, after = {'mutant': ('EngineLegal', '    Dim cent As Double', '    Dim cent As Long'),
                             'timed': ('ParityFunding', CALL, TIMED)}[kind]
    if result[module].count(before) != 1 or after in result[module]:
        raise ValueError(f'Unexpected original {module} for {kind}.')
    result[module] = result[module].replace(before, after)
    return result


def sentinel() -> list[export.Probe]:
    """A valid cent index above 2^31 with no rounding ambiguity."""
    return [export.cent_probe('wide cent', 30_000_000., 2. ** -20, 0., 31_000_000.)]


def verify_overflow(path: Path) -> None:
    """Require a caught VBA overflow on the one legal operation, with no other outcome."""
    rows, repeats = fixture.read_ledger(path, PROBE_FIELDS)
    if repeats or rows != {(0, 0, 1, 1): 6.}:
        raise ValueError('The Long mutation must yield only VBA overflow 6.')


def timings(path: Path) -> list[tuple[int, float]]:
    """Seconds per complete projection, measured over batches outside data preparation and export."""
    rows = [line.split() for line in path.read_text('ascii').splitlines()]
    if len(rows) != 2 or any(len(row) != 3 or row[0] != str(i) or not 64 <= int(row[2]) <= 256 * 3600
                             or int(row[1]) not in {BATCH * 2 ** k for k in range(9)}
                             for i, row in enumerate(rows, 1)):
        raise ValueError('Invalid timing rows.')
    return [(int(row[1]), int(row[2]) / (256 * int(row[1]))) for row in rows]


def instrument(book: Path, kind: str) -> None:
    """Reopen the serialized package and require exact module equality including the rest of the project."""
    from pyopenvba import ExcelFile

    expected = facts.expected_sources()
    original = facts.packaged_sources(book)
    if any(original.get(k) != v for k, v in expected.items()):
        raise ValueError('Unexpected original package.')
    updated = overlay(original, kind)
    if kind != 'plain':
        with ExcelFile(book) as copy:
            for name, body in updated.items():
                if original[name] != body:
                    copy.set_module(name, f'Attribute VB_Name = "{name}"\r\n' + body.replace('\n', '\r\n'))
            copy.save()
    if facts.packaged_sources(book) != updated:
        raise ValueError('The saved package differs from the declared overlay.')


def cases() -> tuple[str, ...]:
    """Resolve precisely the twelve recorded state examples."""
    import python_baseline

    result = tuple(h.name for h in python_baseline.households() if h.kind == 'state')
    if len(set(result)) != 12 or len(result) != 12:
        raise ValueError('The recorded matrix changed.')
    return result


def path_fixture(folder: Path, name: str, plan: Any) -> tuple[int, int, int]:
    """Price the base and a deterministic supplied tape independently, including closing state."""
    base = opening.run_household(name, plan)
    n = len(base.opened)
    tape = tuple((.02, .04, .03, .05) if k % 2 else (.01, -.02, .08, .06) for k in range(n))
    runs = (base, opening.run_household(name, plan, returns=tape))
    opening.write_supplied(folder, base, (None, tape))
    expected = opening.annual_ledger(runs)
    for index, run in enumerate(runs, 1):
        for row in run.opened:
            for place, value in enumerate(row.close, 1):
                if place <= len(STATE_PLACES):
                    key = index, 0, row.calendar_year, len(ANNUAL_FIELDS) + place
                else:
                    key = index, place - len(STATE_PLACES), row.calendar_year, len(opening.PATH_FIELDS)
                if key in expected:
                    raise ValueError('Repeated closing value.')
                expected[key] = value
    if not n or not expected:
        raise ValueError('An empty run cannot measure projection time.')
    fixture.write_ledger(folder / 'expected.txt', expected)
    return 2 * n, len(expected), 0


def fixtures(root: Path, kind: str) -> dict[str, tuple[int, int, int]]:
    """Construct all inputs before opening Excel. Pin the probe counts independently."""
    if kind == 'timed':
        plans = opening.opening_households()
        return {name: path_fixture(root / name, name, plans[name]) for name in cases()}
    if kind == 'mutant':
        export.write_probes(root / 'overflow', sentinel())
        return {'overflow': (1, 1, 0)}
    if kind != 'plain':
        raise ValueError('Unknown control.')
    pins = {}
    for name, make, counts in (('host', export.k5a1_probes, (3220, 6564, 14)), ('wide', sentinel, (1, 3, 0)),
                               ('cents', export.cent_probes, (6499, 18019, 0)),
                               ('legal', export.set_probes, (4456, 555683, 0)),
                               ('walk', export.walk_probes, (8048, 29453, 2))):
        probes = make()
        if len(probes) != counts[0]:
            raise ValueError(f'{name} probe count changed.')
        export.write_probes(root / name, probes)
        pins[name] = counts
    return pins


def compare(folder: Path, kind: str, counts: tuple[int, int, int]) -> dict[str, Any]:
    """Fail on any missing, extra or changed answer, including the synthetic subnormal controls."""
    if facts.outcome_of(folder) != ('done', '', []) or facts.read_text(folder / 'started.txt') != 'started':
        raise ValueError(f'{folder.name}: {facts.outcome_of(folder)}')
    if facts.read_text(folder / 'answered.txt') != str(counts[0]):
        raise ValueError(f'{folder.name}: wrong answered count.')
    if kind == 'mutant':
        verify_overflow(folder / 'actual.txt')
        return {'caught_overflow': 6}
    timed = kind == 'timed'
    fields = opening.PATH_FIELDS if timed else PROBE_FIELDS
    report = parity.compare(folder / 'expected.txt', folder / ('actual_annual.txt' if timed else 'actual.txt'),
                            fields, subnormal_allowed=counts[2] > 0)
    if not report.exact or (report.compared, report.subnormal) != counts[1:]:
        raise ValueError(f'{folder.name}: {report.summary()} {report.first[:2]}')
    result: dict[str, Any] = dict(answered=counts[0], values=report.compared, subnormal=report.subnormal)
    if timed:
        start, supplied = timings(folder / 'times.txt')
        result.update(base_seconds=start[1], path_seconds=supplied[1], base_batch=start[0],
                      path_batch=supplied[0], years=counts[0] // 2)
    return result


def hashes(root: Path) -> dict[str, str]:
    """Bind all evidence under the one owned session."""
    return {p.relative_to(root).as_posix(): native.digest(p) for p in sorted(root.rglob('*')) if p.is_file()}


def run_group(out: Path, kind: str) -> dict[str, Any]:
    """Open once per package. Stop on the first failure and retain evidence before removing the session."""
    host = annual.FundingExcelHost()
    root = host.session(out)
    safe = True
    try:
        book = facts.package(root)
        instrument(book, kind)
        jobs = fixtures(root, kind)
        source = hashes(root)
        excel = native.Excel()
        results = {}
        safe = False
        opened = excel.call('open', book, native.digest(book))
        try:
            pid = excel.pid()
            if not pid:
                raise ValueError('No single Excel process.')
            for name, counts in jobs.items():
                folder = root / name
                excel.call('funding', book, str(folder))
                if excel.pid() != pid:
                    raise ValueError('Excel changed processes.')
                results[name] = compare(folder, kind, counts)
                print(kind, name, results[name], flush=True)
        finally:
            excel.call('close', book)
            safe = True
        after = hashes(root)
        if any(after.get(path) != value for path, value in source.items()):
            raise ValueError('Excel changed the workbook or fixture inputs.')
        return dict(build=native.excel_build(opened), results=results, files=after)
    finally:
        if safe:
            shutil.copytree(root, out / kind)
            host.discard(root)
        else:
            print(f'Excel did not confirm closure. Session preserved at {root}', file=sys.stderr)


def run(out: Path) -> None:
    """Run all three groups on a clean local commit. Never reopen after an error."""
    def clean() -> str:
        """Require the receipt to be reproducible from this working tree."""
        if subprocess.check_output(['git', 'status', '--porcelain'], cwd=annual.ROOT):
            raise ValueError('Commit the controls before running them.')
        return native.commit()

    before = clean()
    out.mkdir(parents=True, exist_ok=False)
    groups = {}
    for kind in ('plain', 'mutant', 'timed'):
        groups[kind] = run_group(out, kind)
    if len({g['build'] for g in groups.values()}) != 1 or before != clean():
        raise ValueError('Excel or the checkout changed.')
    receipt = dict(commit=before, system=native.macos_build(), driver=native.digest(Path(__file__)),
                   script=native.digest(native.SCRIPT), groups=groups)
    with (out / 'controls.json').open('x', encoding='utf-8') as file:
        json.dump(receipt, file, indent=2)
        file.write('\n')


if __name__ == '__main__':
    run(Path(sys.argv[1]).resolve())
