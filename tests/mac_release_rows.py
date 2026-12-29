"""Compare the audited Excel for Mac saves with Python, and write the public v1.8.0 Mac evidence.

A release needs thirteen rows: the first open of the shipped Example and the twelve state cases. Each row
names what was compared, how much of it, and two digests: one of the values Excel saved, one of the values
Python works out from the same entries. ``build_site.verify_mac_runs`` holds the counts.

Two things the rows do not show. The assumption record and the run time are Excel's own, so "contexts" shows
only that every stored copy equals the live record, not that Python reached the same record. Excel saves no
market tape, so its yearly returns and inflation are compared only through the balances and price indexes they
lead to.

    mac_release_rows.py case BUNDLE CASE
        Compare one audited case and print its row. The other cases may still be missing.
    mac_release_rows.py write BOOK BASE APPROVED TIMES BUNDLE EVIDENCE SPEC
        Check everything again, then write the two public files. BASE is the folder of
        ``mac_qualification.py``, APPROVED its approval file, BUNDLE the audited matrix and TIMES the
        times entered by hand, in seconds: {"texas-example": {"cold": 1, "warm": [1, 1, 1]}, "ca-single": {"warm": [1, 1]}}.
"""
from __future__ import annotations

import argparse
from collections.abc import Iterable, Mapping, Sequence
from functools import lru_cache
from hashlib import sha256
import json
from math import isfinite
from pathlib import Path
import re
from subprocess import check_output
from typing import Any

from openpyxl.utils.cell import get_column_letter

import base_population
import build_site as site
import candidate_layout
import mac_qualification
from market_transaction import LIVE, STAMP
from native_transactions import market_cells
from risk_engine.market_batch import MarketTapeReceipt
from risk_engine.market_layout import funding_paths as funding, trial
from risk_engine.plan_inputs import PlanInputs, load_plan_inputs
import six_state_release_matrix as matrix
from workbook_evidence import digest, read_json, write_json
from workbook_formulas import Cell, FormulaView

Comparison = tuple[int, str, str]
Address = tuple[str, str]
SCHEMA = 'MacReleaseEvidence/v1'
RELEASE = 'v1.8.0'
RECORDS = Path(__file__).resolve().parents[1] / 'docs' / 'development'
EVIDENCE, SPEC = (f'{RELEASE}-mac-release-{name}.json' for name in ('evidence', 'spec'))
EXAMPLE = 'texas-example'
BASE_FILES = frozenset({'open.json', 'initial.json', 'live-93.json', 'plan-93.json', 'live-95.json', 'plan-95.json',
                        'saved.xlsm', 'reopened.json', 'session.json', 'base.json'})
CASE_FILES = frozenset({'input.xlsm', 'first.xlsm', 'stale.xlsm', 'reopened.xlsm', 'before.txt', 'reopened.txt',
                        'native.json', 'financial-audit.txt', 'evidence.json'})
TIMED = (EXAMPLE, *matrix.CASES)
SLOW, REPEAT, WARM_RUNS = 30.0, 27.0, 3
SPEC_NOTE = ('The portable spec is the staged spec with the two local paths in each verify command replaced by '
             '$python and $verifier (tests/shared_state_verify.py). spec_sha256 is the staged file the receipts name.')
TAPE_NOTE = ('Excel saves no market tape, so its returns and inflation are shown only through the balances they lead to: '
             '"returns" compares each outcome\'s balance in future dollars year by year, and "inflation" its price index '
             'at the first shortfall and at the end. tapes are the Python tapes of the audit, which must be the ones '
             'priced here. The assumption record and the run time are Excel\'s own, so "contexts" shows only that every '
             'stored copy equals the live record.')
TIMES_NOTE = ('Seconds of the whole button press. The first cold and warm run of the twelve cases were measured by the '
              'capture script (tests/shared_state_mac.py). The times of the Texas Example and every further warm run '
              'were entered by hand.')
PRIVATE = re.compile(r'/users/|/home/|\\users\\|/volumes/|/var/folders/|\.local\b|@', re.IGNORECASE)


@lru_cache(maxsize=1024)
def text_token(value: str) -> str:
    """Stand in for a text by its digest: the assumption record is long and is saved 4,073 times."""
    return 'text:' + sha256(value.encode()).hexdigest()


def token(value: object) -> str:
    """Write one value exactly: a number by its bits, a text by its digest, an empty cell as a dash."""
    if value is None or value == '':
        return '-'
    if isinstance(value, bool) or not isinstance(value, (int, float, str)):
        raise ValueError(f'Unexpected result {value!r}.')
    return text_token(value) if isinstance(value, str) else float(value).hex()


def literal(where: Address, cell: Cell) -> str:
    """Write the value of a saved engine output. A formula, an error or a logical value is not one."""
    if cell.is_formula or cell.kind in ('e', 'b'):
        raise ValueError(f'{where[0]}!{where[1]} is not a saved engine output.')
    return token(cell.value)


def compare(kind: str, count: int, records: Iterable[tuple[str, str, str]]) -> Comparison:
    """Digest both sides of a comparison apart from each other. Stop at the first difference and on a wrong count."""
    excel, python = sha256(), sha256()
    seen = 0
    for where, ours, theirs in records:
        if ours != theirs:
            raise ValueError(f'{kind}: Excel and Python differ at {where}.')
        for side, text in ((excel, ours), (python, theirs)):
            side.update(f'{where}\t{text}\n'.encode())
        seen += 1
    if seen != count:
        raise ValueError(f'{kind}: compared {seen:,} instead of {count:,}.')
    return count, excel.hexdigest(), python.hexdigest()


def ledger_records(excel: Mapping[Address, str], view: Any) -> list[tuple[str, str, str]]:
    """Pair every position of the seven base ledgers, unused rows included."""
    return [(f'{sheet}!{column}{row}', excel[sheet, f'{column}{row}'], token(view.cells[sheet, row, column]))
            for sheet, columns in candidate_layout.headers().items()
            for row in range(candidate_layout.FIRST_ROW, candidate_layout.LAST_ROW + 1) for column, _ in columns]


def joined(rows: Mapping[str, tuple[list[str], list[str]]], names: Iterable[str],
           first: int = 1, last: int | None = None) -> list[tuple[str, str, str]]:
    """Make one record of each named row, from column ``first`` to ``last``."""
    return [(name, *(' '.join(side[first - 1:last]) for side in rows[name])) for name in names]


def market_records(book: FormulaView, plan: PlanInputs, tape: MarketTapeReceipt
                   ) -> dict[str, list[tuple[str, str, str]]]:
    """Pair every saved market position with a fresh Python run, then group the same cells by outcome and use.

    Only the run's clock and the workbook's own live assumption record come from Excel.
    """
    live, stamp = book.cell(*LIVE), book.cell(*STAMP)
    if not live.is_formula or not isinstance(live.value, str) or not live.value or type(stamp.value) is not float:
        raise ValueError('The save has no live market record or run time.')
    wanted = market_cells(plan, live.value, stamp.value, tape=tape)
    rows: dict[str, tuple[list[str], list[str]]] = {}
    positions = []
    for sheet, first, last, left, right in ((trial.SHEET, trial.FIRST, trial.LAST, 1, trial.SIGNATURE_COLUMN),
                                            (funding.DATA_SHEET, funding.FIRST_ROW, funding.LAST_ROW, 1,
                                             funding.SIGNATURE_COLUMN), ('Risk_Data', 6, 11, 26, 26)):
        for row in range(first, last + 1):
            ours, theirs = rows.setdefault(f'{sheet}!{row}', ([], []))
            for column in range(left, right + 1):
                where = sheet, f'{get_column_letter(column)}{row}'
                ours.append(literal(where, book.cell(*where)))
                theirs.append(token(wanted.pop(where, None)))
                positions.append((f'{sheet}!{where[1]}', ours[-1], theirs[-1]))
    ranks = [(f'Risk_Data!Z{row}', literal(('Risk_Data', f'Z{row}'), book.cell('Risk_Data', f'Z{row}')),
              token(wanted.pop(('Risk_Data', f'Z{row}'), None))) for row in (12, 13, 14)]
    if wanted:
        raise ValueError(f'Python has a market value outside the saved ranges: {next(iter(wanted))}.')
    outcomes = [f'{trial.SHEET}!{row}' for row in range(trial.FIRST, trial.LAST + 1)]
    histories = [f'{funding.DATA_SHEET}!{row}' for row in range(funding.FIRST_ROW, funding.LAST_ROW + 1)]
    signed = [(name, column) for name in outcomes for column in (2, trial.SIGNATURE_COLUMN)]
    signed += [(name, column) for name in histories for column in (2, funding.SIGNATURE_COLUMN)]
    nominal = trial.ANNUAL_FIRST + trial.ANNUAL_CAPACITY
    index = (trial.FIELDS.index('Price index at first shortfall') + 2, trial.FIELDS.index('Ending price index') + 2)
    fixed, flexible = joined(rows, outcomes[:1000]), joined(rows, outcomes[1000:2000])
    return dict(
        pairs=[(f'{a[0]} {b[0]}', f'{a[1]} {b[1]}', f'{a[2]} {b[2]}') for a, b in zip(fixed, flexible, strict=True)],
        stresses=joined(rows, outcomes[2000:]), outcomes=joined(rows, outcomes), histories=joined(rows, histories),
        positions=positions, rank_ids=ranks,
        contexts=[(f'{name}:{column}', *(side[column - 1] for side in rows[name])) for name, column in signed]
        + [('Risk_Data!8', *(side[0] for side in rows['Risk_Data!8']))],
        returns=joined(rows, outcomes, nominal, nominal + trial.ANNUAL_CAPACITY - 1),
        inflation=[(name, *(' '.join(side[column - 1] for column in index) for side in rows[name]))
                   for name in outcomes])


def case_comparisons(saved: Path, tapes: Mapping[str, str]) -> dict[str, Comparison]:
    """Compare one reopened save with Python: the base plan, its years and the whole market batch."""
    plan = load_plan_inputs(saved)
    view, path = base_population.price(plan)
    tape = MarketTapeReceipt()
    with FormulaView(saved) as book:
        cells = {(sheet, f'{column}{row}'): literal((sheet, f'{column}{row}'), book.cell(sheet, f'{column}{row}'))
                 for sheet, row, column in view.cells}
        records = market_records(book, plan, tape)
    if tape.fingerprints(matrix.OUTCOMES) != dict(tapes):
        raise ValueError('This run and the audit priced different market tapes.')
    base = ledger_records(cells, view)
    years = [f'Projection!{candidate_layout.FIRST_ROW + step}' for step in range(1, len(path.years) + 1)]
    named = {where: (ours, theirs) for where, ours, theirs in base}
    dates = [(row, *(' '.join(named[row.replace('!', f'!{column}')][side] for column in 'BC') for side in (0, 1)))
             for row in years]
    records.update(base=base, years=dates)
    return {kind: compare(kind, count, records[kind]) for kind, count in site.mac_counts(matrix.CASES[0]).items()}


def base_comparisons(book: Path, folder: Path) -> dict[str, Comparison]:
    """Compare the values Excel held when it first opened the shipped workbook, before any calculation."""
    view, _ = base_population.price(load_plan_inputs(book))
    _, *blocks = json.loads((folder / 'initial.json').read_bytes())
    cells = {(sheet, f'{column}{row}'): token(value)
             for (sheet, columns), block in zip(candidate_layout.headers().items(), blocks, strict=True)
             for row, values in zip(range(candidate_layout.FIRST_ROW, candidate_layout.LAST_ROW + 1), block, strict=True)
             for (column, _), value in zip(columns, values, strict=True)}
    grid = json.loads((folder / 'open.json').read_bytes())[3]
    blanks = [(f'Conversion Detail!{get_column_letter(column)}{row}', token(value), token(None))
              for row, values in enumerate(grid, 5) for column, value in enumerate(values, 1)]
    counts = site.mac_counts('shipped-base')
    return dict(base=compare('base', counts['base'], ledger_records(cells, view)),
                comparison_blanks=compare('comparison_blanks', counts['comparison_blanks'], blanks))


def file_digests(folder: Path, names: frozenset[str]) -> dict[str, str]:
    """Hash each file of one session. A log of a failed earlier audit may stand beside them."""
    return {name: digest(folder / name) for name in sorted(names)}


def case_record(bundle: Path, name: str) -> dict[str, Any]:
    """Read one audited case, check that its files are the audited ones, and compare its save with Python."""
    folder = bundle / name
    files = file_digests(folder, CASE_FILES)
    audit, native = read_json(folder / 'evidence.json'), read_json(folder / 'native.json')
    if (audit['case'] != name or audit['candidate_sha256'] != digest(bundle / 'candidate.xlsm')
            or audit['spec_sha256'] != digest(bundle / 'spec.json')
            or audit['artifact_sha256'] != {key: value for key, value in files.items() if key != 'evidence.json'}):
        raise ValueError(f'{name}: these are not the files the audit read.')
    tapes = {key: audit['independent'][key] for key in matrix.SHARED_MARKET_TAPES}
    return dict(case=name, session_sha256=files['evidence.json'], excel_build=audit['excel_build'], files=files,
                ranked_ids=audit['ranked_ids'], tapes=tapes, summary=native['summary_observation'],
                times=dict(cold=native['first_seconds'], warm=[native['seconds']]),
                comparisons={kind: list(item) for kind, item in
                             case_comparisons(folder / 'reopened.xlsm', tapes).items()})


def portable_spec(spec: Mapping[str, Any]) -> dict[str, Any]:
    """Replace the two local paths of each verify command, which name this Mac's folders."""
    cases = {name: dict(case, verify=['$python', case['verify'][1], '$verifier', *case['verify'][3:]])
             for name, case in spec['cases'].items()}
    return dict(spec, cases=cases)


def longest_runs(times: Mapping[str, Mapping[str, Any]]) -> dict[str, float]:
    """Give the longest measured run of each case, cold or warm, the Example first."""
    return {name: max(times[name]['cold'], *times[name]['warm']) for name in TIMED}


def over_limit(times: Mapping[str, Mapping[str, Any]]) -> list[str]:
    """Name every case with a run over the 30 second limit."""
    return [name for name, seconds in longest_runs(times).items() if seconds > SLOW]


def with_repeats(times: dict[str, dict[str, Any]], repeats: Mapping[str, Any]) -> dict[str, dict[str, Any]]:
    """Add the Texas Example and the repeated warm runs, both entered by hand, to the two times of every case."""
    if EXAMPLE not in repeats or repeats.keys() - {EXAMPLE, *times}:
        raise ValueError(f'The times file must name {EXAMPLE} and otherwise only cases of the matrix.')
    result = {EXAMPLE: dict(repeats[EXAMPLE]), **times}
    for name in repeats.keys() - {EXAMPLE}:
        if repeats[name].keys() != {'warm'}:
            raise ValueError(f'{name}: give only warm repeats. The capture measured its cold run.')
        result[name] = dict(times[name], warm=[*times[name]['warm'], *repeats[name]['warm']])
    return result


def write(book: Path, base: Path, approved: Path, times: Path, bundle: Path, evidence: Path, spec: Path) -> str:
    """Check the thirteen sessions again, write both public files and return the digest of the rows."""
    source, info = read_json(approved), read_json(base / 'session.json')
    report = mac_qualification.verify(book, base, source, info['excel_build'])
    if read_json(base / 'base.json') != report:
        raise ValueError('The recorded base receipt differs from its observations.')
    staged, _ = matrix.checked_matrix(bundle)
    stamp, files = source['stamp'], file_digests(base, BASE_FILES)
    first = dict(case='shipped-base', session_sha256=files['session.json'], excel_build=report['excel_build'],
                 files=files, comparisons={kind: list(item) for kind, item in base_comparisons(book, base).items()},
                 plan_seconds=report['elapsed_seconds'])
    cases = [first, *(case_record(bundle, name) for name in matrix.CASES)]
    measured = with_repeats({case['case']: case.pop('times') for case in cases[1:]}, read_json(times))
    host = json.dumps(stamp['host_key'], sort_keys=True, separators=(',', ':')).encode()
    record = dict(
        schema=SCHEMA, release=RELEASE, candidate_sha256=source['sha256'], build_commit=stamp['commit'],
        build_tree=stamp['tree'], host=stamp['host_key'], host_sha256=sha256(host).hexdigest(),
        chip=check_output(['/usr/sbin/sysctl', '-n', 'machdep.cpu.brand_string'], text=True).strip(),
        excel_build=report['excel_build'], reconciled_runs=len(cases), total_runs=len(site.MAC_CASES), cases=cases,
        tape_note=TAPE_NOTE, times_note=TIMES_NOTE, times=measured,
        over_30_seconds=over_limit(measured),
        spec_sha256=digest(bundle / 'spec.json'), portable_spec=SPEC, portable_spec_note=SPEC_NOTE)
    public = portable_spec(staged)
    check_evidence(record, public, source['sha256'])
    write_json(evidence, record)
    write_json(spec, public)
    return site.mac_run_digest(rows(record))


def rows(evidence: Mapping[str, Any]) -> list[site.MacRun]:
    """Turn the public record into the rows ``release_workbook.validate_release`` reads."""
    identity = site.MacIdentity(evidence['build_commit'], evidence['build_tree'], evidence['candidate_sha256'],
                                evidence['host_sha256'])
    return [site.MacRun(case['case'], identity, case['session_sha256'], True,
                        {kind: tuple(item) for kind, item in case['comparisons'].items()}) for case in evidence['cases']]


def refuse_private(name: str, text: str) -> None:
    """Refuse a home folder or an email address in a public record."""
    if found := PRIVATE.search(text):
        raise ValueError(f'{name} holds a private path or address: {found.group()!r}.')


def _check_case(name: str, case: Mapping[str, Any], excel_build: str) -> None:
    """Hold one row to its exact counts, equal digests, one Excel build and its own set of files."""
    shipped = name == 'shipped-base'
    counts, files = site.mac_counts(name), case['files']
    if case['case'] != name or case['excel_build'] != excel_build:
        raise ValueError(f'Expected the case {name} on Excel {excel_build}.')
    if {kind: item[0] for kind, item in case['comparisons'].items()} != counts:
        raise ValueError(f'{name}: wrong or missing comparison counts.')
    if any(len(item) != 3 or item[1] != item[2] or not re.fullmatch('[0-9a-f]{64}', str(item[1]))
           for item in case['comparisons'].values()):
        raise ValueError(f'{name}: the Excel and Python digests differ.')
    if (files.keys() != (BASE_FILES if shipped else CASE_FILES)
            or any(not re.fullmatch('[0-9a-f]{64}', str(value)) for value in files.values())
            or case['session_sha256'] != files['session.json' if shipped else 'evidence.json']):
        raise ValueError(f'{name}: the hashes of its files are incomplete.')


def _check_times(evidence: Mapping[str, Any]) -> None:
    """Require both times of every case, the repeats of the slow ones, and every case over 30 seconds by name."""
    times = evidence['times']
    if times.keys() != set(TIMED):
        raise ValueError('Give the times of the Texas Example and of all twelve cases.')
    for name, item in times.items():
        if item.keys() != {'cold', 'warm'} or not item['warm'] or any(
                type(value) not in (int, float) or not isfinite(value) or value <= 0
                for value in (item['cold'], *item['warm'])):
            raise ValueError(f'{name}: give one cold run and at least one warm run in seconds.')
    longest = longest_runs(times)
    top = max(longest[name] for name in matrix.CASES)
    for name, seconds in longest.items():
        if (name == EXAMPLE or seconds == top or seconds > REPEAT) and len(times[name]['warm']) < WARM_RUNS:
            raise ValueError(f'{name}: needs {WARM_RUNS} warm runs. It is the Example, the slowest case or over '
                             f'{REPEAT:.0f} seconds.')
    slow = over_limit(times)
    if evidence['over_30_seconds'] != slow:
        raise ValueError(f'Name every case over {SLOW:.0f} seconds: {", ".join(slow) or "none"}.')


def check_evidence(evidence: Mapping[str, Any], spec: Mapping[str, Any], workbook: str) -> None:
    """Hold the two public records to the release workbook, the thirteen sessions, their times and privacy."""
    if (evidence['schema'], evidence['release']) != (SCHEMA, RELEASE):
        raise ValueError('Unexpected evidence format or release.')
    if (evidence.get('tape_note'), evidence.get('times_note')) != (TAPE_NOTE, TIMES_NOTE):
        raise ValueError('Say in the evidence what the comparisons and the times do not show.')
    if evidence['candidate_sha256'] != workbook or spec['candidate_sha256'] != workbook:
        raise ValueError('The Mac evidence names another workbook.')
    cases: Sequence[Mapping[str, Any]] = evidence['cases']
    if ([case['case'] for case in cases] != list(site.MAC_CASES)
            or not evidence['reconciled_runs'] == evidence['total_runs'] == len(site.MAC_CASES)):
        raise ValueError('The Mac evidence needs the thirteen cases once each, in order.')
    if not isinstance(evidence['excel_build'], str) or not evidence['excel_build']:
        raise ValueError('Name the Excel build.')
    for name, case in zip(site.MAC_CASES, cases, strict=True):
        _check_case(name, case, evidence['excel_build'])
    if len({case['session_sha256'] for case in cases}) != len(cases):
        raise ValueError('Two cases name the same Excel session.')
    for filing in matrix.FILINGS:
        tapes = {json.dumps(case['tapes'], sort_keys=True) for case in cases[1:]
                 if matrix.case_route(case['case'])[1] == filing}
        if len(tapes) != 1:
            raise ValueError(f'The {filing} cases used different market tapes.')
    _check_times(evidence)
    staged_hash = evidence.get('spec_sha256')
    if (evidence.get('portable_spec') != SPEC or evidence.get('portable_spec_note') != SPEC_NOTE
            or not isinstance(staged_hash, str) or not re.fullmatch('[0-9a-f]{64}', staged_hash)):
        raise ValueError('Identify the portable case file and retain the digest of the staged spec.')
    for name, record in ((EVIDENCE, evidence), (SPEC, spec)):
        refuse_private(name, json.dumps(record))
    matrix.validate_spec(dict(spec))
    for name, case in spec['cases'].items():
        expected = ['$python', '-u', '$verifier', '{input}', '{saved}', *matrix.case_route(name)]
        if case['verify'] != expected:
            raise ValueError(f'{name}: expected the portable verifier for this state and filing.')


def main() -> None:
    """Print one row, or write the public records of all thirteen."""
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = parser.add_subparsers(dest='command', required=True)
    one = sub.add_parser('case', help='Compare one audited case')
    one.add_argument('bundle', type=Path)
    one.add_argument('case', choices=matrix.CASES)
    full = sub.add_parser('write', help='Write the public evidence and the portable spec')
    for name in ('book', 'base', 'approved', 'times', 'bundle', 'evidence', 'spec'):
        full.add_argument(name, type=Path)
    args = parser.parse_args()
    if args.command == 'case':
        print(json.dumps(case_record(args.bundle, args.case), indent=2))
        return
    print(f'Rows SHA-256 {write(args.book, args.base, args.approved, args.times, args.bundle, args.evidence, args.spec)}')


if __name__ == '__main__':
    main()
