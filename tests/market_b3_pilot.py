"""K9 B3 preflight only. This pilot does not qualify a release, run Mac, or change a workbook.

Use PYTHONPATH=tools:tests python -m market_b3_pilot /external/pilot --verify-only
for the complete 13-plan comparison. The default also reads existing evidence only.
Collection is a separate operation. Only --collect starts a host, with --case and
--leg to select a plan and leg, and --resume to retry a failed attempt.
Use --write-p1 FILE --p1-commit SHA on the approved first revision. On the later
checkout use --against-p1 FILE --p1-sha256 HASH --p1-commit SHA --p6-commit SHA.
Supply full approved commit IDs separately from the external P1 record.
Neither path awards Mac, release, cutover or workflow acceptance.
"""
from __future__ import annotations

import argparse
from collections.abc import Mapping
from dataclasses import fields, is_dataclass, replace
import fcntl
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import subprocess
import sys
from sys import float_info
from tempfile import TemporaryDirectory
import time
from typing import Any, Sequence

import engine_fixture as fixture
import engine_parity as parity
import market_batch_probes as batch
import market_full as full
import market_matrix as matrix
import market_matrix_receipts as receipts
import market_thousand as runs
from risk_engine.market_layout import trial
from risk_engine.market_layout import funding_paths as funding
import python_baseline as baseline
import python_baseline_model
import saved_ledger
from risk_engine.plan_inputs import PlanInputs
from test_market_rows import KEY, STAMP, SHAPES

CASES = ('texas-example', *(f'{s}-{p}' for s in ('ca', 'fl', 'tx', 'ks', 'or', 'mo') for p in ('single', 'joint')))
LEGS = ('original', 'observed')
STORED = (*range(1, 2014), *range(2101, 2114), *range(2201, 2208))
ISSUED = (*(c for i in range(1, 1001) for c in (i, 1000 + i)), *STORED[2000:])
DESTINATIONS = '89452aaab059fd3d00f1878c074aab648cc37ae02e4cfa7ce42f37da6db37e8f'
FINANCIAL = 'c8d15a4e3b4c6862459a97be2686f37d4f0e7535b9aee1d2f76806b859d4d039'
# Independent release-oracle population, before any comparison against VBA.
# Numbers include all three new rank IDs. The remaining pins are fixed ranks, reusable legs and years.
PINS = {
    'texas-example': (281604, (675, 171, 299), 517, 60),
    'ca-single': (281623, (183, 775, 150), 519, 60),
    'ca-joint': (281509, (39, 7, 517), 510, 60),
    'fl-single': (281509, (720, 921, 260), 513, 60),
    'fl-joint': (281509, (382, 413, 461), 504, 60),
    'tx-single': (281509, (720, 921, 260), 513, 60),
    'tx-joint': (281509, (382, 413, 461), 504, 60),
    'ks-single': (47610, (587, 872, 448), 379, 4),
    'ks-joint': (47553, (919, 445, 567), 369, 4),
    'or-single': (188220, (646, 715, 909), 394, 36),
    'or-joint': (182919, (449, 664, 636), 630, 36),
    'mo-single': (281528, (675, 895, 299), 518, 60),
    'mo-joint': (281509, (318, 907, 517), 509, 60),
}
Record = dict[str, Any]
TapeRows = dict[int, list[tuple[float, ...]]]


def schema() -> None:
    """Keep context and destination versioning separate from the ordered financial fields."""
    fields = ('trial code', *trial.FIELDS[1:], *(f'{b} {k}' for b in ('real', 'nominal') for k in range(126)),
              'funding code', 'funding valid',
              *(f'{k} {name} {unit}' for k in range(126) for name, _, unit in funding.FIELDS),
              'status', 'stamp', 'detail', 'pairs', 'seed', 'low rank code', 'median rank code', 'high rank code')
    if sha256(('\n'.join(fields) + '\n').encode()).hexdigest() != FINANCIAL:
        raise ValueError('Changed pilot financial fields.')
    declaration = f'Private Const FULL_FIELDS_DIGEST As String = "{DESTINATIONS}"'
    if (full.sources()['ParityMarket'].splitlines().count(declaration) != 1
            or full.fields_digest(full.FULL_FIELDS) != DESTINATIONS or STAMP != 46123.625
            or KEY != 'native-risk-v6|Example|CaseSensitive|'
            or (full.ORIGINAL_SIZE, full.SIZE) != (595820, 595823)
            or SHAPES != ((2033, 285), (2033, 1), (2, 1), (6, 1), (3, 4791), (3, 1))):
        raise ValueError('Changed pilot destinations, stamp or context.')


def require_checkout() -> None:
    """Refuse a mixed checkout even if this process imported another pricing tree first."""
    root = Path(__file__).resolve().parents[1]
    if (root != runs.ROOT or root != matrix.ROOT or root != baseline.ROOT
            or baseline.RELEASE_PATH.resolve() != root / 'workbook/portfolioworkbench-model.xlsm'
            or baseline.GOLDEN.resolve() != root / 'tests/golden/python_v170'):
        raise ValueError('Wrong pilot checkout.')
    paths = {path.stem: path for folder in ('tools', 'tests') for path in (root / folder).glob('*.py')}
    for name, module in tuple(sys.modules.items()):
        if name == 'risk_engine':
            expected = root / 'tools/risk_engine/__init__.py'
        elif name.startswith('risk_engine.'):
            expected = (root / 'tools').joinpath(*name.split('.')).with_suffix('.py')
        elif name in paths:
            expected = paths[name]
        else:
            continue
        filename = getattr(module, '__file__', None)
        if not filename or Path(filename).resolve() != expected:
            raise ValueError(f'Wrong pilot checkout for {name}.')


def same_input(actual: Any, expected: Any) -> bool:
    """Compare literal types and signed zeros throughout an immutable household."""
    if type(actual) is not type(expected):
        return False
    if isinstance(expected, float):
        return actual.hex() == expected.hex()
    if is_dataclass(expected):
        return all(same_input(getattr(actual, f.name), getattr(expected, f.name)) for f in fields(expected))
    if isinstance(expected, Mapping):
        return ({(type(k), k) for k in actual} == {(type(k), k) for k in expected}
                and all(same_input(actual[k], value) for k, value in expected.items()))
    if isinstance(expected, tuple):
        return len(actual) == len(expected) and all(same_input(a, b) for a, b in zip(actual, expected, strict=True))
    return actual == expected


def plan_for(name: str) -> PlanInputs:
    """Only the requested number of pairs changes. Keep the household's original entered assumptions."""
    if name not in CASES:
        raise ValueError(f'Unknown pilot plan {name!r}.')
    require_checkout()
    source = python_baseline_model.entered(saved_ledger.entries(baseline.read(name)))
    return replace(source, risk=replace(source.risk, pairs=1000))


def modules(leg: str) -> dict[str, str]:
    """Keep the untouched harness distinct from the normal-mode observation probe."""
    if leg not in LEGS:
        raise ValueError('Unknown pilot leg.')
    return full.sources() if leg == 'original' else matrix.instrument('normal')


def identity(name: str, leg: str) -> Record:
    """Recompute the exact committed source, host platform, fixtures and installed VBA content."""
    require_checkout()
    schema()
    return dict(schema='B3-pilot-2', source=runs.identity(), case=name, leg=leg, financial=FINANCIAL,
                destinations=DESTINATIONS, stamp=STAMP, context=KEY,
                workbook=sha256(baseline.published_workbook().read_bytes()).hexdigest(),
                installed={key: sha256(text.encode()).hexdigest() for key, text in modules(leg).items()})


class Tape(batch.bootstrap.MarketTapeReceipt):
    """Keep signed values for exact comparison beside the release's normalized fingerprints."""

    def __init__(self) -> None:
        super().__init__()
        self.rows: TapeRows = {}

    def record(self, index: int, code: int, price_tape: Sequence[tuple[int, float]],
               market: Sequence[tuple[float, ...]]) -> None:
        """Require the capture position, exact code and all priced years before recording a path."""
        if not 0 <= index < len(STORED) or STORED[index] != code or code in self.rows:
            raise ValueError(f'Invalid market capture {index}, code {code}.')
        super().record(index, code, price_tape, market)
        self.rows[code] = [(float(year), price, *rates) for (year, price), rates in zip(price_tape, market, strict=True)]


def check_tape(file: Path, codes: Sequence[int], rows: TapeRows) -> int:
    """Stream in physical execution order. Canonical transport distinguishes both signs of zero."""
    count = 0
    with file.open('r', encoding='ascii') as lines:
        for step, code in enumerate(codes, 1):
            for k, row in enumerate(rows[code], 1):
                if len(row) != 6:
                    raise ValueError('Missing tape field.')
                for j, v in enumerate(row, 1):
                    key = step, code, k, j
                    if lines.readline() != fixture.ledger_line(key, v):
                        raise ValueError(f'Wrong tape value or order at {key}.')
                    count += 1
        if lines.read(1):
            raise ValueError('Extra tape value.')
    return count


def value_digest(numbers: dict[fixture.Key, float], labels: dict[fixture.Key, str], context: str) -> str:
    """Hash signed typed positions in destination order, omitting only independently verified keys."""
    excluded = {(b, row, 0, c) for b, size, end in ((1, 2033, 285), (5, 3, 4791))
                for row in range(1, size + 1) for c in (1, end)}
    excluded.add((7, 1, 0, 1))
    if (not context or labels.keys() != excluded | {(3, 1, 0, 1), (4, 1, 0, 1)}
            or any(labels[k] != context for k in excluded) or labels.keys() & numbers.keys()):
        raise ValueError('Changed or omitted pilot context or metadata.')
    digest = sha256((FINANCIAL + '\n').encode('ascii'))
    values = numbers | labels
    for block, (rows, width) in enumerate(SHAPES, 1):
        for row in range(1, rows + 1):
            for col in range(1, width + 1):
                key = block, row, 0, col
                if key not in excluded:
                    digest.update((fixture.encode_cell(values.pop(key, None)) + '\n').encode('ascii'))
    if values.keys() != excluded:
        raise ValueError('Unexpected financial position.')
    return digest.hexdigest()


def tape_digest(codes: Sequence[int], rows: TapeRows) -> str:
    """Pin the expected six signed scalars per issued year, including fresh ranked replays."""
    digest = sha256()
    for step, code in enumerate(codes, 1):
        for year, row in enumerate(rows[code], 1):
            for field, value in enumerate(row, 1):
                digest.update(fixture.ledger_line((step, code, year, field), value).encode('ascii'))
    return digest.hexdigest()


def launch(path: Path, leg: str, limit: float) -> float:
    """Each leg gets its own profile, started marker, end marker and timeout."""
    if leg == 'original':
        return runs.invoke(path, limit)
    with TemporaryDirectory(prefix='pilot-b3-') as scratch:
        profile = Path(scratch).resolve() / 'profile'
        setup = parity.create_profile(profile)
        if setup.status != 'done' or setup.detail:
            raise runs.HostStopped(setup)
        parity.install_profile(profile, modules(leg))
        done = parity.run_macro(profile, runs.ENTRY, {parity.FOLDER_VARIABLE: str(path)},
                                started=path / 'started.txt', done=path / 'done.txt', limit=limit)
        if done.status != 'done' or done.detail:
            raise runs.HostStopped(done)
        return done.seconds


def check_calendar(plan: PlanInputs, code: int, rows: Sequence[tuple[float, ...]]) -> None:
    """Check that the observer will be held to every year and a usable calendar price."""
    first = plan.values[8]
    last = max(plan.values[53], {2203: 100, 2204: 105, 2205: 105}.get(code, 0))
    if not 0 <= first < last <= 125 or len(rows) != last - first:
        raise ValueError(f'Wrong horizon for code {code}.')
    for step, row in enumerate(rows, 1):
        if row[0] != plan.values[130] + step or not float_info.min <= row[1] <= float_info.max:
            raise ValueError(f'Invalid calendar for code {code} at step {step}.')


def rank_ids(numbers: dict[fixture.Key, float]) -> list[int]:
    """Match the three stored M14 selections to their fixed trial and corresponding audit."""
    ranks = []
    for i in (1, 2, 3):
        raw = numbers.get((4, 3 + i, 0, 1))
        if (type(raw) is not float or not raw.is_integer() or not 1 <= raw <= 1000
                or not same_input(numbers.get((6, i, 0, 1)), raw)
                or not same_input(numbers.get((2, int(raw), 0, 1)), raw)):
            raise ValueError(f'Invalid or mismatched rank ID at Risk_Data!Z{i+11}.')
        ranks.append(int(raw))
    return ranks


def compare(path: Path, name: str, leg: str, plan: PlanInputs) -> Record:
    """Rebuild every input, independently price all destinations, and check every observed execution."""
    with TemporaryDirectory(prefix='pilot-oracle-') as scratch:
        folder = Path(scratch)
        full.write_request(folder, full.opening.run_household(name, plan), mode='normal')
        inputs = runs.files(folder)
    files = runs.files(path)
    answers = matrix.PROBES if leg == 'observed' else ()
    if (set(files) != {*inputs, *runs.MARKERS, *runs.FULL_ANSWERS, *answers}
            or inputs.items() - files.items() or plan.risk.pairs != 1000):
        raise ValueError('Missing, changed or extra pilot files.')
    runs.marker_check(path, 1000)
    if full.read_answer(path, plan) != 595823:
        raise ValueError('Incomplete full output.')
    numbers, repeats = fixture.read_ledger(path / 'numbers.txt', full.COLUMNS)
    labels = (path / 'texts.txt').read_text('ascii').splitlines()
    texts = {(int(b), int(r), 0, int(c)): label for b, r, c, label in (line.split(' ', 3) for line in labels)}
    financial = value_digest(numbers, texts, KEY)
    if (repeats or len(labels) != 4075
            or numbers[3, 2, 0, 1] != STAMP or numbers[4, 2, 0, 1] != 1000
            or numbers[4, 3, 0, 1] != plan.risk.seed
            or any(numbers[2, i, 0, 1] != code or numbers[1, i, 0, 27] != int(STAMP)
                   for i, code in enumerate(STORED, 1))):
        raise ValueError('Incomplete trial codes, context or timestamp.')
    ranks = rank_ids(numbers)
    # Zero cut years identify an eligible leg only on these strictly positive plans.
    if (not all(plan.risk.guardrail[1:]) or
            any(y.core_spending <= 0 or y.flexible_base <= 0 for y in batch.plan_facts(plan).years)):
        raise ValueError('Cannot infer reuse from zero cuts.')
    reused = sum(numbers[1, h, 0, 8] == 0 for h in range(1001, 2001))
    if (len(numbers), tuple(ranks), reused, plan.values[53] - plan.values[8]) != PINS[name]:
        raise ValueError('Changed pilot population, ranked IDs or reuse count.')
    tape = Tape()
    batch.captures(plan, KEY, STAMP, tape=tape)
    fingerprints = tape.fingerprints(2033)
    for code in STORED:
        check_calendar(plan, code, tape.rows[code])
    issued = (*ISSUED, *ranks)
    ordered = tape_digest(issued, tape.rows)
    if leg == 'observed':
        check_tape(path / 'matrix_tape.txt', issued, tape.rows)
        counts = list(map(int, (path / 'matrix_counts.txt').read_text('ascii').splitlines()))
        if counts != [1, 1003, 1036, 1040, 2036 - reused, reused]:
            raise ValueError(f'Wrong observed builds or reuse: {counts}.')
    if runs.files(path) != files:
        raise ValueError('Changed capture during comparison.')
    return dict(cells=595823, rank_ids=3, paths=2033, stresses=33, ranked=3, contexts=4073, ranks=ranks, reusable=reused,
                numbers=len(numbers), texts=len(labels), blanks=595823-len(numbers)-len(labels),
                negative_zeros=sum(v.hex() == (-0.).hex() for v in numbers.values()),
                tape_values=sum(6 * len(tape.rows[c]) for c in (*ISSUED, *ranks)), tapes=fingerprints,
                financial_values=financial, ordered_tape=ordered,
                outputs={key: files[key] for key in runs.FULL_ANSWERS}, inputs=inputs)


def check_attempt(record: Record, binding: Record, index: int) -> None:
    """Validate each receipt including interrupted attempts before treating its state as evidence."""
    shared = {'attempt', 'binding', 'host', 'status', 'limit_s'}
    fields = {'running': set(), 'failed': {'error', 'total_s'},
              'passed': {'counts', 'files', 'macro_s', 'total_s'}}
    status = record.get('status')
    if (not isinstance(status, str) or status not in fields or record.keys() != shared | fields[status]
            or type(record['attempt']) is not int or record['attempt'] != index or record['host'] != receipts.HOST):
        raise ValueError('Invalid pilot attempt or unqualified host.')
    receipts.same(record['binding'], binding, 'pilot attempt identity')
    limit = receipts.seconds(record['limit_s'])
    if status == 'running':
        return
    total = receipts.seconds(record['total_s'])
    if status == 'failed':
        if not isinstance(record['error'], str) or not record['error'].strip():
            raise ValueError('Missing failure cause.')
    elif receipts.seconds(record['macro_s']) > min(total, limit):
        raise ValueError('Invalid macro timing.')


def check_pair(name: str, original: Record, observed: Record) -> None:
    """Compare both legs even if a filtered command selected only one household."""
    for leg, result in zip(LEGS, (original, observed), strict=True):
        binding = result['binding']
        if (result['status'] != 'passed' or result['host'] != receipts.HOST
                or (binding['case'], binding['leg']) != (name, leg)):
            raise ValueError('Wrong pilot pair.')
    receipts.same(original['binding']['source'], observed['binding']['source'], 'pair source')
    receipts.same(original['counts'], observed['counts'], 'pair inputs, answers or tape')


def session(root: Path, name: str, leg: str, plan: PlanInputs, *, limit: float = 21600.,
            verify: bool = True, resume: bool = False) -> Record:
    """Serialize per plan and leg. Retry only from a fresh attempt and reprice on every reuse."""
    receipts.seconds(limit)
    if name not in CASES or leg not in LEGS or verify and resume:
        raise ValueError('Wrong pilot case, leg or timing.')
    if not same_input(plan, plan_for(name)):
        raise ValueError('Inputs belong to another plan.')
    path = root.resolve() / name / leg
    if path.parent.is_symlink() or path.is_symlink() or any(p.is_symlink() for p in path.rglob('*')):
        raise ValueError('Expected direct pilot paths.')
    if verify and not (path / '.lock').is_file():
        raise ValueError(f'Missing pilot session: {name} {leg}.')
    if not verify:
        fixture.fixture_folder(path)
    with (path / '.lock').open('rb' if verify else 'a') as lock:
        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        binding = identity(name, leg)
        host = receipts.HOST
        if not verify and parity.soffice_version() != host:
            raise ValueError('Unqualified LibreOffice build.')
        attempts = sorted(p for p in path.iterdir() if p.name != '.lock')
        if attempts and not (resume or verify):
            raise ValueError('Existing pilot. Use --resume or --verify-only.')
        for index, attempt in enumerate(attempts, 1):
            record = receipts.read(attempt / 'receipt.json')
            check_attempt(record, binding, index)
            if attempt.name != f'attempt-{index:04}':
                raise ValueError('Pilot attempt identity mismatch.')
            if record['status'] in ('running', 'failed'):
                continue
            data = attempt / 'capture'
            if (record['status'] != 'passed' or index != len(attempts)
                    or runs.files(data) != record['files']):
                raise ValueError('Invalid, duplicate or changed pilot result.')
            receipts.same(record['counts'], compare(data, name, leg, plan), 'retained result')
            if runs.files(data) != record['files'] or identity(name, leg) != binding:
                raise ValueError('Retained pilot changed.')
            return record
        if verify:
            raise ValueError('No completed pilot for this case and leg.')
        index = len(attempts) + 1
        attempt = path / f'attempt-{index:04}'
        attempt.mkdir()
        receipt = attempt / 'receipt.json'
        data = attempt / 'capture'
        record = dict(attempt=index, status='running', host=host, binding=binding, limit_s=limit)
        runs.save(receipt, record)
        start = time.monotonic()
        try:
            full.write_request(data, full.opening.run_household(name, plan), mode='normal')
            elapsed = receipts.seconds(launch(data, leg, limit))
            if elapsed > min(limit, time.monotonic() - start):
                raise ValueError('Pilot macro outside measured time or budget.')
            measured = compare(data, name, leg, plan)
            if binding != identity(name, leg) or parity.soffice_version() != host:
                raise ValueError('Changed source or host.')
            record.update(status='passed', macro_s=elapsed, counts=measured, files=runs.files(data))
        except BaseException as error:
            record.update(status='failed', error=f'{type(error).__name__}: {error}')
            raise
        finally:
            record['total_s'] = time.monotonic() - start
            runs.save(receipt, record)
        check_attempt(record, binding, index)
        return record


def aggregate(results: dict[tuple[str, str], Record]) -> Record:
    """Require 13 independent pairs of complete leg results from one build on one host."""
    if set(results) != {(name, leg) for name in CASES for leg in LEGS}:
        raise ValueError('Expected both pilot legs on all 13 cases.')
    for case in CASES:
        check_pair(case, results[case, 'original'], results[case, 'observed'])
    first = results[CASES[0], 'original']
    for (name, leg), result in results.items():
        binding = result['binding']
        counts = result['counts']
        if (result['status'] != 'passed' or binding['source'] != first['binding']['source'] or result['host'] != first['host']
                or (name, leg) != (binding['case'], binding['leg'])
                or counts != results[name, 'original']['counts']
                or counts['rank_ids'] != 3 or counts['numbers'] != PINS[name][0]
                or (counts['cells'], counts['paths'], counts['ranked'], counts['contexts'], counts['stresses'])
                != (595823, 2033, 3, 4073, 33)
                or counts['numbers'] + counts['texts'] + counts['blanks'] != 595823):
            raise ValueError(f'Incomplete or inconsistent pilot, {name} {leg}.')
    totals = {k: sum(results[name, 'original']['counts'][k] for name in CASES)
              for k in ('numbers', 'texts', 'blanks', 'tape_values', 'negative_zeros', 'reusable', 'rank_ids')}
    if totals != dict(numbers=3000111, texts=52975, blanks=4692613, tape_values=7576734, negative_zeros=0,
                      reusable=6379, rank_ids=39):
        raise ValueError(f'Incomplete B3 population: {totals}.')
    return dict(scope='B3 preflight only', **totals, source=first['binding']['source'], host=first['host'], sessions=26,
                outcomes=26429, histories=39, positions=7745660, stresses=429,
                macro_s=sum(r['macro_s'] for r in results.values()),
                earlier_attempts=sum(r['attempt'] - 1 for r in results.values()))


def phase_pin(results: dict[tuple[str, str], Record]) -> Record:
    """Select only paired, replayed financial evidence. The versioned manifest is checked on each checkout."""
    totals = aggregate(results)
    plans = {}
    for name in CASES:
        counts = results[name, 'original']['counts']
        plans[name] = dict(financial_values=counts['financial_values'], ordered_tape=counts['ordered_tape'],
                           inputs={k: v for k, v in counts['inputs'].items() if k != 'manifest.txt'})
    return dict(schema='B3-phase-1', source=totals['source'], host=totals['host'], fields=FINANCIAL,
                contract=dict(destinations=DESTINATIONS, context=KEY), positions=591750, rank_ids=3, stamp=STAMP, plans=plans)


def write_pin(path: Path, pin: Record) -> str:
    """Never replace a reviewed phase pin."""
    if fixture.in_repository(path):
        raise ValueError('Store the preflight pin outside the repository.')
    raw = (json.dumps(pin, sort_keys=True, indent=2, allow_nan=False) + '\n').encode('ascii')
    with path.open('xb') as stream:
        stream.write(raw)
    return sha256(raw).hexdigest()


def check_pin(path: Path, trusted: str, current: Record) -> None:
    """Require a supplied P1 hash and a different revision on the same comparison platform."""
    stamps: dict[Path, str] = {}
    if path.is_symlink() or fixture.in_repository(path):
        raise ValueError('Use the direct external P1 record.')
    prior = receipts.read(path, stamps)
    if stamps[path] != trusted:
        raise ValueError('P1 checksum mismatch.')
    contract = prior.get('contract')
    if (not isinstance(contract, dict) or set(contract) != {'destinations', 'context'}
            or any(not isinstance(v, str) or not v for v in contract.values())
            or not re.fullmatch('[a-f0-9]{64}', contract['destinations'])):
        raise ValueError('Invalid P1 destination contract.')
    old, new = prior.get('source'), current['source']
    for source in (old, new):
        if not isinstance(source, dict) or any(
                not isinstance(source.get(k), str) or not re.fullmatch('[a-f0-9]{40}', source[k])
                for k in ('commit', 'tree')):
            raise ValueError('Invalid phase commit or tree.')
    if old['commit'] == new['commit'] or old['tree'] == new['tree']:
        raise ValueError('Expected a distinct later checkout.')
    receipts.same(prior, current | dict(contract=prior['contract'],
                                       source=new | dict(commit=old['commit'], tree=old['tree'])),
                  'P1 to P6 household values, inputs or tapes')


def phase_git(*args: str) -> str:
    """Resolve literal Git objects in this worktree without user-supplied redirects."""
    env = {k: v for k, v in os.environ.items() if not k.startswith('GIT_')}
    return subprocess.check_output(['git', '--no-replace-objects', *args], cwd=runs.ROOT, env=env,
                                   stderr=subprocess.PIPE, text=True).strip()


def authorize(first: str, last: str | None, path: Path | None, digest: str | None, source: Record | None) -> None:
    """Bind both phase records to independently supplied revisions before and after replay."""
    if (last is None) != (path is None) or (last is None) != (digest is None):
        raise ValueError('Incomplete P6 approval.')
    try:
        trees = {}
        for commit in (first, last) if last is not None else (first,):
            if not re.fullmatch('[a-f0-9]{40}', commit) or phase_git('cat-file', '-t', commit) != 'commit':
                raise ValueError('Expected an approved commit object.')
            tree = phase_git('rev-parse', commit + '^{tree}')
            if not re.fullmatch('[a-f0-9]{40}', tree) or phase_git('cat-file', '-t', tree) != 'tree':
                raise ValueError('Missing approved tree.')
            trees[commit] = tree
        active = last or first
        if phase_git('status', '--porcelain', '--untracked-files=all') or phase_git('rev-parse', 'HEAD') != active:
            raise ValueError('Use the clean approved checkout.')
        if source is not None and (source.get('commit'), source.get('tree')) != (active, trees[active]):
            raise ValueError('Replayed source differs from approved checkout.')
        if last is not None and path is not None:
            if first == last or trees[first] == trees[last]:
                raise ValueError('Expected distinct phase commits and trees.')
            phase_git('merge-base', '--is-ancestor', first, last)
            if path.is_symlink() or fixture.in_repository(path):
                raise ValueError('Use the direct external P1 record.')
            hashes: dict[Path, str] = {}
            prior = receipts.read(path, hashes).get('source')
            if (hashes[path] != digest or not isinstance(prior, dict)
                    or (prior.get('commit'), prior.get('tree')) != (first, trees[first])):
                raise ValueError('P1 receipt differs from approved source or digest.')
    except subprocess.CalledProcessError as error:
        raise ValueError('Cannot prove phase objects and ancestry.') from error


def archive(path: Path) -> dict[str, str]:
    """Bind all selected attempts, including prior failed receipts, across the offline replay."""
    if path.parent.is_symlink() or path.is_symlink() or any(p.is_symlink() for p in path.rglob('*')):
        raise ValueError('Expected direct pilot paths.')
    return runs.files(path)


def main() -> None:
    """Collect a selected case or independently replay the complete stored pilot."""
    parser = argparse.ArgumentParser(description=__doc__, allow_abbrev=False)
    parser.add_argument('directory', type=Path)
    parser.add_argument('--case', choices=CASES)
    parser.add_argument('--leg', choices=LEGS)
    parser.add_argument('--limit', type=float, default=21600.)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument('--verify-only', action='store_true')
    mode.add_argument('--collect', action='store_true', help='Start a new live capture instead of replaying receipts.')
    parser.add_argument('--resume', action='store_true')
    pins = parser.add_mutually_exclusive_group()
    pins.add_argument('--write-p1', type=Path, action='append')
    pins.add_argument('--against-p1', type=Path, action='append')
    parser.add_argument('--p1-sha256', action='append')
    parser.add_argument('--p1-commit', action='append')
    parser.add_argument('--p6-commit', action='append')
    args = parser.parse_args()
    for name in ('write_p1', 'against_p1', 'p1_sha256', 'p1_commit', 'p6_commit'):
        values = getattr(args, name)
        if values:
            if len(values) != 1:
                parser.error('Supply each phase option once.')
            setattr(args, name, values[0])
    if ((args.write_p1 or args.against_p1) is None) != (args.p1_commit is None) or (
            (args.against_p1 is None) != (args.p6_commit is None)):
        parser.error('Supply one approved commit for each selected phase.')
    for commit in (args.p1_commit, args.p6_commit):
        if commit is not None and not re.fullmatch('[a-f0-9]{40}', commit):
            parser.error('Use full lowercase commit identifiers.')
    if args.resume and not args.collect:
        parser.error('--resume requires --collect.')
    verify = not args.collect
    if args.directory.is_symlink():
        parser.error('Use the direct pilot directory.')
    root = args.directory.resolve()
    if fixture.in_repository(root):
        parser.error('Keep the pilot in a dedicated external directory.')
    all_cases = not args.case and not args.leg
    if ((args.against_p1 is None) != (args.p1_sha256 is None)
            or args.p1_sha256 is not None and not re.fullmatch('[a-f0-9]{64}', args.p1_sha256)):
        parser.error('Supply both --against-p1 and --p1-sha256.')
    if args.write_p1 or args.against_p1:
        if not (all_cases and args.verify_only):
            parser.error('Phase pins require unfiltered --verify-only.')
        if (args.write_p1 or args.against_p1).resolve().is_relative_to(root):
            parser.error('Keep phase pins outside the capture directory.')
        if args.write_p1:
            if fixture.in_repository(args.write_p1):
                parser.error('Use an external path for the P1 record.')
            if args.write_p1.is_symlink() or args.write_p1.exists() or not args.write_p1.parent.is_dir():
                parser.error('Choose an unused P1 path in an existing directory.')
        authorize(args.p1_commit, args.p6_commit, args.against_p1, args.p1_sha256, None)
    selected = [(n, l) for n in CASES for l in LEGS if (not args.case or args.case == n)
                and (not args.leg or args.leg == l)]
    before = {(n, l): archive(root / n / l) for n, l in selected} if verify else {}
    results = {}
    for name in ([args.case] if args.case else CASES):
        plan = plan_for(name)
        for leg in ([args.leg] if args.leg else LEGS):
            print(f'B3 pilot {name} {leg}', flush=True)
            result = session(root, name, leg, plan, limit=args.limit, verify=verify, resume=args.resume)
            results[name, leg] = result
            print(json.dumps({k: v for k, v in result.items() if k not in ('binding', 'files')}), flush=True)
        if not args.leg:
            check_pair(name, results[name, 'original'], results[name, 'observed'])
    if any(archive(root / n / l) != files for (n, l), files in before.items()):
        raise ValueError('Changed pilot evidence during replay.')
    print('B3 preflight only. Cutover, workflow and native Mac acceptance remain pending.')
    if not all_cases:
        print('Partial selection. No full-stage comparison.')
    if all_cases:
        if (set(p.name for p in root.iterdir()) != set(CASES)
                or any(set(p.name for p in (root / name).iterdir()) != set(LEGS) for name in CASES)):
            raise ValueError('Extra or missing plan and leg directories.')
        total = aggregate(results)
        if args.write_p1:
            record = phase_pin(results)
            authorize(args.p1_commit, None, None, None, record['source'])
            total['p1_sha256'] = write_pin(args.write_p1, record)
        elif args.against_p1:
            check_pin(args.against_p1, args.p1_sha256, phase_pin(results))
            authorize(args.p1_commit, args.p6_commit, args.against_p1, args.p1_sha256, total['source'])
            total['compared_p1_sha256'] = args.p1_sha256
        print(json.dumps(total, sort_keys=True), flush=True)


if __name__ == '__main__':
    main()
