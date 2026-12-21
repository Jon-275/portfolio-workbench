"""One Texas Example at 1,000 pairs. Run from a clean checkout with PYTHONPATH=tools:tests.

python tests/market_thousand.py --full --out /outside/the/repository
Use --block 1 through --block 20 for independent record sessions or --all-blocks serially.
Use --resume to retry a stopped session in a fresh directory. --verify-only compares
a completed session again with Python and never creates a host or repairs an answer.
"""

from __future__ import annotations

import argparse
from collections import Counter
from dataclasses import dataclass, replace
import fcntl
from hashlib import sha256
import json
import math
from pathlib import Path
import platform
import subprocess
from tempfile import TemporaryDirectory
import time
from typing import Any

import engine_fixture as fixture
import engine_parity as parity
import engine_year_opening as opening
import market_full
import python_baseline as baseline
from market_order_probes import order
from parity_fields import RECORD_FIELDS, TRIAL_FIELDS, fields_digest
from risk_engine.plan_inputs import load_plan_inputs
from test_market_path_run import scenario_audit
from test_written_rows import AUDIT

ROOT = Path(__file__).resolve().parents[1]
ENTRY = 'Standard.ParityMarket.ParityMarket_Run'
HOUSEHOLD = 'texas-example'
RANKS = (675, 171, 299)
FULL_LIMIT = 10800
FULL_ANSWERS = ('numbers.txt', 'texts.txt')
MARKERS = ('started.txt', 'done.txt', 'answered.txt')


BLOCKS = 20
BLOCK_LIMIT = 600
RECORD_ANSWERS = ('trial.txt', 'path_audit.txt')
POPULATION = dict(pairs=1000, stresses=33, paths=2033, ranked=3, rows=2036, years=122185,
                  audit=4887400, trial=273007, blanks=303181, metadata=4072, negative_zeros=0)
TRIAL_COUNTS = (13668, 13668, 13668, 13821, 13668, 13802, 13668, 13706, 13668, 13668,
                13668, 13668, 13668, 13802, 13687, 13668, 13687, 13668, 13668, 12818)
CODES = tuple(code for _, code, _ in order(1000))


@dataclass(frozen=True)
class Request:
    start: int
    codes: tuple[int, ...]


def jobs(number: int) -> list[Request]:
    """Contiguous in execution order. Replay each ranked fixed path in its own fresh host."""
    if type(number) is not int or not 1 <= number <= BLOCKS:
        raise ValueError(f'Expected a block from 1 to {BLOCKS}.')
    first = (number - 1) * 102
    codes = CODES[first:first + 102]
    return [Request(first + 1, codes), *(Request(2 * c - 1, (c,)) for c in RANKS if c in codes)]


def length(code: int) -> int:
    """Independent end ages of the three longevity stresses on the recorded Texas calendar."""
    return {2203: 100, 2204: 105, 2205: 105}.get(code, 95) - 35


def block_counts(number: int) -> dict[str, int]:
    main, *ranked = jobs(number)
    rows = len(main.codes) + len(ranked)
    years = sum(length(code) for job in (main, *ranked) for code in job.codes)
    trial = TRIAL_COUNTS[number - 1]
    return dict(pairs=sum(c <= 1000 for c in main.codes), stresses=sum(c > 2000 for c in main.codes),
                paths=len(main.codes), ranked=len(ranked), rows=rows, years=years, audit=40 * years, trial=trial,
                blanks=283 * rows - trial, metadata=2 * rows, negative_zeros=0)


def write_record(folder: Path, plan: Any, job: Request) -> None:
    require_plan(plan)
    first = job.start - 1
    if first < 0 or not job.codes or job.codes != CODES[first:first + len(job.codes)]:
        raise ValueError('Invalid execution order for the record harness.')
    base = opening.run_household(HOUSEHOLD, plan)
    opening.write_supplied(folder, replace(base, name='record'), (None,))
    (folder / 'returns.txt').unlink()
    fixture.write_manifest(folder, fixture.Manifest('record', fields_digest(RECORD_FIELDS),
                                                    {'paths': len(job.codes), 'start': job.start}))
    (folder / 'codes.txt').write_text(''.join(f'{c}\n' for c in job.codes), encoding='ascii')


def check_record(folder: Path, plan: Any, job: Request) -> dict[str, int]:
    """Each path is repriced separately by Python. Missing or extra numeric slots are failures."""
    require_plan(plan)
    lengths, audit, trial = scenario_audit(plan, job.codes, pairs=1000)
    n = len(job.codes)
    if (lengths != [length(c) for c in job.codes] or len(audit) != sum(lengths) * 40
            or [trial[h, 0, 0, 1] for h in range(1, n + 1)] != list(job.codes)):
        raise ValueError('Incomplete Python path population.')
    zeros = 0
    for name, fields, expected in (('trial.txt', TRIAL_FIELDS, trial), ('path_audit.txt', AUDIT, audit)):
        actual, repeated = fixture.read_ledger(folder / name, fields)
        report = parity.compare_values(expected, actual, fields, repeated=len(repeated))
        if not report.exact or report.compared != len(expected):
            raise AssertionError(f'{name} from execution {job.start}: {report.summary()} {report.first} '
                                 f'missing={report.first_missing} extra={report.first_extra} repeats={repeated[:5]}')
        zeros += sum(v == 0 and v.hex() == (-0.).hex() for v in actual.values())
    replay = n == 1
    return dict(pairs=0 if replay else sum(c <= 1000 for c in job.codes), stresses=sum(c > 2000 for c in job.codes),
                paths=0 if replay else n, ranked=int(replay), rows=n, years=sum(lengths), audit=len(audit),
                trial=len(trial), blanks=283 * n - len(trial), metadata=2 * n, negative_zeros=zeros)


def aggregate(receipts: list[dict]) -> dict:
    """All twenty successful sessions, with the same host and checkout. No mixed partial credit."""
    if len(receipts) != BLOCKS:
        raise ValueError('Expected exactly twenty market blocks.')
    counts = Counter()
    first = receipts[0]
    for i, item in enumerate(receipts, 1):
        if (item['status'] != 'passed' or item['binding'] != dict(first['binding'], block=i)
                or item['host'] != first['host'] or item['counts'] != block_counts(i)):
            raise ValueError(f'Missing, mixed or incomplete market block {i}.')
        counts.update(item['counts'])
    if dict(counts) != POPULATION:
        raise ValueError(f'Wrong total market population: {counts}')
    seconds = sum(item['macro_s'] for item in receipts)
    return dict(counts=dict(counts), blocks=BLOCKS, macro_s=seconds, suggested_full_s=math.ceil(seconds * 1.5))


class HostStopped(RuntimeError):
    def __init__(self, outcome: parity.Outcome):
        self.outcome = outcome
        super().__init__(f'{outcome.status}: {outcome.detail}')


def texas():
    """Use the recorded overrides as entered. Never reduce the pair count or shorten the calendar."""
    return load_plan_inputs(baseline.WORKBOOK, overrides=baseline.read(HOUSEHOLD)['entered']['overrides'])


def require_plan(plan: Any) -> None:
    if (plan.risk.pairs, plan.risk.seed, plan.risk.vary_inflation, plan.values[8], plan.values[53]) != (
            1000, 2026, False, 35, 95):
        raise ValueError('Expected the recorded Texas Example, 1,000 pairs, seed 2026 and ages 35 to 95.')


def write_full(folder: Path, plan: Any) -> None:
    require_plan(plan)
    market_full.write_request(folder, opening.run_household(HOUSEHOLD, plan), 'normal')


def check_full(folder: Path, plan: Any) -> dict[str, int]:
    """The unmodified harness builds all six arrays plus the context after 2,036 executions."""
    require_plan(plan)
    cells = market_full.read_answer(folder, plan)
    rows, repeated = fixture.read_ledger(folder / 'numbers.txt', market_full.COLUMNS)
    texts = len((folder / 'texts.txt').read_text('ascii').splitlines())
    ranks = tuple(rows[6, i, 0, 1] for i in (1, 2, 3))
    if repeated or ranks != RANKS or (cells, len(rows), texts) != (595823, 281604, 4075):
        raise ValueError(f'Changed full population or ranks: {cells}, {len(rows)}, {texts}, {ranks}.')
    return dict(cells=cells, numbers=len(rows), texts=texts, blanks=cells-len(rows)-texts,
                negative_zeros=sum(v.hex() == (-0.).hex() for v in rows.values()),
                pairs=1000, stresses=33, paths=2033, audits=3, skipped=0, reviews=0, refusals=0)


def identity() -> dict[str, str]:
    """Bind each session to the exact committed source and comparison host."""
    def git(*args: str) -> str:
        return subprocess.check_output(['git', *args], cwd=ROOT, text=True).strip()

    if git('status', '--porcelain'):
        raise ValueError('Run from a clean checkout.')
    return dict(commit=git('rev-parse', 'HEAD'), tree=git('rev-parse', 'HEAD^{tree}'),
                platform=platform.platform(), python=platform.python_version())


def files(folder: Path) -> dict[str, str]:
    """Include the complete fixture, including its typed input blocks and classifying manifest."""
    return {str(path.relative_to(folder)): sha256(path.read_bytes()).hexdigest()
            for path in sorted(folder.rglob('*')) if path.is_file()}


def marker_check(folder: Path, size: int) -> None:
    if (folder / 'error.txt').exists() or tuple((folder / name).read_text('ascii').strip()
                                               for name in MARKERS) != ('started', 'done', str(size)):
        raise ValueError(f'Incomplete capture in {folder}.')


def invoke(folder: Path, limit: float) -> float:
    """Use one throwaway profile per invocation, with the committed harness and no fault hooks."""
    with TemporaryDirectory(prefix='thousand-') as tmp:
        profile = Path(tmp).resolve() / 'profile'
        created = parity.create_profile(profile)
        if created.status != 'done':
            raise HostStopped(created)
        if created.detail:
            raise RuntimeError(created.detail)
        parity.install_profile(profile, market_full.sources())
        outcome = parity.run_macro(profile, ENTRY, {parity.FOLDER_VARIABLE: str(folder)},
                                   done=folder / 'done.txt', started=folder / 'started.txt', limit=limit)
        if outcome.status != 'done':
            raise HostStopped(outcome)
        if outcome.detail:
            raise RuntimeError(outcome.detail)
        return outcome.seconds


def one(folder: Path, plan: Any, job: Request | None, limit: float, *, replay: bool) -> tuple[dict, float]:
    """Recreate the exact input independently on verification. Never invoke Calc with an existing answer."""
    with TemporaryDirectory(prefix='check-thousand-') as tmp:
        request = Path(tmp) if replay else folder
        if job is None:
            write_full(request, plan)
            answers = FULL_ANSWERS
        else:
            write_record(request, plan, job)
            answers = RECORD_ANSWERS
        expected = files(request)
        elapsed = 0. if replay else invoke(folder, limit)
        marker_check(folder, 1000 if job is None else len(job.codes))
        observed = files(folder)
        if set(observed) != {*expected, *MARKERS, *answers} or expected.items() - observed.items():
            raise ValueError('Changed request or unexpected files in the market capture.')
        counts = check_full(folder, plan) if job is None else check_record(folder, plan, job)
        if files(folder) != observed:
            raise ValueError('Capture changed during verification.')
        return counts, elapsed


def capture(folder: Path, plan: Any, block: int | None, limit: float, *, replay: bool) -> tuple[dict, float]:
    if block is None:
        return one(folder, plan, None, limit, replay=replay)
    counts = Counter()
    seconds = 0.
    for job in jobs(block):
        remaining = limit - seconds
        if not replay and remaining <= 0:
            raise HostStopped(parity.Outcome('timeout', seconds, 'Block time exhausted before rank replay.'))
        data, elapsed = one(folder / f'start-{job.start}-{len(job.codes)}', plan, job, remaining, replay=replay)
        seconds += elapsed
        counts.update(data)
    if dict(counts) != block_counts(block):
        raise ValueError(f'Changed market block {block}: {counts}')
    return dict(counts), seconds


def save(path: Path, data: dict) -> None:
    draft = path.with_suffix('.tmp')
    draft.write_text(json.dumps(data, sort_keys=True, indent=2, allow_nan=False) + '\n', encoding='ascii')
    draft.replace(path)


def session(out: Path, plan: Any, block: int | None, *, resume: bool = False, verify: bool = False,
            limit: float | None = None) -> dict:
    """One lock and one receipt per independent job. A stopped full run always starts over."""
    if block is not None:
        jobs(block)
    if limit is None:
        limit = FULL_LIMIT if block is None else BLOCK_LIMIT
    if not math.isfinite(limit) or limit <= 0 or (verify and resume):
        raise ValueError('Invalid market session options.')
    folder = out.resolve() / ('full' if block is None else f'block-{block:02}')
    if not verify:
        fixture.fixture_folder(folder)
    with (folder / '.lock').open('rb' if verify else 'a') as lock:
        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        checkout = identity()
        binding = dict(**checkout, household=HOUSEHOLD, block=block, ranks=list(RANKS), schema=1)
        attempts = sorted(folder.glob('attempt-*'))
        if attempts and not (verify or resume):
            raise ValueError('Existing market session. Use --resume or --verify-only.')
        host = '' if verify else parity.soffice_version()
        if not verify and not host.startswith('LibreOffice '):
            raise RuntimeError(f'LibreOffice unavailable: {host}')
        for index, attempt in enumerate(attempts, 1):
            result = json.loads((attempt / 'receipt.json').read_text('ascii'))
            if (attempt.name != f'attempt-{index:04}' or result['attempt'] != index or result['binding'] != binding
                    or not result['host'].startswith('LibreOffice ') or host and host != result['host']):
                raise ValueError('Market session identity changed.')
            host = result['host']
            if result['status'] in ('running', 'failed'):
                continue
            if result['status'] != 'passed' or attempt != attempts[-1]:
                raise ValueError('Unexpected previous market session.')
            data = attempt / 'capture'
            if result['files'] != files(data):
                raise ValueError('Saved market capture changed.')
            counts, _ = capture(data, plan, block, limit, replay=True)
            if (counts != result['counts'] or identity() != checkout or result['files'] != files(data)
                    or not 0 < result['macro_s'] <= result['limit_s'] or not math.isfinite(result['limit_s'])):
                raise ValueError('Saved counts or elapsed time changed.')
            return result
        if verify:
            raise ValueError('No completed market session.')
        number = len(attempts) + 1
        attempt = folder / f'attempt-{number:04}'
        attempt.mkdir()
        path = attempt / 'receipt.json'
        data = attempt / 'capture'
        result = dict(binding=binding, status='running', host=host, attempt=number, limit_s=limit)
        save(path, result)
        started = time.monotonic()
        try:
            counts, elapsed = capture(data, plan, block, limit, replay=False)
            if not 0 < elapsed <= limit or identity() != checkout:
                raise ValueError('Market timing or checkout changed.')
            result.update(status='passed', macro_s=elapsed, files=files(data), counts=counts)
        except BaseException as error:
            result.update(status='failed', error=f'{type(error).__name__}: {error}')
            raise
        finally:
            result['total_s'] = time.monotonic() - started
            save(path, result)
        return result


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--out', required=True, type=Path)
    job = parser.add_mutually_exclusive_group(required=True)
    job.add_argument('--full', action='store_true')
    job.add_argument('--block', type=int, choices=range(1, BLOCKS + 1))
    job.add_argument('--all-blocks', action='store_true')
    parser.add_argument('--limit', type=float)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument('--resume', action='store_true')
    mode.add_argument('--verify-only', action='store_true')
    args = parser.parse_args()
    plan = texas()
    found = []
    for block in (range(1, BLOCKS + 1) if args.all_blocks else [args.block]):
        result = session(args.out, plan, block, resume=args.resume, verify=args.verify_only, limit=args.limit)
        print(json.dumps({k: v for k, v in result.items() if k != 'files'}), flush=True)
        found.append(result)
    if args.all_blocks:
        print(json.dumps(aggregate(found)), flush=True)


if __name__ == '__main__':
    main()
