"""One Texas Example at 1,000 pairs. Run from a clean checkout with PYTHONPATH=tools:tests.

python tests/market_thousand.py --full --out /outside/the/repository
Use --resume to retry a stopped session in a fresh directory. --verify-only compares
a completed session again with Python and never creates a host or repairs an answer.
"""

from __future__ import annotations

import argparse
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
from risk_engine.plan_inputs import load_plan_inputs

ROOT = Path(__file__).resolve().parents[1]
ENTRY = 'Standard.ParityMarket.ParityMarket_Run'
HOUSEHOLD = 'texas-example'
RANKS = (675, 171, 299)
FULL_LIMIT = 10800
FULL_ANSWERS = ('numbers.txt', 'texts.txt')
MARKERS = ('started.txt', 'done.txt', 'answered.txt')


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
    if repeated or ranks != RANKS or (cells, len(rows), texts) != (595820, 281601, 4075):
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


def capture(folder: Path, plan: Any, block: int | None, limit: float, *, replay: bool) -> tuple[dict, float]:
    """Recreate the exact input independently on verification. Never invoke Calc with an existing answer."""
    with TemporaryDirectory(prefix='check-thousand-') as tmp:
        request = Path(tmp) if replay else folder
        if block is not None:
            raise ValueError('Expected the whole batch.')
        write_full(request, plan)
        expected = files(request)
        elapsed = 0. if replay else invoke(folder, limit)
        marker_check(folder, 1000)
        observed = files(folder)
        if set(observed) != {*expected, *MARKERS, *FULL_ANSWERS} or expected.items() - observed.items():
            raise ValueError('Changed request or unexpected files in the market capture.')
        counts = check_full(folder, plan)
        if files(folder) != observed:
            raise ValueError('Capture changed during verification.')
        return counts, elapsed


def save(path: Path, data: dict) -> None:
    draft = path.with_suffix('.tmp')
    draft.write_text(json.dumps(data, sort_keys=True, indent=2, allow_nan=False) + '\n', encoding='ascii')
    draft.replace(path)


def session(out: Path, plan: Any, block: int | None, *, resume: bool = False, verify: bool = False,
            limit: float = FULL_LIMIT) -> dict:
    """One lock and one receipt per independent job. A stopped full run always starts over."""
    if block is not None or not math.isfinite(limit) or limit <= 0 or (verify and resume):
        raise ValueError('Invalid market session options.')
    folder = out.resolve() / 'full'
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
    parser.add_argument('--full', action='store_true', required=True)
    parser.add_argument('--limit', type=float, default=FULL_LIMIT)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument('--resume', action='store_true')
    mode.add_argument('--verify-only', action='store_true')
    args = parser.parse_args()
    print(json.dumps(session(args.out, texas(), None, resume=args.resume, verify=args.verify_only, limit=args.limit)))


if __name__ == '__main__':
    main()
