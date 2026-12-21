"""Retain and independently recompare a K8 comparison household, including both reverse replays."""
from hashlib import sha256
import json
import math
from pathlib import Path
from shutil import copytree
from tempfile import TemporaryDirectory
import time
from unittest import TestCase

import engine_conversion_fixture as fixture
import engine_parity as parity


def host_limit(plan: str, display: float) -> float:
    """Allow 1.5 times the measured 1,655.900 seconds for the 72,324-field Missouri joint grid."""
    return 2484. if (plan, display) == ('mo-joint', 250000.) else 950.


def check_time(seconds: float, budget: float) -> None:
    """Reject missing, invalid or excessive elapsed times on both capture and replay."""
    if type(seconds) not in (float, int) or not math.isfinite(seconds) or not 0 < seconds <= budget:
        raise ValueError('Invalid or over-budget conversion measurement.')


def _files(folder: Path) -> dict[str, str]:
    """Every original request, numeric answer, marker and schema is part of the receipt."""
    return {p.relative_to(folder).as_posix(): sha256(p.read_bytes()).hexdigest()
            for p in folder.rglob('*') if p.is_file() and p != folder / 'receipt.json'}


def _validate(folder: Path, identity: dict) -> None:
    """Require the exact regenerated input payload and only successful harness output."""
    mandatory = {'actual.txt', 'manifest.txt', 'started.txt', 'done.txt'}
    inputs = {f'{identity["ordinal"]}/{name}': digest for name, digest in identity['inputs'].items()}
    files = _files(folder)
    if (set(files) != set(inputs) | mandatory or any(files[key] != value for key, value in inputs.items())
            or (folder / 'manifest.txt').read_text('ascii').splitlines() != [
                'matrix-slice', fixture.DIGEST, identity['ordinal'], identity['tools_tree']]
            or any((folder / f'{key}.txt').read_text('ascii').strip() != key for key in ('started', 'done'))):
        raise ValueError(f'Incomplete or changed matrix capture at {folder}.')
    identity['files'] = files


def capture(test: TestCase, profile: Path | None, target: Path, inputs: Path, expected: fixture.Ledger,
            limit: float, tree: str, deadline: float | None) -> fixture.Ledger:
    """Execute once per plan. Verify-only never starts a process or writes a receipt."""
    fixture.quote.check_tree({'tools_tree': tree})
    identity = dict(tools_tree=tree, ordinal=inputs.name, name=target.name, display=limit.hex(),
                    inputs=_files(inputs), cells=len(expected))
    ceiling = host_limit(target.name, limit)
    if target.exists():
        if deadline is not None:
            raise ValueError('A timed matrix run requires fresh captures.')
        _validate(target, identity)
        prior = json.loads((target / 'receipt.json').read_text('ascii'))
        check_time(prior.get('seconds'), ceiling)
        if prior['identity'] != identity:
            raise ValueError(f'Matrix receipt identity differs at {target}.')
        actual, duplicates = fixture.io.read_ledger(target / 'actual.txt', fixture.FIELDS)
        report = parity.compare_values(expected, actual, fixture.FIELDS, repeated=len(duplicates))
        if not report.exact:
            raise fixture.LedgerDifference('matrix-slice', report)
        test.assertEqual(report.compared, len(expected))
        print(f'Rechecked {target.name} at {limit:g}, {len(actual)} values.', flush=True)
        return actual
    if profile is None:
        raise ValueError(f'Missing matrix receipt at {target}.')
    fixture.io.fixture_folder(target.parent)
    # A partial result never occupies the final name. A retry cannot complete a different attempt.
    with TemporaryDirectory(dir=target.parent, prefix='.attempt-') as temp:
        folder = Path(temp) / 'capture'
        copytree(inputs, folder / inputs.name)
        started = time.monotonic()
        budget = ceiling if deadline is None else min(ceiling, fixture.remaining_time(deadline, started))
        cutoff = started + ceiling if deadline is None else min(deadline, started + ceiling)
        print(f'Starting {target.name} at {limit:g}.', flush=True)
        actual = fixture.execute(test, profile, folder, expected, 'matrix-slice', int(inputs.name),
                                 limit=budget, deadline=cutoff)
        seconds = time.monotonic() - started
        check_time(seconds, budget)
        _validate(folder, identity)
        fixture.quote.check_tree(identity)
        (folder / 'receipt.json').write_text(json.dumps(dict(identity=identity, seconds=seconds), sort_keys=True))
        folder.rename(target)
        print(f'Completed {target.name} at {limit:g} in {seconds:.1f}s.', flush=True)
        return actual
