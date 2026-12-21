"""Verify the retained Mac B3 captures without collecting, resuming or writing a phase pin."""

from __future__ import annotations

from hashlib import file_digest, sha256
import json
from pathlib import Path
import platform
import re
import stat
from typing import Any

import market_b3_pilot as pilot

LIMIT = 21_600


def archive_digest(root: Path) -> str:
    """Match the guarded coordinator's path-bound inventory, including locks and all earlier attempts."""
    if root.resolve() != root or not root.is_dir():
        raise ValueError('Expected a direct, absolute B3 evidence directory.')
    entries = [['root', str(root)]]

    def walk(parent: Path) -> None:
        """Hash in directory order and reject aliases, shared files and special devices."""
        for path in sorted(parent.iterdir()):
            info = path.lstat()
            name = str(path.relative_to(root))
            if stat.S_ISDIR(info.st_mode):
                entries.append(['directory', name])
                walk(path)
            elif stat.S_ISREG(info.st_mode) and info.st_nlink == 1:
                with path.open('rb') as stream:
                    entries.append([name, file_digest(stream, 'sha256').hexdigest()])
            else:
                raise ValueError(f'Expected an unshared regular archive member: {path}')

    walk(root)
    return sha256(json.dumps(entries, separators=(',', ':')).encode('ascii')).hexdigest()


def _source(source: dict[str, str]) -> dict[str, str]:
    """Bind the approved commit and tree to a clean checkout on the same Mac Python platform."""
    if (platform.system() != 'Darwin' or platform.machine() != 'arm64' or set(source) != {'commit', 'tree'}
            or not all(isinstance(v, str) and re.fullmatch('[0-9a-f]{40}', v) for v in source.values())):
        raise ValueError('Expected two approved B3 object IDs and native Mac Python.')
    pilot.require_checkout()
    current = pilot.runs.identity()
    pilot.receipts.same(current, dict(source, platform=platform.platform(), python=platform.python_version()),
                        'B3 source and platform')
    return current


def _terminal(folder: Path, binding: dict[str, Any]) -> dict[str, Any]:
    """Require contiguous retained attempts and exactly one success, last, on the approved clock."""
    lock = folder / '.lock'
    if not lock.is_file() or lock.stat().st_size:
        raise ValueError(f'Invalid pilot lock in {folder}')
    attempts = sorted(path for path in folder.iterdir() if path != lock)
    if not attempts:
        raise ValueError(f'Missing pilot attempts in {folder}')
    for index, path in enumerate(attempts, 1):
        capture = path / 'capture'
        if (path.name != f'attempt-{index:04}' or not path.is_dir() or not (path / 'receipt.json').is_file()
                or {p.name for p in path.iterdir()} - {'receipt.json', 'capture'}
                or capture.exists() and not capture.is_dir()):
            raise ValueError(f'Invalid B3 attempt layout: {path}')
        record = pilot.receipts.read(path / 'receipt.json')
        pilot.check_attempt(record, binding, index)
        if record['limit_s'] != LIMIT or (record['status'] == 'passed') != (index == len(attempts)):
            raise ValueError(f'Invalid B3 clock or incomplete attempt sequence: {path}')
    if not capture.is_dir() or any(not p.is_file() for p in capture.iterdir()):
        raise ValueError(f'Invalid final B3 capture: {capture}')
    return record


def _coverage(name: str, counts: dict[str, Any]) -> None:
    """Require the exact named leaf, including longevity extensions and three ordered rank replays."""
    numbers, ranks, reused, years = pilot.PINS[name]
    extension = {4: 106, 36: 16, 60: 25}[years]
    expected = dict(cells=595823, paths=2033, stresses=33, ranked=3, rank_ids=3, contexts=4073,
                    numbers=numbers, texts=4075, blanks=595823-numbers-4075, negative_zeros=0,
                    ranks=list(ranks), reusable=reused, tape_values=6*(2036*years+extension))
    pilot.receipts.same({k: counts.get(k) for k in expected}, expected, f'{name} B3 coverage')


def verify_pilot(root: Path, source: dict[str, str], archive_sha256: str) -> dict[str, Any]:
    """Fully reprice all 26 sessions from a pinned archive and return the pilot's phase record."""
    current = _source(source)
    if archive_digest(root) != archive_sha256:
        raise ValueError('B3 archive does not match its reviewed digest.')
    if ({p.name for p in root.iterdir()} != set(pilot.CASES) or len(pilot.CASES) != 13
            or pilot.LEGS != ('original', 'observed')):
        raise ValueError('Expected the full B3 population.')
    results = {}
    for name in pilot.CASES:
        owner = root / name
        if not owner.is_dir() or {p.name for p in owner.iterdir()} != set(pilot.LEGS):
            raise ValueError(f'Missing or unexpected B3 leg for {name}.')
        for leg in pilot.LEGS:
            binding = pilot.identity(name, leg)
            pilot.receipts.same(binding['source'], current, 'B3 leg identity')
            result = _terminal(owner / leg, binding)
            _coverage(name, result['counts'])
            results[name, leg] = result
    for name in pilot.CASES:
        plan = pilot.plan_for(name)
        for leg in pilot.LEGS:
            replay = pilot.session(root, name, leg, plan, limit=LIMIT, verify=True, resume=False)
            pilot.receipts.same(replay, results[name, leg], f'{name} {leg} B3 replay')
    pin = pilot.phase_pin(results)
    if archive_digest(root) != archive_sha256 or _source(source) != current:
        raise ValueError('B3 evidence moved during replay.')
    return pin
