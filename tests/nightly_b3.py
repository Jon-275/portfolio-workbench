"""Join an unfiltered Mac nightly with the separately collected P1 or P6 market captures.

A normal nightly stays portable and uses the same registry and receipts on all hosts.
Only this explicit route produces or verifies the additional phase evidence.
"""
from __future__ import annotations

import argparse
from collections.abc import Callable
import json
from pathlib import Path
import re
import subprocess
import sys
from typing import Any

import market_b3_pilot as pilot
from market_matrix_receipts import read, same
from nightly_b3_pilot import archive_digest, verify_pilot
import nightly_parity as nightly

Record = dict[str, Any]


def mac_host() -> dict[str, str]:
    """Require the qualified native Mac even for a replay."""
    if sys.platform != 'darwin':
        raise ValueError('B3 phase verification requires the Mac.')
    host = nightly.host(True)
    if host['arch'] != 'arm64' or host['libreoffice'] != pilot.receipts.HOST or nightly.host_issue(host, True):
        raise ValueError('Unqualified B3 host.')
    build = subprocess.check_output(['/usr/bin/sw_vers', '-buildVersion'], text=True).strip()
    if not build or not build.isalnum():
        raise ValueError('Missing macOS build.')
    return dict(host, build=build)


def external(path: Path) -> Path:
    """Keep the checked paths direct, absolute and outside this checkout."""
    if not path.is_absolute() or path.resolve() != path or path.is_symlink() or pilot.fixture.in_repository(path):
        raise ValueError(f'Use an external direct path for {path}.')
    return path


def pinned(path: Path, expected: str) -> Record:
    """Read the exact bytes covered by an independently supplied digest."""
    stamps: dict[Path, str] = {}
    value = read(external(path), stamps)
    same(stamps[path], expected, 'reviewed file digest')
    return value


def phase_source(plan: Record, pin: Record | None = None, outputs: tuple[Path, ...] = ()) -> None:
    """Check authority and the P1 comparison before publishing any result."""
    source = plan['source']
    same(nightly.identity(), dict(commit=source['commit'], tree=source['tree'], clean=True), 'active checkout')
    same(sorted(source), ['commit', 'tree'], 'source fields')
    if plan['phase'] == 'P1' and plan['prior'] is None:
        pilot.authorize(source['commit'], None, None, None, source)
        return
    prior = plan['prior']
    if plan['phase'] != 'P6' or not isinstance(prior, dict) or set(prior) != {'result', 'sha256', 'commit'}:
        raise ValueError('P6 requires the approved P1 phase result.')
    path = Path(prior['result'])
    old = pinned(path, prior['sha256'])
    if old['schema'] != 'B3-nightly-1' or old['phase'] != 'P1' or old['source']['commit'] != prior['commit']:
        raise ValueError('Wrong P1 phase result.')
    spec = external(Path(old['manifest']))
    reviewed = pinned(spec, old['manifest_sha256'])
    if (spec.with_suffix('.result.json') != path or reviewed['phase'] != 'P1'
            or reviewed['source'] != old['source'] or reviewed['archive_sha256'] != old['archive_sha256']):
        raise ValueError('P1 receipt does not match its reviewed manifest.')
    same(old['host'], mac_host(), 'P1 comparison host')
    for key, expected in (('pilot', old['archive_sha256']), ('nightly', old['nightly_sha256'])):
        store = external(Path(reviewed[key]))
        if any(out.is_relative_to(store) or store.is_relative_to(out) for out in outputs):
            raise ValueError('Keep P6 outputs separate from the P1 evidence.')
        same(archive_digest(store), expected, 'retained P1 ' + key)
    first = external(path.with_suffix('.pin'))
    pilot.authorize(prior['commit'], source['commit'], first, old['pin_sha256'], source)
    if pin is not None:
        pilot.check_pin(first, old['pin_sha256'], pin)


def nightly_digest(folder: Path, host: dict[str, str], source: Record) -> str:
    """Bind all nightly files and check individual household and host identities beyond suite totals."""
    registry = nightly.registry_digest()
    files = {'summary.md'}
    ordinary = {k: v for k, v in host.items() if k != 'build'}
    if set(nightly.MARKET_CASES) != set(pilot.CASES) or len(nightly.MARKET_CASES) != 13:
        raise ValueError('Different recorded market populations.')
    paths = list(folder.iterdir())
    if any(p.is_symlink() or not p.is_file() or p.stat().st_nlink != 1 for p in paths):
        raise ValueError('Expected regular, unshared nightly files.')
    for suite in nightly.REGISTRY:
        if not suite.built:
            raise ValueError('An unbuilt suite cannot qualify a phase.')
        for i in range(1, suite.shards + 1):
            stem = f'{suite.id}-{i}-{suite.shards}'
            receipt = f'receipt-{stem}.json'
            files.update((receipt, f'differences-{stem}.txt'))
            heading = f'{suite.id} shard {i} of {suite.shards}: pass'.encode()
            if not (folder / f'differences-{stem}.txt').read_bytes().startswith(heading + b'\n'):
                raise ValueError(f'Wrong difference file for {stem}.')
            row = read(folder / receipt)
            expected = dict(**source, suite=suite.id, of=suite.shards, shard=i, registry=registry,
                            state='pass', reasons=[], schema=nightly.SCHEMA_VERSION, clean=True,
                            host=ordinary if suite.needs_calc else dict(ordinary, libreoffice='not used'),
                            limit_s=suite.limit_s)
            same({k: row.get(k) for k in expected}, expected, stem)
            elapsed = row.get('seconds')
            if type(elapsed) not in (int, float) or not 0 <= elapsed <= suite.limit_s:
                raise ValueError(f'Invalid duration for {stem}.')
            if suite.id == 'full':
                same(row['counts'], {'compared': 595823, 'rank_ids': 3, 'pairs': 5, 'paths': 43,
                                     nightly.MARKET_CASES[i - 1]: 1}, stem)
            if suite.id == 'pairs':
                block = pilot.runs.block_counts(i)
                same(row['counts'], dict(block, compared=block['trial'] + block['audit']), stem)
    if {p.name for p in paths} != files:
        raise ValueError('Unexpected, indirect or missing nightly files.')
    if (folder / 'summary.md').read_bytes().splitlines()[:1] != [b'# Nightly parity: green']:
        raise ValueError('The nightly summary must be green.')
    return archive_digest(folder)


def options(args: list[str]) -> argparse.Namespace:
    """A phase must run all suites or verify a previous complete run with its external pin."""
    parser = argparse.ArgumentParser(allow_abbrev=False)
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument('--all', action='store_true')
    mode.add_argument('--verify', type=Path)
    parser.add_argument('--out', type=Path)
    parser.add_argument('--b3-phase', type=Path, required=True)
    parser.add_argument('--b3-sha256', required=True)
    parser.add_argument('--b3-result-sha256')
    parser.add_argument('--expect-commit')
    parser.add_argument('--expect-tree')
    parser.add_argument('--expect-schema', type=int)
    parser.add_argument('--summary', type=Path)
    flags = [arg.split('=', 1)[0] for arg in args if arg.startswith('--')]
    parsed = parser.parse_args(args)
    if (len(flags) != len(set(flags)) or parsed.all != (parsed.out is not None)
            or (parsed.all and parsed.summary) or (not parsed.all and '--out' in flags)
            or parsed.all == (parsed.b3_result_sha256 is not None)):
        parser.error('Supply each flag once. Use --all with --out or --verify with --b3-result-sha256.')
    return parsed


def run_phase(args: list[str], run: Callable[[list[str]], int]) -> int:
    """Replay the captures without collecting. Publish the exclusive phase receipt last."""
    opt = options(args)
    manifest = opt.b3_phase
    plan = pinned(manifest, opt.b3_sha256)
    if (set(plan) != {'schema', 'phase', 'source', 'nightly', 'pilot', 'archive_sha256', 'prior'}
            or plan['schema'] != 'B3-nightly-1' or not re.fullmatch('[a-f0-9]{64}', plan['archive_sha256'])):
        raise ValueError('Invalid B3 phase manifest.')
    folder = external(opt.out or opt.verify)
    captures = external(Path(plan['pilot']))
    result = manifest.with_suffix('.result.json')
    pin_file = result.with_suffix('.pin')
    if manifest.suffix != '.json' or folder in (result, pin_file):
        raise ValueError('Use a JSON phase manifest and a separate nightly output.')
    if (str(folder) != plan['nightly'] or not captures.is_dir() or folder.is_relative_to(captures)
            or captures.is_relative_to(folder) or manifest.is_relative_to(folder) or manifest.is_relative_to(captures)):
        raise ValueError('Separate the pilot, nightly and phase stores.')
    host = mac_host()
    outputs = (folder, result, pin_file, captures) + ((external(opt.summary),) if opt.summary else ())
    phase_source(plan, outputs=outputs)
    source = plan['source']
    if ((opt.expect_commit is not None and opt.expect_commit != source['commit'])
            or (opt.expect_tree is not None and opt.expect_tree != source['tree'])
            or (opt.expect_schema is not None and opt.expect_schema != nightly.SCHEMA_VERSION)):
        raise ValueError('Nightly target differs from the approved checkout or schema.')
    same(archive_digest(captures), plan['archive_sha256'], 'approved B3 archive')
    if opt.all:
        if (folder.exists() and any(folder.iterdir())) or any(p.exists() or p.is_symlink() for p in (result, pin_file)):
            raise ValueError('Use fresh nightly and phase outputs.')
        normal = ['--all', '--out', str(folder)]
    else:
        prior = pinned(result, opt.b3_result_sha256)
        same(prior['manifest_sha256'], opt.b3_sha256, 'approved phase manifest')
        same(prior['host'], host, 'original Mac host')
        pinned(pin_file, prior['pin_sha256'])
        same(nightly_digest(folder, host, source), prior['nightly_sha256'], 'nightly archive')
        normal = ['--verify', str(folder)]
        if opt.summary:
            report = external(opt.summary)
            if report.exists() or report.is_relative_to(folder) or report.is_relative_to(captures):
                raise ValueError('Use a fresh, separate summary path.')
            normal.extend(['--summary', str(report)])
    normal.extend(['--expect-commit', source['commit'], '--expect-tree', source['tree'],
                   '--expect-schema', str(nightly.SCHEMA_VERSION)])
    if run(normal) != 0:
        return 1
    digest = nightly_digest(folder, host, source)
    pin = verify_pilot(captures, source, plan['archive_sha256'])
    same(pinned(manifest, opt.b3_sha256), plan, 'phase manifest')
    phase_source(plan, pin, outputs)
    same(mac_host(), host, 'replay host')
    same(nightly_digest(folder, host, source), digest, 'retained nightly')
    record = dict(schema=plan['schema'], phase=plan['phase'], source=source, host=host,
                  manifest=str(manifest), manifest_sha256=opt.b3_sha256, nightly_sha256=digest, archive_sha256=plan['archive_sha256'])
    if opt.all:
        record['pin_sha256'] = pilot.write_pin(pin_file, pin)
        with result.open('xb') as stream:
            stream.write((json.dumps(record, sort_keys=True, allow_nan=False) + '\n').encode('ascii'))
    else:
        record['pin_sha256'] = prior['pin_sha256']
        same(pinned(pin_file, record['pin_sha256']), pin, 'replayed phase pin')
        same(pinned(result, opt.b3_result_sha256), record, 'replayed phase receipt')
        if opt.summary and report.read_bytes() != (folder / 'summary.md').read_bytes():
            raise ValueError('The independent nightly summary changed.')
    return 0
