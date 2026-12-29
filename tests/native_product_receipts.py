"""Verify the five native product-state cases without opening Excel.

Use one clean checkout and one candidate. In a reserved, initially empty Excel
session run native_base_plan ROOT/precision --precision, native_base_plan
ROOT/matrix --in-app-save and native_isolation ROOT/isolation. Then run this
module on ROOT. Each producer uses its own new directory.
"""

from __future__ import annotations

import argparse
from collections.abc import Mapping
import json
from pathlib import Path
import re
from typing import Any

import base_population
import engine_candidate_workbook as candidate
import engine_state_mac as native
import native_base_plan as base
import native_isolation as isolation
from package_macro import verify_engine_candidate

CHECKS = ('seventeen-digit-entry-makes-context-error', 'pasted-17-digit-input-is-invalid',
          'save-and-reopen-stays-current', 'second-workbook-open-and-active',
          'logical-value-replaced-by-its-text-turns-stale')


def read(path: Path, identity: Mapping[str, Any]) -> dict[str, Any]:
    """Refuse stale, partial or ambiguous evidence before trusting an observation."""
    def unique(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
        if len(dict(pairs)) != len(pairs):
            raise ValueError(f'Duplicate witness in {path}.')
        return dict(pairs)

    record = json.loads(path.read_text(encoding='utf-8'), object_pairs_hook=unique)
    if not isinstance(record, dict) or any(record.get(k) != v for k, v in identity.items()):
        raise ValueError(f'Mismatched native evidence in {path}.')
    return record


def precision(record: Mapping[str, Any]) -> None:
    """Require the logical entry checks alongside both 17-digit transfers and earlier controls."""
    base.validate_logical(record.get('logical'))
    if record.get('statuses') != ['current', 'stale'] + ['invalid', 'stale'] * 4 + ['current']:
        raise ValueError('Incomplete live precision controls.')
    rows = record.get('transfers')
    if not isinstance(rows, list) or len(rows) != 2:
        raise ValueError('Both signed 17-digit input transfers are required.')
    for sign, row in zip((-1, 1), rows, strict=True):
        literal = f'literal|{sign}|invalid|#N/A|0'
        outcome = row.get('outcome', '')
        if (row.get('formula') != f'formula|{sign}|invalid|#N/A|0' or row.get('literal') != literal
                or row.get('after') != literal or row.get('restored') != 'current'
                or not outcome.startswith('failed|') or '15 significant digits' not in outcome
                or not re.search(r'\bPlan Inputs!D29\b', outcome) or 'could not be restored' in outcome
                or 'Could not refresh' in outcome):
            raise ValueError(f'Invalid live 17-digit evidence for direction {sign}: {row}.')


def reopens(capture: Mapping[str, Any], reopened: Mapping[str, Any]) -> None:
    """Check each before, after and reopened state. Only the live reopen readings may be added."""
    originals = capture['observations']
    replay = reopened['observations']
    if (set(originals) != base.STATES.keys() or set(replay) != base.STATES.keys()
            or dict(reopened, observations=originals) != capture):
        raise ValueError('Reopening changed the capture manifest or omitted a case.')
    for tag, expected in base.STATES.items():
        live = replay[tag]
        if set(live) != {'before', 'after', 'reopened'} or originals[tag] != {k: live[k] for k in ('before', 'after')}:
            raise ValueError(f'{tag}: missing or altered live observation.')
        for key, line in live.items():
            state, count, flag = line.split('|')
            if ((state, float(count)) != expected or flag not in ('saved', 'dirty')
                    or key == 'after' and flag != 'saved'):
                raise ValueError(f'{tag}: {key} read {line!r}.')


def outcomes(record: Mapping[str, str]) -> None:
    """Reject wrong stop locations, damaged settings or missing checkpoints."""
    expected = {
        'original': ('done|', ''), 'short': ('done|', ''), 'replaced': ('done|', ''),
        'cancel': ('cancelled|', 'prior results are unchanged'),
        'failed_restore': ('failed|', 'results are marked as not current'),
        'abandoned': ('failed|', 'nothing was put back'),
        'fault1': ('failed|', 'the write stopped after 1 sheets.'),
        'fault7': ('failed|', 'the write stopped after 7 sheets.'),
        'fault8': ('failed|', 'the plan summary was written.'),
        'fault9': ('failed|', 'the context was written.'),
    }
    if record.keys() != expected.keys():
        raise ValueError('Incomplete native outcome set.')
    for tag, (prefix, fragment) in expected.items():
        line = record[tag]
        if (not line.startswith(prefix) or fragment not in line
                or tag.startswith('fault') and 'prior results were restored' not in line
                or tag == 'abandoned' and 'the context was written.' not in line
                or tag == 'failed_restore' and 'the write stopped after 3 sheets.' not in line
                or 'Excel settings could not be restored' in line or 'Could not refresh' in line):
            raise ValueError(f'Wrong native outcome for {tag}: {line}.')


def matrix(book: Path, folder: Path, identity: dict[str, Any]) -> None:
    """Recompute saved-cell, source, shape and comparison proofs from the twelve captured files."""
    capture = read(folder / 'capture.json', {**identity, 'not_checked': native.NOT_CHECKED})
    reopens(capture, read(folder / 'reopened.json', identity))
    outcomes(capture['outcomes'])
    modules = base.read_modules(book)
    protection = base.saved.read_protection(book)
    expected = {f'{tag}.xlsm' for tag in base.STATES}
    hashes = {file.name: native.digest(file) for file in folder.glob('*.xlsm')}
    if (hashes.keys() != expected or hashes != capture['captures'] or hashes['fresh.xlsm'] == identity['source']
            or capture['module_count'] != len(modules) or capture['module_changes'] != {k: {} for k in hashes}
            or type(capture['in_app_save']) is not bool):
        raise ValueError('Missing, mismatched or incomplete Excel capture set.')
    for tag in base.STATES:
        path = folder / f'{tag}.xlsm'
        base.check_file(path, tag, hashes[path.name], modules, protection)
    original, short, comparisons = base.expected_plans(book)
    for tag, view in [('original', original), ('short', short), ('replaced', short)]:
        base_population.check_zero_notice(capture['outcomes'][tag], view.negative_zeros)
    checked = base.verify(folder, original, short, comparisons)
    if (read(folder / 'saved.json', {}) != checked or any(v.get('different') for v in checked.values())
            or any(v.get('comparison_cells') != 1210 for v in checked.values())
            or any(checked[tag]['total'] != 58968 for tag in ('original', 'short', 'reopened'))):
        raise ValueError('Saved Excel ledgers disagree with the independent Python calculation.')


def isolation_modes(folder: Path, identity: dict[str, Any]) -> None:
    """Replay both full five-step traces and require clean exits and the correct source and mode."""
    controls = dict(modes=list(isolation.MODES), source=identity['source'], **isolation.identity())
    if controls['commit'] != identity['commit'] or read(folder / 'started.json', controls) != controls:
        raise ValueError('Isolation started with another source or driver.')
    read(folder / 'passed.json', {**controls, 'build': identity['build'], 'macos': identity['macos'],
                                 'not_checked': native.NOT_CHECKED})
    paths = set()
    for mode in isolation.MODES:
        record = read(folder / f'{mode}.json', {'source': identity['source'], 'returncode': 0, 'stderr': ''})
        if not re.fullmatch('[a-f0-9]{64}', record['control']):
            raise ValueError(f'{mode}: missing control fingerprint.')
        isolation.verify(mode, record['lines'])
        paths.add(record['lines'][0])
    if len(paths) != 1:
        raise ValueError('Excel location changed between modes.')


def verify(book: Path, root: Path) -> tuple[str, ...]:
    """Verify evidence for the current clean checkout and candidate, without starting any host."""
    identity: dict[str, Any] = {**base.probe_sources(), 'source': native.digest(book)}
    if native.digest(candidate.candidate(build=False)) != identity['source']:
        raise ValueError('Expected the exact candidate built for this checkout.')
    verify_engine_candidate(book)
    evidence = read(root / 'precision' / 'precision.json', identity)
    precision(evidence)
    if (not re.fullmatch(r'\d+\.\d+\.\d+', evidence.get('build', ''))
            or not re.match(r'\d+\.\d+.* \(Darwin ', evidence.get('macos', ''))):
        raise ValueError('Missing Excel for Mac version or OS build.')
    identity.update(build=evidence['build'], macos=evidence['macos'])
    isolation_modes(root / 'isolation', identity)
    matrix(book, root / 'matrix', identity)
    if native.digest(book) != identity['source'] or any(identity[k] != v for k, v in base.probe_sources().items()):
        raise ValueError('Candidate or launcher changed during verification.')
    return CHECKS


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('root', type=Path)
    args = parser.parse_args()
    print(verify(candidate.candidate(build=False), args.root.resolve()))
