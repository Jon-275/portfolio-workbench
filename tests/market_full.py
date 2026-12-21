"""Execute the unmodified full batch on a typed plan and verify the seven destinations."""
from __future__ import annotations

from dataclasses import replace
from pathlib import Path
from typing import Any

import engine_fixture as fixture
import engine_parity as parity
import engine_year_opening as opening
from parity_fields import FULL_FIELDS, fields_digest

MODES = ('normal', 'no-reuse', 'no-facts-reuse')
ORIGINAL_SIZE = 2033 * 286 + 5 + 3 * 4792 + 1
SIZE = ORIGINAL_SIZE + 3
COLUMNS = tuple(str(index) for index in range(1, 4792))
RESULTS = ('started', 'done', 'error', 'answered', 'numbers', 'texts')


def sources() -> dict[str, str]:
    """Include the actual array constructor without the worksheet reader or writer."""
    return parity.loader_sources()


def write_request(folder: Path, household: opening.Household, mode: str = 'normal') -> None:
    """Export one typed plan and bind the requested execution strategy and pair count."""
    folder = fixture.fixture_folder(folder)
    if mode not in MODES:
        raise ValueError(f'Unknown market strategy {mode!r}.')
    pairs = household.inputs.risk.pairs
    if type(pairs) not in (int, float) or not 1 <= pairs <= 1000 or int(pairs) != pairs:
        raise ValueError('Invalid pair count.')
    for name in RESULTS:
        (folder / f'{name}.txt').unlink(missing_ok=True)
    opening.write_supplied(folder, replace(household, name='record'), (None,))
    (folder / 'returns.txt').unlink()
    fixture.write_manifest(folder, fixture.Manifest('full', fields_digest(FULL_FIELDS),
                                                    {'pairs': int(pairs), 'strategy': MODES.index(mode)}))


def rank_cells(captures: dict) -> dict[str, float]:
    """Take IDs from the independent Python replays before serializing any balance."""
    return {f'Z{i+12}': float(captures['Funding_Path_Data'][f'A{i+8}']) for i in range(3)}


def _expected(plan: Any) -> tuple[dict[fixture.Key, float], dict[fixture.Key, str]]:
    """Reprice independently from the plan through Python's native capture route."""
    from market_batch_probes import captures
    from test_market_rows import KEY, SHAPES, STAMP, expected

    if sum(rows * cols for rows, cols in SHAPES) + 1 != SIZE:
        raise ValueError('The registered market output dimensions changed.')
    return expected(captures(plan, KEY, STAMP))


def verify(folder: Path, pairs: int, plan: Any) -> int:
    """Require all seven destinations, including exact text and unoccupied positions."""
    if ((folder / 'error.txt').exists() or (folder / 'done.txt').read_text(encoding='ascii').strip() != 'done'
            or (folder / 'answered.txt').read_text(encoding='ascii').strip() != str(pairs)):
        raise ValueError('Incomplete market receipt.')
    wanted, labels = _expected(plan)
    found, duplicates = fixture.read_ledger(folder / 'numbers.txt', COLUMNS)
    if duplicates:
        raise ValueError(f'Repeated number at {duplicates[0]}.')
    seen: dict[fixture.Key, str] = {}
    for line in (folder / 'texts.txt').read_text(encoding='ascii').splitlines():
        slot, row, col, label = line.split(' ', 3)
        key = int(slot), int(row), 0, int(col)
        if key in found or key in seen:
            raise ValueError(f'Repeated location {key}.')
        seen[key] = label
    if labels != seen:
        raise ValueError(f'Changed market text at {min(k for k in labels.keys() | seen.keys() if labels.get(k) != seen.get(k))}.')
    report = parity.compare_values(wanted, found, COLUMNS)
    if not report.exact or report.compared != len(wanted):
        raise ValueError(report.summary() + str(report.first))
    return SIZE


def read_answer(folder: Path, plan: Any) -> int:
    """Confirm the request digest, strategy and pair count before accepting the result."""
    manifest = fixture.read_manifest(folder, FULL_FIELDS)
    pairs = int(plan.risk.pairs)
    if ((folder / 'manifest.txt').read_text(encoding='ascii') != manifest.text()
            or manifest.mode != 'full' or manifest.counts.get('strategy') not in range(len(MODES))
            or manifest.counts != {'pairs': pairs, 'strategy': manifest.counts['strategy']}):
        raise ValueError('Wrong full-batch manifest.')
    return verify(folder, pairs, plan)
