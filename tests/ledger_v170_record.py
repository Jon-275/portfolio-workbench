"""Record the v1.7.0 workbook's saved ledger cells for the 52 recorded households, once, and read them back.

The record is ``tests/golden/ledger_v170/``: one file a household and ``MANIFEST.json``. It is
the oracle of end-state 4 of unit K-6 (``tests/test_engine_written_view.py``): every one of the
222 fields of the five release ledgers (``Projection``, ``Cash_Flow``, ``Healthcare``,
``Roth_Access``, ``Checks``; the ledger registry's release fields), as the v1.7.0 formulas
computed them in LibreOffice Calc, rows 5 to 130. ``tests/golden/python_v170`` holds only the
cells the engine read; this record adds the formula cells it did not. It is an addition: no
file of ``python_v170`` changes.

Each household file holds ``cells``: by sheet and column, the saved cells of rows 5, 6, ...
with each number as a hex float (``python_baseline.cell``) and the trailing blanks dropped.
The workbooks are the ones ``python_baseline`` records from (``python_baseline.calculated``):
the state cases built from the release source, the audit and constructed cases entered into the
tracked v1.7.0 workbook, the Texas Example as shipped; each recalculated by Calc.

Recording runs the v1.7.0 tree and nothing later. ``--write`` refuses unless the ``tools``
folder of the checkout is ``python_baseline.ENGINE_TREE`` with no uncommitted change, and the
record folder is empty. So record in a scratch checkout of the python_v170 manifest's
``engine_commit`` (``git worktree add --detach <folder> <engine_commit>``):

1. copy into it ``tests/ledger_v170_record.py``, ``tests/python_baseline.py``,
   ``tests/funding_seam.py`` and ``contracts/ledger_fields.json`` (the field list);
2. optionally fill a workbook folder in parallel, one LibreOffice process each:
   ``python tests/ledger_v170_record.py --calculate NAME,NAME --workbooks FOLDER``;
3. run ``PYTHONPATH=tools:tests python tests/ledger_v170_record.py --write --workbooks FOLDER``;
4. copy ``tests/golden/ledger_v170`` back and change ``MANIFEST_DIGEST`` in
   ``tests/test_engine_written_view.py`` in the same reviewed change.
"""

from __future__ import annotations

import gzip
import json
import platform
import subprocess
from argparse import ArgumentParser
from collections.abc import Mapping, Sequence
from hashlib import sha256
from pathlib import Path
from typing import Any

import python_baseline
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
GOLDEN = ROOT / 'tests' / 'golden' / 'ledger_v170'
REGISTRY = ROOT / 'contracts' / 'ledger_fields.json'
MANIFEST_FILE = 'MANIFEST.json'
RELEASE_SHEETS = ('Projection', 'Cash_Flow', 'Healthcare', 'Roth_Access', 'Checks')
SCHEMA = 1
Record = dict[str, Any]


def release_fields(registry: Path = REGISTRY) -> dict[str, tuple[str, ...]]:
    """Return the five release ledgers' v1.7.0 columns from the registry, sheet by sheet from the left.

    A column that a later workbook no longer has is in the registry's ``retired`` list, and is still a column here.
    """
    data = json.loads(registry.read_text(encoding='utf-8'))
    columns: dict[str, list[str]] = {sheet: [] for sheet in RELEASE_SHEETS}
    for item in (*data['fields'], *data.get('retired', ())):
        if item['sheet'] in columns and item['v170_column']:
            columns[item['sheet']].append(item['v170_column'])
    return {sheet: tuple(sorted(found, key=lambda column: (len(column), column))) for sheet, found in columns.items()}


def fields_digest(columns: Mapping[str, Sequence[str]]) -> str:
    """Hash the recorded field list, ``sheet!column`` in order."""
    return sha256(' '.join(f'{sheet}!{column}' for sheet, found in columns.items()
                           for column in found).encode()).hexdigest()


def capture(workbook: Path, household: python_baseline.Household, columns: Mapping[str, Sequence[str]],
            first: int, last: int) -> Record:
    """Read one recalculated workbook's saved ledger cells, rows ``first`` to ``last``, trailing blanks dropped."""
    book = load_workbook(workbook, read_only=True, data_only=True, keep_links=False)
    try:
        cells: Record = {}
        for sheet, wanted in columns.items():
            found: dict[str, list[Any]] = {column: [] for column in wanted}
            for row in book[sheet].iter_rows(min_row=first, max_row=last):
                by_column = {item.column_letter: item.value for item in row if hasattr(item, 'column_letter')}
                for column in wanted:
                    found[column].append(python_baseline.cell(by_column.get(column)))
            for values in found.values():
                while values and values[-1] is None:
                    values.pop()
            cells[sheet] = found
    finally:
        book.close()
    return {'schema': SCHEMA, 'household': household.name, 'kind': household.kind, 'key': household.key,
            'first_row': first, 'cells': cells}


def read(name: str, folder: Path | None = None) -> Record:
    """Load one stored household."""
    with gzip.open((folder or GOLDEN) / f'{name}.json.gz', 'rt', encoding='utf-8') as stream:
        return json.load(stream)


def saved(record: Mapping[str, Any]) -> dict[tuple[str, int, str], Any]:
    """Return one stored household's cells by ``(sheet, row, column)``, numbers decoded; blanks are absent."""
    first = int(record['first_row'])
    return {(sheet, first + position, column): python_baseline.uncell(value)
            for sheet, columns in record['cells'].items() for column, values in columns.items()
            for position, value in enumerate(values) if value is not None}


def write(record: Mapping[str, Any], folder: Path | None = None) -> Path:
    """Store a new household file; refuse to replace one that exists."""
    target = (folder or GOLDEN) / f'{record["household"]}.json.gz'
    if target.exists():
        raise FileExistsError(f'{target.name} exists.')
    target.parent.mkdir(parents=True, exist_ok=True)
    payload = json.dumps(record, sort_keys=True, separators=(',', ':'), allow_nan=False).encode()
    with target.open('xb') as raw, gzip.GzipFile(fileobj=raw, mode='wb', mtime=0, compresslevel=9) as stream:
        stream.write(payload)
    return target


def counts(record: Mapping[str, Any]) -> dict[str, int]:
    """Count one household file's stored cells: all of them and the numbers among them."""
    values = [value for columns in record['cells'].values() for found in columns.values() for value in found
              if value is not None]
    return {'cells': len(values), 'numbers': sum(1 for value in values if python_baseline.is_hex(value)
                                                 or type(value) is int)}


def manifest(engine_commit: str, tools_tree: str, digest: str, folder: Path | None = None) -> Record:
    """Describe the stored record: who wrote it, the field list's digest, each file's hash and counts."""
    folder = folder or GOLDEN
    entries = []
    for household in python_baseline.households():
        record = read(household.name, folder)
        entries.append({'household': household.name, 'kind': household.kind,
                        'sha256': sha256((folder / f'{household.name}.json.gz').read_bytes()).hexdigest(),
                        **counts(record)})
    return {'schema': SCHEMA, 'baseline': 'v1.7.0', 'engine_commit': engine_commit, 'tools_tree': tools_tree,
            'fields_digest': digest, 'recorded_on': {'machine': python_baseline.machine(),
                                                     'python': platform.python_version()},
            'households': entries,
            'totals': {'households': len(entries), 'cells': sum(entry['cells'] for entry in entries),
                       'numbers': sum(entry['numbers'] for entry in entries)}}


def manifest_digest(folder: Path | None = None) -> str:
    """Hash the manifest file, which names the hash of every household file."""
    return sha256(((folder or GOLDEN) / MANIFEST_FILE).read_bytes()).hexdigest()


def refusal(tools_tree: str, uncommitted: str, folder: Path) -> str | None:
    """Say why this checkout may not write the record, or ``None`` when it is the v1.7.0 tree, clean, folder empty."""
    if tools_tree != python_baseline.ENGINE_TREE:
        return (f'Record only with the v1.7.0 tree: this checkout\'s tools tree is {tools_tree}, the record\'s is '
                f'{python_baseline.ENGINE_TREE}.')
    if uncommitted:
        return 'Record from a checkout whose tools/ folder has no uncommitted change.'
    if folder.exists() and any(folder.iterdir()):
        return f'Record only into an empty folder; {folder} holds files.'
    return None


def _git(*arguments: str) -> str:
    """Return one line from git about this checkout."""
    return subprocess.run(['git', '-C', str(ROOT), *arguments], check=True, capture_output=True,
                          text=True).stdout.strip()


def main() -> None:
    """Fill a workbook folder (``--calculate``), or record every household into the empty folder (``--write``)."""
    parser = ArgumentParser(description=__doc__.split('\n\n')[0])
    parser.add_argument('--write', action='store_true', help='record all 52 households into the empty folder')
    parser.add_argument('--calculate', help='comma-separated households whose workbooks to recalculate and keep')
    parser.add_argument('--workbooks', type=Path, help='keep and reuse recalculated workbooks in this folder')
    arguments = parser.parse_args()
    refused = refusal(_git('rev-parse', 'HEAD:tools'), _git('status', '--porcelain', '--', 'tools'),
                      GOLDEN if arguments.write else Path('/nonexistent'))
    if refused:
        raise SystemExit(refused)
    every = python_baseline.households()
    if arguments.calculate:
        wanted = set(arguments.calculate.split(','))
        chosen = [household for household in every if household.name in wanted]
        if len(chosen) != len(wanted):
            raise SystemExit(f'Unknown households: {sorted(wanted - {item.name for item in chosen})}')
        for household, workbook in python_baseline.calculated(chosen, arguments.workbooks):
            print('calculated', household.name, workbook, flush=True)
        return
    if not arguments.write:
        raise SystemExit('Say --write or --calculate.')
    columns = release_fields()
    data = json.loads(REGISTRY.read_text(encoding='utf-8'))
    for household, workbook in python_baseline.calculated(every, arguments.workbooks):
        record = capture(workbook, household, columns, int(data['first_row']), int(data['last_row']))
        print('wrote', write(record).name, counts(record), flush=True)
    target = GOLDEN / MANIFEST_FILE
    target.write_text(json.dumps(manifest(_git('rev-parse', 'HEAD'), _git('rev-parse', 'HEAD:tools'),
                                          fields_digest(columns)), indent=1) + '\n')
    print('manifest', manifest_digest())


if __name__ == '__main__':
    main()
