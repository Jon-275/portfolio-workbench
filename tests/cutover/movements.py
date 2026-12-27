"""Bind all three E5 movement families to reviewed raw files, typed entries and source snapshots.

The adapter ports the guarded index format. verify_review checks the external originals
without importing or executing them. Repository collection needs no private paths.
"""
from __future__ import annotations

import ast
from collections import Counter
import gzip
from hashlib import sha256
import json
import math
from pathlib import Path
from typing import Any


STAGES = ('S1a', 'S1b', 'S1c', 'S2', 'S3', 'S4a', 'S4b', 'S4c', 'OR1', 'OR2', 'LS')
SNAPSHOTS = ('python_s1b', 'python_s1c', 'python_s2', 'python_s3', 'python_s4', 'python_or1',
             'python_or2', 'python_ls', 'python_v170', 'ledger_v170', 'older_layout_v170')
BOOK = 'tests/golden/expected_moves'
PRECISION = 'tests/golden/precision_moves'
CANDIDATE = 'tests/engine_expected_moves'
CONVERSION = 'tests/test_risk_conversion_grid.py'
# The guarded collector quotes the conversion record in review order, statuses first.
MOVED = {'statuses': 33, 'values shown in one rule only': 130, 'values moved': 17178, 'values': 50040,
         'displayed cent flips': 12447, 'displayed dollar flips': 3151, 'largest move in cents': 73402, 'rows': 2502}
SOURCES = {
    CONVERSION: '1a7fba80d5d40cde82974b68920314481acfe101b8d48fdb2a56def073022e2e',
    'tests/precision_moves.py': 'e01f9edd89b287eb679f6e9b6b10150a23ea1362691b64fc26693f7ba94ed27c',
    'tests/test_risk_precision_moves.py': '8ddb85f2f97ee0830e2bac9811c74b8a2e19a95402cd07424b47e93fd76b6482',
}
REVIEW = {
    'movement-preentry/census.py': '48331837c0b13f23c6b48bc242da9e955bce860aa05438eee312bc9d46469513',
    'movement-preentry/census.json': '2241eed2d33749d030820fa4f5d0efe93ba4d772044e53e2996fdaa3711e0761',
    'movement-preentry/m2.json': '6ab6930d802f113791bf355800582ca27e0dc0438cb68c55ce6e6a09324d6deb',
    'movement-guarded/index.py': '2ff2ed67cbaffb5cb3bebfbfaf5827b478ddd611e9872d51e60044847e051924',
    'movement-guarded/index.json': '5c310f3e1a6d10d9142a1a2c6ddb7f05c8b5292f9bbdeb95d3b1fdc5188ebe70',
    'native-arm-linux/sheet-samples/movement/compare.py':
        '94a4973d1cafa7f896c1efdea73e88f88c2adbec9474fb2f30f5ccf28936a7fc',
    'native-arm-linux/sheet-samples/movement/result.json':
        '8ac2fe6e6721f578a79159d35c535f85dfab7daface67cd336a189bba20d987e',
}
# Task cp5-h7-a added one file of seven entries, cp5-h7-a.json, and two lines of the README beside it, and edited the
# three files of SOURCES. Task cp5-c1 added one of eight entries, cp5-c1.json, renamed it in the README and edited
# precision_moves.py. Task cp5-h5a did the same with one of five entries, cp5-h5a.json. Task cp5-h4-1 added
# cp5-h4-1.json and named it in the README, and cp5-h4-5 did the same with cp5-h4-5.json. Task cp5-h1-1 edited
# precision_moves.py. Task cp5-m1 added cp5-m1.json with 13 audit checks and named it in the README.
# Task audit-close added audit-close.json with 25 audit checks and named it in the README.
# Task cp6-gate edited test_risk_precision_moves.py: one skip message now names its count.
# The E5 review (REVIEW) is of the 20 files before them: verify_review accepts it on that tree only.
LEAVES = 1_443_548
RAW = '9c52c01cf115d394f2dda2e9b20b1690cfcdb129ea2dee5852ccf15273a7e562'
TYPED = '9a6b001d89109e2e8e719273c41e63c9f5cd73ec206087bc5d5a68e500fa948b'
FROZEN = 'd5c05544839f92499f7bb124a4f7dca79782148f5baefa5e98708c3e669c51db'
M2_ROWS = '7bab58c504c954081d5718358e45d1812ddaeefb9e83f7f6b7c05214276b3c3b'


def require(condition: bool, reason: str) -> None:
    """Refuse a missing or unexplained movement even with Python assertions disabled."""
    if not condition:
        raise ValueError(reason)


def fingerprint(value: Any) -> str:
    """Use the review's compact JSON encoding for unordered inventories."""
    return sha256(json.dumps(value, sort_keys=True, separators=(',', ':'), allow_nan=False).encode()).hexdigest()


def commitment(path: str, data: Any) -> dict:
    """Commit each ordered container and typed scalar, including its file and full path."""
    tree = sha256()
    counts: Counter[str] = Counter()

    def visit(keys: list, item: Any) -> None:
        """Separate dictionary keys, list positions, scalar types and signed float zero."""
        kind = type(item).__name__
        counts[kind] += 1
        value = len(item) if isinstance(item, (dict, list)) else item
        if isinstance(item, float):
            require(math.isfinite(item), path)
            value = item.hex()
        raw = json.dumps([path, keys, kind, value], separators=(',', ':'), allow_nan=False).encode()
        tree.update(sha256(raw).digest())
        if isinstance(item, dict):
            for key, child in item.items():
                visit([*keys, key], child)
        elif isinstance(item, list):
            for index, child in enumerate(item):
                visit([*keys, index], child)

    visit([], data)
    return dict(leaves=counts.total() - counts['dict'] - counts['list'], types=dict(counts), digest=tree.hexdigest())


def read(path: Path, expected: str | None = None) -> bytes:
    """Reject aliases and changed data before decoding any compressed record."""
    require(path.is_file() and path.resolve() == path.absolute() and path.stat().st_nlink == 1,
            f'Missing or linked input {path}')
    data = path.read_bytes()
    if expected is not None:
        require(sha256(data).hexdigest() == expected, f'Changed input {path}')
    return data


def decode(name: str, data: bytes) -> Any:
    """Read one raw, JSON or compressed JSON record without collapsing duplicate keys."""
    def unique(pairs: list) -> dict:
        """Keep the original object order."""
        result = dict(pairs)
        require(len(result) == len(pairs), f'Duplicate key in {name}')
        return result

    def finite(text: str) -> float:
        """Reject JSON constants and overflow."""
        value = float(text)
        require(math.isfinite(value), f'Nonfinite value in {name}')
        return value

    if name.endswith('.md'):
        return data.decode('utf-8')
    raw = gzip.decompress(data) if name.endswith('.gz') else data
    return json.loads(raw, object_pairs_hook=unique, parse_float=finite, parse_constant=finite)


def inventory(root: Path, folder: str) -> dict[str, str]:
    """Include every nested file, including README, and reject empty or linked directories."""
    base = root / folder
    require(base.is_dir() and base.resolve() == base.absolute() and any(base.iterdir()), folder)
    actual = {}
    for path in sorted(base.rglob('*')):
        if path.is_dir():
            require(not path.is_symlink() and any(path.iterdir()), f'Invalid directory {path}')
        else:
            actual[path.relative_to(root).as_posix()] = sha256(read(path)).hexdigest()
    return actual


def conversion(source: bytes) -> dict:
    """Read the eight comparison movements without importing the conversion suite."""
    literal, = [stmt.value for stmt in ast.parse(source).body if isinstance(stmt, ast.Assign)
                for target in stmt.targets if isinstance(target, ast.Name) and target.id == 'MOVED']
    require(isinstance(literal, ast.Dict) and len(literal.keys) == len(MOVED), 'Duplicate or missing MOVED keys')
    values = ast.literal_eval(literal)
    require(fingerprint(values) == fingerprint(MOVED), 'P6 MOVED changed')
    return {key: values[key] for key in MOVED}


def check_stages(stages: dict, files: dict[str, str]) -> None:
    """Join every precision file and both early market sidecars to the ordered index."""
    require(tuple(stages) == STAGES, 'Precision stage order')
    expected = {}
    previous = 'S0'
    for stage, row in stages.items():
        require(row['against'] == previous, f'Predecessor of {stage}')
        early = stage in ('S1a', 'S1b')
        require(('market_file' in row) == ('market_file_sha256' in row) == early, stage)
        for key in ('file', 'market_file') if early else ('file',):
            name = stage + ('.market.json.gz' if key == 'market_file' else '.json.gz')
            require(row[key] == name, f'Unexpected {key} for {stage}')
            expected[name] = row[key + '_sha256']
        previous = stage
    require(files == expected, 'Precision payload and index disagree')


def snapshot(root: Path, name: str) -> dict:
    """Verify both the frozen manifest and every source object that it lists."""
    folder = 'tests/golden/' + name
    found = {k.removeprefix(folder + '/'): v for k, v in inventory(root, folder).items()}
    stamp = found.pop('MANIFEST.json')
    doc = decode(name, read(root / folder / 'MANIFEST.json', stamp))
    if name.endswith('_v170'):
        group, tag = ('plans', 'plan') if name == 'older_layout_v170' else ('households', 'household')
        pins = {row[tag] + '.json.gz': row['sha256'] for row in doc[group]}
        require(len(pins) == len(doc[group]), f'Duplicate {tag}')
    else:
        require(doc['stage'].lower() == name.removeprefix('python_'), name)
        pins = doc['files']
    require(found == pins, f'Frozen source mismatch {name}')
    return dict(manifest_sha256=stamp, files=len(pins))


def check_pins(raw: dict, frozen: dict, commitments: dict) -> None:
    """Reject an altered membership, original source or typed entry, even at the same counts."""
    require(len(raw) == 27 and fingerprint(raw) == RAW, 'Movement file inventory')
    require(fingerprint(frozen) == FROZEN, 'Frozen manifests')
    require(len(commitments) == 28 and sum(row['leaves'] for row in commitments.values()) == LEAVES
            and fingerprint(commitments) == TYPED, 'Typed movement entries')


def verify_review(production_review: Path) -> None:
    """Independently bind the approved constants to external evidence without executing any of it."""
    folder = production_review.resolve(strict=True)
    data = {name: read(folder / name, pin) for name, pin in REVIEW.items()}
    old = decode('index.json', data['movement-guarded/index.json'])
    result = decode('result.json', data['native-arm-linux/sheet-samples/movement/result.json'])
    current = result['movement']
    require(result['previous_sha256'] == REVIEW['movement-guarded/index.json']
            and result['entry_accepted'] is current['entry_accepted'] is False, 'Wrong review')
    require(fingerprint(current) == fingerprint(dict(old, sha=current['sha'], tree=current['tree'])), 'Review drift')
    check_pins(current['files'], current['frozen'], current['commitments'])
    require(current['all_entries'] == TYPED and current['p6']['file_sha256'] == SOURCES[CONVERSION]
            and commitment('P6 MOVED', MOVED) == current['commitments']['P6 MOVED'], 'Review comparison pin')
    original = decode('m2.json', data['movement-preentry/m2.json'])
    rows = [[x['case'], x['year'], 'BP' + str(x['row']), x['cause'], x['v170_bp']] for x in original['years']]
    require(fingerprint(rows) == M2_ROWS, 'Review M2 mismatch')


def movement_manifest(root: Path) -> dict:
    """Collect a portable E5 inventory with no live execution or entry approval."""
    root = root.resolve(strict=True)
    sources = {name: read(root / name, pin) for name, pin in SOURCES.items()}
    moved = conversion(sources[CONVERSION])
    raw = {key: value for folder in (BOOK, PRECISION, CANDIDATE)
           for key, value in inventory(root, folder).items()}
    require(fingerprint(raw) == RAW, 'Movement file change requires review')
    golden = root / 'tests/golden'
    folders = {p.name for p in golden.iterdir() if p.name.startswith('python_') or (p / 'MANIFEST.json').is_file()}
    require(folders == set(SNAPSHOTS), 'Unexpected source snapshot inventory')
    frozen = {name: snapshot(root, name) for name in SNAPSHOTS}
    manifests = {f'tests/golden/{name}/MANIFEST.json': row['manifest_sha256'] for name, row in frozen.items()}
    commitments = {}
    retained = {}
    for name, stamp in sorted(raw.items()):
        doc = decode(name, read(root / name, stamp))
        commitments[name] = commitment(name, doc)
        if not name.endswith('.gz'):
            retained[name] = doc
    commitments['P6 MOVED'] = commitment('P6 MOVED', moved)
    check_pins(raw, frozen, commitments)
    index = PRECISION + '/MOVES.json'
    stages = retained[index]['stages']
    check_stages(stages, {k.removeprefix(PRECISION + '/'): v for k, v in raw.items()
                          if k.startswith(PRECISION + '/') and k != index})
    candidate = retained[CANDIDATE + '/k6-m2.json']
    require(fingerprint(candidate['moves']) == M2_ROWS and all(
        stamp == frozen[key]['manifest_sha256'] for key, stamp in candidate['manifest_sha256'].items()), 'M2 drift')
    moves = {stage: {group: entry['moved_by_plan'] for group, entry in detail.items()
                     if isinstance(entry, dict) and 'moved_by_plan' in entry}
             for stage, detail in stages.items()}
    return dict(files={**raw, **manifests}, movement_files=raw, source_sha256=dict(SOURCES), frozen=frozen,
                commitments=commitments, all_entries=TYPED, leaves=LEAVES, comparison_moved=moved,
                entry_accepted=False, precision_by_plan=moves,
                stage_sha256={k: sha256(json.dumps(v, sort_keys=True).encode()).hexdigest() for k, v in stages.items()},
                stage_files={k: {tag: v[tag] for tag in ('file', 'market_file') if tag in v} for k, v in stages.items()},
                case_counts={name: doc['counts'] for name, doc in retained.items() if name.startswith(BOOK + '/')
                             and name.endswith('.json')},
                candidate=dict(count=len(candidate['moves']), reasons=dict(Counter(x[3] for x in candidate['moves'])),
                               rows_sha256=M2_ROWS), review_sha256=dict(REVIEW))
