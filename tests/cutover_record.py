"""Collect a provisional C0 inventory without running any workbook or changing the build.

PYTHONPATH=tools:tests python tests/cutover_record.py --out /new/external/dir [--candidate FILE]

Exit 2 means evidence remains outstanding. The draft is deliberately never a freeze,
a host attestation or a successful parity check. Rerun from a clean source revision.
"""
import argparse
import ast
from hashlib import sha256
import json
from pathlib import Path
import platform
import re
import subprocess
from typing import Any
from workbook_formulas import Cell

from cutover import collect_ids
import engine_candidate_workbook as build
from nightly_parity import REGISTRY
import parity_fields as fields

ROOT = collect_ids.ROOT
GOLDEN = ROOT / 'tests/golden'
MATRIX = ('test_market_matrix_receipts', 'test_product_state_receipts', 'test_boundary_bridge')
SPECIAL = ('full', 'conversion', 'draws', 'exact', 'words', 'record')
MODES = ('facts', 'quote', 'policy', 'legal', 'funding', 'table', 'base', 'audit', 'paths', *SPECIAL)
PENDING = (
    'Independent revision 6 confirmation (B1-B4) and L6 market context ruling',
    'CP2 boundary and both CP3 matrix receipts on this tree, including failures and recovery',
    'Unskipped fixture and native 12-case parity with 1000 pairs and 33 stresses, timings and raw inputs',
    'Mac and Linux per-population result pins, exact-tree container run and unskipped Mac stage check',
    'Audit v1.7 replay, phase inputs, K6 M2 movements and surviving driver review',
    'Review the draft check map and prove recovery before recording C0',
)


def digest(path: Path) -> str:
    """Digest a source or evidence file without normalizing line endings."""
    return sha256(path.read_bytes()).hexdigest()


def source() -> dict:
    """Bind local evidence to the exact clean revision and product input tree."""
    def git(*args: str) -> str:
        """Read local git state only."""
        return subprocess.check_output(['git', *args], cwd=ROOT, text=True).strip()
    if git('status', '--porcelain', '--untracked-files=all'):
        raise ValueError('Collect C0 evidence from a clean worktree.')
    return {'commit': git('rev-parse', 'HEAD'), 'tree': git('rev-parse', 'HEAD^{tree}'),
            'builder_sha256': build.tree_hash()}


def literal(file: str, name: str) -> Any:
    """Read the named source pin without running any test or accepting a dynamic replacement."""
    tree = ast.parse((ROOT / 'tests' / file).read_text())
    value, = [node.value for node in tree.body if isinstance(node, ast.Assign)
              for target in node.targets if isinstance(target, ast.Name) and target.id == name]
    return ast.literal_eval(value)


def reconcile(original: set[str], mapping: dict, current: set[str]) -> None:
    """Verify I12 coverage of the original IDs, including the reason for each retirement."""
    if original != set(mapping):
        raise ValueError(f'Missing or extra checks: {sorted(original ^ set(mapping))}')
    for key, entry in mapping.items():
        status = entry['status']
        target = key if status == 'kept' else entry.get('target')
        if status not in ('kept', 'retargeted', 'retired') or target not in current:
            raise ValueError(f'{key}: missing check or invalid disposition')
        if status == 'retired' and (target == key or not entry.get('reason', '').strip()):
            raise ValueError(f'{key}: missing replacement or retirement reason')


def mode_digest(mode: str, names: tuple[str, ...]) -> dict:
    """Refuse to give an unimplemented parity mode a plausible field digest."""
    if not names or (mode not in ('base', 'audit', 'paths') and names in (fields.FIELDS, fields.STUB_FIELDS)):
        raise ValueError(f'No distinct fields registered for {mode}')
    return {'count': len(names), 'sha256': fields.fields_digest(names)}


def verify_stage(folder: Path, stage: dict) -> None:
    """Verify each movement file against the register, including additional market entries."""
    for key in ('file', 'market_file') if 'market_file' in stage else ('file',):
        path = folder / stage[key]
        if path.parent != folder or digest(path) != stage[key + '_sha256']:
            raise ValueError(f'Movement register mismatch: {path.name}')


def movement() -> dict:
    """Inventory all pre-existing movement records and the P6 comparison pin."""
    folder = GOLDEN / 'precision_moves'
    stages = json.loads((folder / 'MOVES.json').read_text())['stages']
    expected = 'S1a S1b S1c S2 S3 S4a S4b S4c OR1 OR2 LS'.split()
    if list(stages) != expected:
        raise ValueError('Reconcile the precision movement chain before collecting a baseline.')
    for stage in stages.values():
        verify_stage(folder, stage)
    files = [*GOLDEN.glob('expected_moves/*.json'), *folder.glob('*json*'), *GOLDEN.glob('python_*/MANIFEST.json')]
    return {'files': {str(file.relative_to(ROOT)): digest(file) for file in files},
            'stage_sha256': {k: sha256(json.dumps(v, sort_keys=True).encode()).hexdigest() for k, v in stages.items()},
            'comparison_moved': literal('test_risk_conversion_grid.py', 'MOVED')}


def readers() -> dict:
    """Locate script, source and driver sites to review before redirecting or removing dependencies."""
    pattern = re.compile(r'\b(native_bootstrap|native_random|Market_Paths|Trial_\w+|Funding_Calc|Targeting_Calc|'
                         r'BB3|Engine_LiveMarketContext|Engine_MarketContext|reconciled_runs|known_walk_values)\b')
    found = {}
    for name in subprocess.check_output(['git', 'ls-files', 'tests', 'tools', 'docs/publishing.md'],
                                        cwd=ROOT, text=True).splitlines():
        if Path(name).suffix not in ('.py', '.sh', '.bas', '.md', '.mjs'):
            continue
        for index, line in enumerate((ROOT / name).read_text().splitlines(), 1):
            for token in set(pattern.findall(line)):
                found.setdefault(token, {}).setdefault(name, []).append(index)
    return found


def formulas(path: Path, identity: dict) -> dict:
    """Check candidate provenance and retain formula text and market metadata for review."""
    from engine_market_layout import names
    from package_macro import verify_engine_candidate
    from workbook_formulas import FormulaView

    before = digest(path)
    if path.with_name(build.HASH_FILE).read_text().strip() != identity['builder_sha256']:
        raise ValueError('Candidate build hash differs from this tree.')
    verify_engine_candidate(path)
    with FormulaView(path) as view:
        for key, target in names(view).items():
            if view.names.get(key, '').replace("'", '') != target:
                raise ValueError(f'Market binding differs at {key}')
        cells = {f'{sheet}!{address}': cell.formula for sheet in view.sheetnames
                 for address, cell in view.sheet(sheet).items() if cell.is_formula}
        controls = {f'Z{i}': control(view.cell('Risk_Data', f'Z{i}')) for i in range(1, 12)}
    if digest(path) != before:
        raise ValueError('Candidate changed while collecting.')
    return {**identity, 'candidate_sha256': before, 'formulas': cells, 'risk_controls': controls}


def control(cell: Cell) -> dict:
    """Keep raw control values distinct from formula text and cached results."""
    return {'kind': cell.kind, 'formula': cell.formula, 'length': len(cell.formula or ''),
            'literal': None if cell.is_formula else cell.value}


def collect(out: Path, candidate: Path | None) -> int:
    """Write evidence only to a new directory outside this checkout. Never mint a pin."""
    if out.resolve().is_relative_to(ROOT):
        raise ValueError('Use a fresh output directory outside the worktree.')
    identity = source()
    checks, ids, jobs = collect_ids.inventory()
    outstanding = list(PENDING)
    red = literal('test_engine_kernel_parity.py', 'RED_MODES')
    if red:
        outstanding.append(f'Remaining RED_MODES: {red}')
    for name in MATRIX:
        if not any(test.startswith(name + '.') for test in ids):
            outstanding.append(f'No discovered tests for {name}')
    for job in ('engine_market_calc', 'engine_conversion_calc'):
        if job not in jobs:
            outstanding.append(f'No workflow job {job}')
    for suite in REGISTRY:
        if suite.run is None or suite.known_failures:
            outstanding.append(f'Nightly adapter absent or still red: {suite.id}')
    schema = {'written_view': mode_digest('written_view', fields.LEDGER_FIELDS),
              'walk': mode_digest('walk', fields.WALK_FIELDS)}
    for mode in MODES:
        try:
            schema[mode] = mode_digest(mode, fields.mode_fields(mode))
        except ValueError as exc:
            outstanding.append(str(exc))
    files = {'check_map.json': {'jobs': jobs, 'checks': checks,
                                'mapping': {key: {'status': 'pending'} for key in ids.union(checks)}},
             'readers.json': readers(), 'movement.json': movement()}
    if candidate:
        files['frozen_formulas.json'] = formulas(candidate, identity)
    else:
        outstanding.append('No candidate supplied for formula inventory')
    if identity != source():
        raise ValueError('Source changed during collection.')
    out.mkdir(parents=True)
    (out / 'c0_test_ids.txt').write_text(''.join(f'{key}\n' for key in sorted(ids)))
    for name, data in files.items():
        (out / name).write_text(json.dumps(data, sort_keys=True, indent=2, allow_nan=False) + '\n')
    manifest = {**identity, 'status': 'preflight only', 'outstanding': outstanding,
                'host': [platform.system(), platform.machine(), platform.python_version()],
                'fields': schema, 'tests_and_scripts': len(ids), 'check_entries': len(checks),
                'excluded': {'hostmath': 'Host math probes, not engine outputs'},
                'sha256': {f.name: digest(f) for f in out.iterdir()}}
    (out / 'preflight.json').write_text(json.dumps(manifest, sort_keys=True, indent=2) + '\n')
    print(*outstanding, sep='\n')
    return 2


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--out', type=Path, required=True)
    parser.add_argument('--candidate', type=Path)
    args = parser.parse_args()
    raise SystemExit(collect(args.out, args.candidate))
