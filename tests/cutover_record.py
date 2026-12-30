"""Collect a provisional C0 inventory without running any workbook or changing the build.

PYTHONPATH=tools:tests python tests/cutover_record.py --out /new/external/dir [--candidate FILE]

Exit 2 means evidence remains outstanding. The draft is deliberately never a freeze,
a host attestation or a successful parity check. Rerun from a clean source revision.
"""
import argparse
from hashlib import sha256
import json
from pathlib import Path
import platform
import re
import subprocess
from typing import Any
from workbook_formulas import Cell

from cutover import collect_ids, input_formatting, market_controls, navigation
from cutover import output_areas, retirement_paths, support_formulas
from cutover.audit_chain import audit_chain
from cutover.audit_map import audit_inventory
from cutover.dispositions import MOVES, compare_inventory
from cutover.documents import document_inventory
from cutover.movements import movement_manifest
from cutover.registered_modes import registered_modes
from cutover.workbook_readers import inventory_workbook
import engine_candidate_workbook as build
import parity_fields as fields

ROOT = collect_ids.ROOT
MATRIX = ('test_market_matrix_receipts', 'test_product_state_receipts', 'test_boundary_bridge')
PENDING = (
    'Attach the reviewed revision 6, amendment 7, L6 decision and B1 through B4 evidence',
    'Link the CP2 boundary and both CP3 matrix receipts to their source revisions and reviewed inputs',
    'Unskipped fixture and native 12-case parity with 1000 pairs and 33 stresses, timings and raw inputs',
    'Mac and Linux per-population result pins, exact-tree container run and unskipped Mac stage check',
    'Attach the v1.7 replay, phase inputs, K6 M2 workbook results and surviving driver review',
    'Account for each check in the cutover map before recording C0',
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
    if mode == 'paths' or not names or (mode not in ('base', 'audit') and names in (fields.FIELDS, fields.STUB_FIELDS)):
        raise ValueError(f'No distinct fields registered for {mode}')
    return {'count': len(names), 'sha256': fields.fields_digest(names)}


def verify_stage(folder: Path, stage: dict) -> None:
    """Verify each movement file against the register, including additional market entries."""
    for key in ('file', 'market_file') if 'market_file' in stage else ('file',):
        path = folder / stage[key]
        if path.parent != folder or digest(path) != stage[key + '_sha256']:
            raise ValueError(f'Movement register mismatch: {path.name}')


def movement() -> dict:
    """Preserve the original families and keep candidate-only changes separate."""
    return movement_manifest(ROOT)


def join_modes(owners: dict, modes: dict) -> None:
    """Bind the workflow commands and the kernel refusal to the actual staged check map."""
    nightly = modes['nightly']
    needed = {*nightly['kernel_tests'], modes['legacy']['paths']['test']}
    if list(nightly['suites']) != owners['nightly'] or not needed.issubset(owners['kernel']):
        raise ValueError('Unmapped nightly suite or kernel check.')
    for part, route in modes['workflow'].items():
        cases = owners['kernel'] if part == 'kernel' else owners['matrix'].get(part)
        if not cases or sum(c['count'] for c in route['commands']) != len(cases):
            raise ValueError(f'Missing command ownership for {part}.')


def readers() -> dict:
    """Locate script, source and driver sites to review before redirecting or removing dependencies."""
    labels = (
        'native_bootstrap native_random native_capture native_capture_layout native_risk native_funding_paths '
        'native_results build_captures planned_openings MarketTapeReceipt Market_Paths Funding_Paths '
        'Funding_Path_Data Risk_Trials Risk_Data Risk_Settings Path_Ledger Random_Numbers Funding_Calc Targeting_Calc '
        'AL3 AL4 AL5 AL6 BB3 AB2 BB20 Engine_LiveMarketContext Engine_MarketContext Engine_MarketReady '
        'Engine_MarketStatus Engine_ViewContext Engine_ViewStatus Engine_ViewSelector Engine_Out_Path_Ledger '
        'RunMarketRisk MarketRiskRunner reconciled_runs reconcile_current known_walk_values '
        'known_walk_values_differing known_walk_max_difference'
    ).split()
    labels.extend(f'Z{i}' for i in range(1, 12))
    canonical = {label.casefold(): label for label in labels}
    pattern = re.compile(r'\b(?:' + '|'.join(labels) + r'|Trial_\w+|Engine_Out_Market\w+|base_known_walk_\w+)\b', re.I)
    suffixes = {'.py', '.sh', '.bas', '.md', '.mjs', '.applescript', '.fragment', '.yml', '.yaml'}
    found = {}
    paths = ['tests', 'tools', 'docs/publishing.md', '.github/workflows', '.github/scripts', '.githooks']
    for name in subprocess.check_output(['git', 'ls-files', *paths], cwd=ROOT, text=True).splitlines():
        if Path(name).suffix.lower() not in suffixes and not name.startswith('.githooks/'):
            continue
        for index, line in enumerate((ROOT / name).read_text().splitlines(), 1):
            tokens = pattern.findall(line.replace('$', ''))
            for token in {canonical.get(t.casefold(), t) for t in tokens}:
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
        # Keep the blank write areas separate from their surrounding formulas.
        areas = output_areas.inventory(view)
        catalog = support_formulas.inventory(view)
        paths = retirement_paths.trace(view)
        retirement_paths.require_boundary(paths)
        inventory = inventory_workbook(view)
        inventory.update(output_areas=areas, support_formulas=catalog, retirement_paths=paths)
        inventory['input_formatting'] = input_formatting.inventory(view, baseline=True)
        inventory['appendix'] = navigation.inventory(path)
        inventory['market_inputs'] = market_controls.inventory(view, control)
        controls = {f'Z{i}': control(view.cell('Risk_Data', f'Z{i}')) for i in range(1, 12)}
    if digest(path) != before:
        raise ValueError('Candidate changed while collecting.')
    return {**identity, 'candidate_sha256': before, **inventory, 'risk_controls': controls}


def control(cell: Cell) -> dict:
    """Keep raw control values distinct from formula text and cached results."""
    return {'kind': cell.kind, 'formula': cell.formula, 'length': len(cell.formula or ''),
            'literal': None if cell.is_formula else cell.value, 'cached': cell.value if cell.is_formula else None}


def release_requirements(cases: tuple[str, ...]) -> dict:
    """Preserve both count requirements while the source of release counts changes at K9-1."""
    expected = tuple(f'{state}-{filing}' for state in ('ca', 'fl', 'tx', 'ks', 'or', 'mo')
                     for filing in ('single', 'joint'))
    if cases != expected:
        raise ValueError('The Mac release matrix must name all twelve households in order.')
    rules = {'tools/build_site.py:read_manifest': ('reconciled_runs', 'total_runs'),
             'docs/publishing.md:step-3': ('3. Update `site/release-manifest.json`', 'All 13 must match the Python values exactly')}
    rows = {}
    for key, terms in rules.items():
        path = ROOT / key.split(':')[0]
        text = path.read_text()
        if not all(term in text for term in terms):
            raise ValueError(f'Changed pre-cutover count rule at {key}')
        rows[key] = dict(status='retargeted', original_sha256=digest(path), runs=['shipped-base', *cases],
                         target='test_engine_cutover.Cutover.test_reconciled_runs_from_the_mac_evidence',
                         reason='Use matched Excel and Python release results after the legacy calculation retires.')
    return rows


def collect(out: Path, candidate: Path | None) -> int:
    """Write evidence only to a new directory outside this checkout. Never mint a pin."""
    if out.resolve().is_relative_to(ROOT):
        raise ValueError('Use a fresh output directory outside the worktree.')
    from six_state_release_matrix import CASES

    identity = source()
    checks, ids, jobs, owners = collect_ids.catalog()
    outstanding = list(PENDING)
    registration = registered_modes(ROOT)
    join_modes(owners, registration)
    schema = registration['fields']
    for name in MATRIX:
        if not any(test.startswith(name + '.') for test in ids):
            outstanding.append(f'No discovered tests for {name}')
    release = release_requirements(CASES)
    # At C0 each discovered check owns itself. Each stage must reconcile the frozen keys
    # against its new discovery, including any changes in the commands behind step IDs.
    mapping = {key: {'status': 'kept'} for key in ids.union(checks)}
    mapping.update(release)
    files = {'selector_owners.json': owners, 'registered_modes.json': registration,
             'check_map.json': {'jobs': jobs, 'checks': checks,
                                'publication_rules': sorted(release), 'mapping': mapping,
                                'planned_report_moves': MOVES, 'entry_accepted': False},
             'audit_map.json': audit_inventory(ROOT), 'audit_chain.json': audit_chain(ROOT, ids),
             'documents.json': document_inventory(ROOT),
             'readers.json': readers(), 'movement.json': movement()}
    audit = files['audit_map.json']['summary']
    print('Historical audit map', json.dumps(audit, sort_keys=True))
    if not audit['map_complete']:
        outstanding.append('Resolve historical audit count or numerical discrepancies in audit_map.json')
    if candidate:
        captured = formulas(candidate, identity)
        files['frozen_formulas.json'] = captured
        if captured['unresolved']:
            outstanding.append(f"Review {len(captured['unresolved'])} unresolved workbook references in frozen_formulas.json")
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
    parser.add_argument('--compare-map', type=Path, help='Compare check IDs and workflow commands with a prior check_map.json')
    args = parser.parse_args()
    if args.compare_map:
        if args.candidate or args.out.resolve().is_relative_to(ROOT):
            parser.error('Use a new external output directory and no candidate when comparing a command map.')
        steps, current_ids, jobs, _ = collect_ids.catalog()
        report = compare_inventory(json.loads(args.compare_map.read_text()), current_ids, steps, jobs)
        args.out.mkdir(parents=True)
        (args.out / 'command_changes.json').write_text(json.dumps(report, sort_keys=True, indent=2) + '\n')
        raise SystemExit(2 if report['changed_commands'] or report['changed_jobs'] else 0)
    raise SystemExit(collect(args.out, args.candidate))
