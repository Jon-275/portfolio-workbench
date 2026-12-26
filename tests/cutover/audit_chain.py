"""I15 links 2 and 3. Map frozen records to concrete unittest IDs without running them.

The movement inventory owns the payload hashes and the full precision index.
This map names each base-plan bridge, including the identity at S1c, and the
check that compares the engine to the final record with the moves of the policy units.
"""
from __future__ import annotations

from collections.abc import Set
from hashlib import sha256
from pathlib import Path

from cutover.movements import SNAPSHOTS, STAGES, decode, read, require

# Only the terminal section of each group has a retained record.
GROUPS = {
    'S1b': ('S1a', 'S1b'), 'S1c': ('S1c',), 'S2': ('S2',), 'S3': ('S3',),
    'S4': ('S4a', 'S4b', 'S4c'), 'OR1': ('OR1',), 'OR2': ('OR2',), 'LS': ('LS',),
}
FIRST = 'test_risk_precision_record.RecordTests.test_the_v170_records_with_the_movement_sections_are_the_record'
IDENTITY = 'test_risk_market_record.RecordTests.test_the_record_agrees_with_the_movement_file_and_the_pins'
MARKET = 'test_risk_market_record.MovementTests.test_the_s1b_market_with_the_s1c_movement_is_the_record'
# The policy movement chain starts at the stage LS record. A policy unit that lands names its own test here.
ENGINE = 'test_policy_h1_2.Movement.test_chain_is_the_engine_now'


def audit_chain(root: Path, ids: Set[str]) -> dict:
    """Fail on any unaccounted stage or absent check. An inventory confers no execution credit."""
    golden = root.resolve(strict=True) / 'tests/golden'
    expected = {'python_v170', *('python_' + stage.lower() for stage in GROUPS)}
    found = {p.name for p in golden.glob('python_*')}
    require(found == expected, f'Missing or unmapped Python audit record: {sorted(found ^ expected)}')
    retained = {name for name in SNAPSHOTS if name.startswith('python_')}
    require(retained == expected, f'Unmapped movement snapshot: {sorted(retained ^ expected)}')
    sections = tuple(section for group in GROUPS.values() for section in group)
    require(sections == STAGES, f'Unmapped or reordered movement stages: {STAGES} vs {sections}')
    manifests, stamps = {}, {}
    for name in sorted(found):
        data = read(golden / name / 'MANIFEST.json')
        stamps[name] = sha256(data).hexdigest()
        manifests[name] = decode(name, data)
    require(manifests['python_v170']['baseline'] == 'v1.7.0', 'Wrong initial audit record python_v170')
    machine = manifests['python_v170']['recorded_on']['machine']
    require(isinstance(machine, str) and bool(machine), 'Missing recording machine in python_v170')
    previous = 'python_v170'
    pairs = []
    for stage, group in GROUPS.items():
        lower = stage.lower()
        name = 'python_' + lower
        record = manifests[name]
        require(record['stage'] == stage, f'Wrong stage for {name}')
        earlier = previous.removeprefix('python_')
        method = (f'test_risk_{lower}_record.RecordTests.'
                  f'test_the_{earlier}_base_plans_with_the_{lower}_movement_are_the_record')
        link = dict(stage=stage, before=previous, after=name, sections=list(group), base_record=name)
        if stage == 'S1b':
            method = FIRST
        if stage == 'S1c':
            method = IDENTITY
            require(record['base_plans'].startswith(f'golden/{previous}:'), 'S1c must carry forward the S1b base')
            require(record['machine'] == machine, 'S1c recording machine mismatch')
            require(MARKET in ids, f'S1c market link missing {MARKET}')
            link.update(base_record=previous, market_test=MARKET, market_machine=machine,
                        market_environment={'RISK_ALL_STAGES': '1'})
        require(method in ids, f'{stage} missing {previous} to {name} test {method}')
        pairs.append(dict(link, test=method))
        previous = name
    require(previous == 'python_ls' and manifests[previous]['machine'] == machine,
            f'No reviewed latest engine link for {previous} on {machine}')
    require(ENGINE in ids, f'LS missing latest exact engine test {ENGINE}')
    return dict(pairs=pairs, manifest_sha256=stamps, entry_accepted=False,
                engine=dict(stage='LS', record=previous, test=ENGINE, machine=machine))
