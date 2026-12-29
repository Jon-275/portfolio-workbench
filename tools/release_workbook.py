"""Pin the approved release workbook and its runner mode."""

from __future__ import annotations

import ast
import json
import re
import subprocess
from collections.abc import Sequence
from dataclasses import dataclass
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from typing import TYPE_CHECKING


if TYPE_CHECKING:
    from build_site import MacRelease, MacRun


@dataclass(frozen=True, slots=True)
class EngineReleaseReceipt:
    """Keep the engine release separate from every historical preflight mode."""

    version: str


@dataclass(frozen=True, slots=True)
class ReleaseWorkbookReceipt:
    """Bind an approved workbook to its reviewed runner mode.

    The release ships with empty market results (R1), so there is no saved run to pin.
    """

    state_policy_preflight: bool
    multi_state_preflight: bool = False
    state_filing_preflight: bool = False
    state_catalog_preflight: bool = False

    def __post_init__(self) -> None:
        """Allow only one state-specific runner per exact release."""
        if sum((self.state_policy_preflight, self.multi_state_preflight, self.state_filing_preflight,
                self.state_catalog_preflight)) > 1:
            raise ValueError('Select only one workbook runner for this release.')


APPROVED_WORKBOOKS = {
    '760b3e5eb7d650f98df2b486fe3699ec841157d6112d4deb73774fa4d3efabd6': EngineReleaseReceipt('v1.8.0'),
    # The release: the plain six-state engine (model_plan --test-ordered-state-catalog-runtime) packaged
    # by build_model.sh with the state catalog runner and empty market results (R1).
    '046192e0e7a4588b45033f08ae8094f4ab03b68bd5fdc6f761c8df63b9842495': ReleaseWorkbookReceipt(
        False, state_catalog_preflight=True,
    ),
}


def approved_workbook_receipt(path: str | Path) -> ReleaseWorkbookReceipt | EngineReleaseReceipt:
    """Select the receipt from the package hash rather than editable schema markers."""
    digest = sha256(Path(path).read_bytes()).hexdigest()
    receipt = APPROVED_WORKBOOKS.get(digest)
    if receipt is None:
        raise ValueError('The release workbook differs from the approved synthetic artifact.')
    return receipt


# The reviewed receipt remains private. Hosted jobs can check the resulting
# published digest without rerunning the owner's Mac or rebuilding the example.
WORKBOOK = 'workbook/portfolioworkbench-model.xlsm'
APPROVAL = 'tools/release_workbook.py'
MANIFEST = 'site/release-manifest.json'
RELEASE_ARTIFACTS = {
    WORKBOOK: 'workbook',
    APPROVAL: 'approval',
    MANIFEST: 'manifest',
    'docs/examples/retirement-plan-example.pdf': 'report',
    'docs/images/summary.png': 'report',
    'docs/images/market-risk.png': 'report',
    'docs/images/input-decisions.png': 'report',
    'CHANGELOG.md': 'changelog',
    'docs/releases/v1.8.0.md': 'record',
    'docs/development/v1.8.0-mac-qualification.md': 'record',
    'docs/development/v1.8.0-mac-release-evidence.json': 'record',
    'docs/development/v1.8.0-mac-release-spec.json': 'record',
}

# The owner's decisions of 29 December 2026 for v1.8.0. Three tests still described an older workbook, and a build is one
# byte larger on x86-64 than its size limit, and two GitHub jobs need more time than they had. The qualified workbook stays,
# and the source commit differs from its commit in exactly these files: the tests, the limits and their record, and this
# check with its tests and guide. Each has the Git blob that was reviewed. This file cannot name its own. No other release has an entry.
CORRECTIONS: dict[str, dict[str, str | None]] = {
    '1c8c13cf8d26b20acb49502cc40f4beac5f88f21': {
        '.github/workflows/workbook-checks.yml': '906f883ba927a172bda0ca4fbc050d06c15eebd1',
        'docs/decisions/engine-architecture.md': '16098bc492938bc3379704739db43248e3008827',
        'tests/README.md': 'bfccb5981854f830c7af0a79a15b328bd24cb1f0',
        'tests/ci_job_local.py': '0ee05ab386feccca1f86233001c3bb1db0424a67',
        'tests/model_acceptance.py': 'd77778bcc7ae4246a4a7732fd7e2cbf4c24669ad',
        'tests/test_audit_cases.py': '68bc1261251584a11eb793310bbecb5f2bc4abf2',
        'tests/test_cutover_phase_3.py': '4f2091e5c3603ef8be7813179a58e6468db9a809',
        'tests/test_rc_identity.py': '04ffe8803d2af65e06b8fd791ced121525d6ff24',
        'tests/test_release_workbook.py': '7e9186d7611d4b96e8367608b8e26f81fc9d106b',
        'tests/test_workbook_ci_scope.py': '9f280531ce9dc414d444a1d3a68f5a8c58318dc8',
        'tests/workbook_budget.json': '895a63571e2ea14e307b98bff984622907a9fc87',
        APPROVAL: None,
    },
}


def artifact_kind(name: str) -> str | None:
    """Classify exact release paths, including in the historical replay."""
    return RELEASE_ARTIFACTS.get(name)


def verify_stamp(data: bytes, source: dict) -> dict:
    """Compare the literal stamp with the Mac source already reviewed in base.json."""
    from openpyxl import load_workbook

    if sha256(data).hexdigest() != source.get('sha256'):
        raise ValueError('Release workbook differs from the Mac receipt.')
    book = load_workbook(BytesIO(data), read_only=True, keep_links=False)
    try:
        cell = book['Engine_State']['B12']
        if cell.data_type != 's':
            raise ValueError('The build stamp must be literal text.')
        stamp = json.loads(cell.value)
    finally:
        book.close()
    if (not isinstance(stamp, dict) or stamp != source.get('stamp')
            or type(stamp.get('schema')) is not int or stamp['schema'] != 1
            or stamp.get('status') != 'owner Mac'
            or not all(re.fullmatch('[0-9a-f]{40}', str(stamp.get(k))) for k in ('commit', 'tree'))):
        raise ValueError('The workbook needs the reviewed Mac stamp and build identity.')
    key = stamp.get('host_key')
    if (not isinstance(key, dict) or key.get('machine') != 'arm64'
            or set(key) != {'machine', 'python', 'macos', 'build'}
            or not all(isinstance(value, str) and value.strip() for value in key.values())):
        raise ValueError('Incomplete owner Mac identity.')
    return stamp


def read_git(root: Path, *args: str) -> bytes:
    """Read committed objects without checking out the release or executing its code."""
    try:
        return subprocess.check_output(['git', *args], cwd=root, stderr=subprocess.PIPE)
    except subprocess.CalledProcessError as error:
        raise ValueError(f'Cannot verify release history: {args}') from error


def require_no_build_records(root: Path) -> None:
    """Keep all four v1.8 records outside the build commit so the artifact commit can add them."""
    records = [name for name, kind in RELEASE_ARTIFACTS.items() if kind == 'record']
    present = read_git(root, 'ls-tree', '-r', '--name-only', 'HEAD', '--', *records)
    if present:
        raise ValueError('Keep drafts outside Git before the artifact commit: ' + ', '.join(present.decode().splitlines()))


def check_delta(root: Path, start: str, end: str, expected: set[str]) -> None:
    """Require exact paths, statuses and regular file modes on each side of the manifest."""
    read_git(root, 'merge-base', '--is-ancestor', start, end)
    raw = read_git(root, 'diff', '--raw', '--no-renames', '-z', start, end, '--').split(b'\0')
    paths = set()
    for header, name in zip(raw[:-1:2], raw[1::2], strict=True):
        old, mode, _, _, status = header.split()
        path = name.decode()
        required = (b':000000', b'A') if artifact_kind(path) == 'record' else (b':100644', b'M')
        if path not in expected or (old, status) != required or mode != b'100644':
            raise ValueError(f'Unexpected release change: {path}')
        paths.add(path)
    if paths != expected:
        raise ValueError(f'Missing release artifacts: {sorted(expected - paths)}')


def check_source(root: Path, build: str, source: str) -> tuple[str, frozenset[str]]:
    """Check every change from the build to the source commit. Return the artifact commit and the corrections after it.

    The changes are the release files, no more and no less, and the source commit is the artifact commit. If corrections
    are named for the commit that wrote the workbook, that one is the artifact commit, and all of them must follow it.
    """
    artifact = read_git(root, 'log', '-1', '--format=%H', source, '--', WORKBOOK).decode().strip()
    corrected = CORRECTIONS.get(artifact, {})
    if not corrected or read_git(root, 'rev-parse', source).decode().strip() == artifact:
        check_delta(root, build, source, set(RELEASE_ARTIFACTS) - {MANIFEST})
        return source, frozenset()
    check_delta(root, build, artifact, set(RELEASE_ARTIFACTS) - {MANIFEST})
    check_delta(root, artifact, source, set(corrected))
    for name, blob in corrected.items():
        if blob and read_git(root, 'rev-parse', f'{source}:{name}').decode().strip() != blob:
            raise ValueError(f'Another correction than the reviewed one: {name}')
    return artifact, frozenset(corrected)


def validate_artifacts(root: Path, release: str, receipt: bytes, receipt_sha256: str) -> dict:
    """Compare committed artifacts with the separately reviewed Mac qualification receipt."""
    from release_manifest_diff import validate_manifest
    from release_text_diff import _registry, validate_approval, validate_changelog

    if sha256(receipt).hexdigest() != receipt_sha256:
        raise ValueError('Mac qualification receipt differs from the reviewed digest.')
    record = json.loads(receipt)
    opening = record['first_open']
    if (record['positions'] != 58_968 or record['differences'] != 0 or not record['excel_build']
            or opening['base'] != 'current' or opening['market'] != 'none' or opening['equal'] is not True
            or not opening['stored'] or opening['stored'] != opening['live']):
        raise ValueError('Incomplete Mac qualification receipt.')
    if not re.fullmatch('[0-9a-f]{40}', release):
        raise ValueError('Supply the full release commit.')

    def read(commit: str, path: str) -> bytes:
        """Read the exact file, without filters or working copy changes."""
        return read_git(root, 'cat-file', 'blob', f'{commit}:{path}')

    data = read(release, WORKBOOK)
    source = record['source']
    stamp = verify_stamp(data, source)
    build = stamp['commit']
    if read_git(root, 'rev-parse', build + '^{tree}').decode().strip() != stamp['tree']:
        raise ValueError('Stamped build tree differs from its commit.')
    read_git(root, 'merge-base', '--is-ancestor', build, release)

    manifest = read(release, MANIFEST)
    public = json.loads(manifest)
    staged = public['source_commit']
    if not isinstance(staged, str) or not re.fullmatch('[0-9a-f]{40}', staged):
        raise ValueError('Expected a full source commit.')
    artifact, _ = check_source(root, build, staged)
    check_delta(root, staged, release, {MANIFEST})
    digest = source['sha256']
    validate_approval(read(build, APPROVAL), read(artifact, APPROVAL), digest)

    def approvals(commit: str) -> tuple[set[str], int]:
        """Return the approved workbooks and how often the code names their registry."""
        text = read(commit, APPROVAL)
        return _registry(text, digest)[0], sum(
            isinstance(node, ast.Name) and node.id == 'APPROVED_WORKBOOKS' for node in ast.walk(ast.parse(text)))

    if approvals(staged) != approvals(artifact):
        raise ValueError('A correction may not change the approved workbooks.')
    validate_changelog(read(build, 'CHANGELOG.md'), read(staged, 'CHANGELOG.md'))
    assets = {}
    for name, kind in RELEASE_ARTIFACTS.items():
        if kind == 'report':
            assets[name] = read(staged, name)
        elif kind == 'record':
            body = read(staged, name)
            if digest.encode() not in body or (name.endswith('.json') and json.loads(body)['candidate_sha256'] != digest):
                raise ValueError(f'Expected new release evidence naming the workbook: {name}')
    validate_manifest(read(build, MANIFEST), manifest, digest, assets)
    for section, path in (('downloads', 'LICENSE'), ('previews', 'docs/images/social-preview.png')):
        name = 'LICENSE.txt' if path == 'LICENSE' else Path(path).name
        if public[section][name] != sha256(read(staged, path)).hexdigest():
            raise ValueError(f'Incorrect manifest digest for {path}')
    if public['compatibility']['mac']['evidence']['excel_build'] != record['excel_build']:
        raise ValueError('Manifest Excel build differs from the Mac receipt.')
    return dict(source=source, manifest=manifest)


def validate_release(root: Path, release: str, receipt: bytes, receipt_sha256: str,
                     reviewed: MacRelease, rows: Sequence[MacRun]) -> str:
    """Match the two committed transitions to the independently reviewed Mac sessions."""
    from build_site import MacIdentity, verify_mac_runs

    checked = validate_artifacts(root, release, receipt, receipt_sha256)
    verify_mac_runs(checked['manifest'], release=reviewed, rows=rows)
    source = checked['source']
    stamp = source['stamp']
    host = json.dumps(stamp['host_key'], sort_keys=True, separators=(',', ':')).encode()
    identity = MacIdentity(stamp['commit'], stamp['tree'], source['sha256'], sha256(host).hexdigest())
    if reviewed.identity != identity:
        raise ValueError('Mac sessions and shipped workbook do not share the reviewed build.')
    return source['sha256']
