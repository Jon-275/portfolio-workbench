"""K9 release evidence on synthetic files and an isolated local history."""
from __future__ import annotations

from dataclasses import replace
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch as patched

from openpyxl import Workbook

import build_site as site
from cutover.check_site_runs import synthetic_rows
from release_workbook import CORRECTIONS, validate_artifacts, validate_release, verify_stamp

ROOT = Path(__file__).resolve().parents[1]
APPROVAL = 'tools/release_workbook.py'
MANIFEST = 'site/release-manifest.json'
BOOK = 'workbook/portfolioworkbench-model.xlsm'
PDF = 'docs/examples/retirement-plan-example.pdf'
HOST = dict(machine='arm64', macos='26', build='25G342', python='3.12.0')


def git(root: Path, *args: str, stdin: bytes = b'') -> str:
    """Keep all commits and objects inside the fixture."""
    return subprocess.check_output(['git', '-c', 'user.name=Fixture', '-c', 'user.email=test@example.invalid',
                                    '-c', 'commit.gpgsign=false', *args], cwd=root, input=stdin).decode().strip()


def commit(root: Path, files: dict[str, bytes]) -> str:
    """Add one revision of an entirely fictional release."""
    for name, data in files.items():
        target = root / name
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(data)
    git(root, 'add', '.')
    git(root, 'commit', '-qm', 'Fixture')
    return git(root, 'rev-parse', 'HEAD')


def workbook(stamp: dict) -> bytes:
    """Create only the engine state sheet needed by the release reader."""
    book = Workbook()
    book.active.title = 'Engine_State'
    book.active['B12'] = json.dumps(stamp)
    stream = BytesIO()
    book.save(stream)
    return stream.getvalue()


class ReleaseArtifacts(TestCase):
    """The release may add reviewed deliverables after freezing its source."""

    def test_shipped_stamp_is_the_mac(self) -> None:
        """Only the Mac identified in the reviewed evidence can supply release values."""
        stamp = dict(schema=1, host_key=HOST, commit='1' * 40, tree='2' * 40, status='owner Mac')
        data = workbook(stamp)
        source = dict(stamp=stamp, sha256=sha256(data).hexdigest())
        self.assertEqual(verify_stamp(data, source), stamp)
        for patch in (dict(status='not for release'), dict(host_key=HOST | {'machine': 'aarch64'}),
                      dict(commit='HEAD'), dict(tree=''), dict(host_key={'machine': 'arm64'})):
            other = workbook(stamp | patch)
            with self.subTest(patch=patch), self.assertRaises(ValueError):
                verify_stamp(other, dict(stamp=stamp | patch, sha256=sha256(other).hexdigest()))
        with self.assertRaises(ValueError):
            verify_stamp(data, source | dict(stamp=stamp | dict(host_key=HOST | {'build': 'other'})))

    def test_release_artifacts_allow_list(self) -> None:
        """Exercise every supported artifact together, then introduce a single change per child."""
        with TemporaryDirectory(dir=ROOT.parent) as folder:
            root = Path(folder)
            git(root, 'init', '-q')
            old = json.loads((ROOT / MANIFEST).read_bytes())
            old['version'] = 'v1.7.0'
            old['compatibility']['mac']['evidence'].update(reconciled_runs=12, total_runs=12)
            code = b'APPROVED_WORKBOOKS = {\n}\n'
            original = {name: b'prior' for name in [PDF, 'docs/images/input-decisions.png',
                                                    'docs/images/summary.png', 'docs/images/market-risk.png']}
            original.update({'LICENSE': b'license', 'docs/images/social-preview.png': b'social',
                             'tests/test_old.py': b'test'})
            old['downloads']['LICENSE.txt'] = sha256(b'license').hexdigest()
            old['previews']['social-preview.png'] = sha256(b'social').hexdigest()
            log = b'# Changelog\n\n## 1.7.0 - 2026-12-13\n\nPrior release.\n'
            build = commit(root, original | {APPROVAL: code, MANIFEST: json.dumps(old).encode(), BOOK: b'previous',
                                  'CHANGELOG.md': log})
            tree = git(root, 'rev-parse', 'HEAD^{tree}')
            stamp = dict(schema=1, host_key=HOST, commit=build, tree=tree, status='owner Mac')
            data = workbook(stamp)
            digest = sha256(data).hexdigest()
            source = dict(stamp=stamp, sha256=digest, modules={'module': '3' * 64})
            receipt = json.dumps(dict(source=source, positions=58_968, differences=0,
                                      excel_build='16.118', first_open=dict(base='current', market='none',
                                      equal=True, live=['inputs'], stored=['inputs']))).encode()
            pin = sha256(receipt).hexdigest()
            old.update(version='v1.8.0', source_commit=build)
            old['compatibility']['mac']['evidence'].update(reconciled_runs=13, total_runs=13, excel_build='16.118')
            old['downloads']['portfolioworkbench-model.xlsm'] = digest
            files = {BOOK: data, PDF: b'example report', 'docs/releases/v1.8.0.md': digest.encode(),
                     'docs/development/v1.8.0-mac-qualification.md': digest.encode(),
                     APPROVAL: code[:-2] + f"    '{digest}': EngineReleaseReceipt('v1.8.0'),\n}}\n".encode(),
                     'CHANGELOG.md': log.replace(b'## 1.7', b'## 1.8.0 - 2026-12-22\n\nExample.\n\n## 1.7')}
            old['downloads'][Path(PDF).name] = sha256(files[PDF]).hexdigest()
            for name in ('summary.png', 'market-risk.png', 'input-decisions.png'):
                files['docs/images/' + name] = name.encode()
                old['previews'][name] = sha256(name.encode()).hexdigest()
            for name in ('evidence', 'spec'):
                files[f'docs/development/v1.8.0-mac-release-{name}.json'] = json.dumps(
                    {'candidate_sha256': digest}).encode()
            source_commit = commit(root, files)
            old.update(source_commit=source_commit)
            files[MANIFEST] = json.dumps(old).encode()
            release = commit(root, {MANIFEST: files[MANIFEST]})
            host = sha256(json.dumps(HOST, sort_keys=True, separators=(',', ':')).encode()).hexdigest()
            identity = site.MacIdentity(build, tree, digest, host)
            rows = synthetic_rows(identity)
            mac = old['compatibility']['mac']['evidence']
            review = site.MacRelease(source_commit, old['guides_revision'], identity,
                                     {k: mac[k] for k in site.MAC_FIELDS}, site.mac_run_digest(rows))
            self.assertEqual(validate_release(root, release, receipt, pin, review, rows), digest)
            other = replace(identity, host_sha256='0' * 64)
            changed_rows = synthetic_rows(other)
            changed_review = replace(review, identity=other, rows_sha256=site.mac_run_digest(changed_rows))
            with self.assertRaisesRegex(ValueError, 'reviewed build'):
                validate_release(root, release, receipt, pin, changed_review, changed_rows)
            with self.assertRaises(ValueError):
                validate_artifacts(root, source_commit, receipt, pin)
            with self.assertRaisesRegex(ValueError, 'receipt'):
                validate_artifacts(root, release, receipt + b' ', pin)
            for path, replacement in (
                ('tools/extra.py', b'change'), ('tests/test_extra.py', b'change'),
                (APPROVAL, files[APPROVAL] + b'print(1)\n'), (BOOK, data + b'changed'),
                (MANIFEST, json.dumps(old | {'unknown': 'value'}).encode()), (PDF, b'draft'),
                ('docs/releases/v1.8.0.md', b'missing digest'),
                ('CHANGELOG.md', files['CHANGELOG.md'].replace(b'Prior', b'Revised')),
            ):
                git(root, 'checkout', '-q', '--detach', source_commit)
                if path == MANIFEST:
                    changed = commit(root, {path: replacement})
                else:
                    revised = commit(root, {path: replacement})
                    changed = commit(root, {MANIFEST: json.dumps(old | {'source_commit': revised}).encode()})
                with self.subTest(path=path), self.assertRaises(ValueError):
                    validate_artifacts(root, changed, receipt, pin)
            # The corrections named for exactly this artifact commit pass. The approved workbooks stay as they were.
            names = {APPROVAL: None, 'tests/test_old.py': git(root, 'hash-object', '--stdin', stdin=b'corrected')}
            for code_, message in ((files[APPROVAL] + b'print(1)\n', ''),
                                   (files[APPROVAL].replace(b'{\n', b"{\n    '" + b'5' * 64 + b"': ReleaseWorkbookReceipt("
                                                            b'False, state_catalog_preflight=True),\n'), 'approved workbooks'),
                                   (files[APPROVAL] + b'APPROVED_WORKBOOKS.clear()\n', 'approved workbooks')):
                git(root, 'checkout', '-q', '--detach', source_commit)
                revised = commit(root, {APPROVAL: code_, 'tests/test_old.py': b'corrected'})
                changed = commit(root, {MANIFEST: json.dumps(old | {'source_commit': revised}).encode()})
                with self.subTest(message=message), self.assertRaisesRegex(ValueError, 'Unexpected release change'):
                    validate_artifacts(root, changed, receipt, pin)
                with self.subTest(message=message), patched.dict(CORRECTIONS, {source_commit: names}, clear=True):
                    if message:
                        with self.assertRaisesRegex(ValueError, message):
                            validate_artifacts(root, changed, receipt, pin)
                    else:
                        self.assertEqual(validate_artifacts(root, changed, receipt, pin)['source'], source)
