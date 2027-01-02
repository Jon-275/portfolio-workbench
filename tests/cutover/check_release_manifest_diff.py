"""Synthetic I7 controls for allowable site metadata and release asset hashes."""

from copy import deepcopy
from hashlib import sha256
import json
from unittest import TestCase

from release_manifest_diff import validate_manifest


class ReleaseManifestDiff(TestCase):
    """Use independent synthetic artifact bytes, including one unchanged preview."""

    def setUp(self) -> None:
        """Derive the release manifest from an earlier version with twelve recorded runs."""
        self.digest = sha256(b'new workbook').hexdigest()
        self.artifacts = {
            'docs/examples/retirement-plan-example.pdf': b'printed example',
            'docs/images/input-decisions.png': b'inputs',
            'docs/images/market-risk.png': b'market',
            'docs/images/summary.png': b'same page',
        }
        evidence = dict(date='2026-12-13', architecture='Apple Silicon', chip='sample',
                        macos='26', excel_build='previous', excel_update_channel='unobserved',
                        reconciled_runs=12, total_runs=12, record='old report')
        old = dict(schema_version=1, version='v1.8.0', source_commit='1' * 40, guides_revision='2' * 40,
                   compatibility={'mac': dict(status='supported', label='Excel for Mac', evidence=evidence),
                                  'windows': dict(status='unverified', label='Windows desktop Excel')},
                   downloads={'LICENSE.txt': '3' * 64, 'portfolioworkbench-model.xlsm': '4' * 64,
                              'retirement-plan-example.pdf': '5' * 64},
                   previews={'social-preview.png': '6' * 64, 'input-decisions.png': '7' * 64,
                             'market-risk.png': '8' * 64, 'summary.png': sha256(b'same page').hexdigest()})
        self.before = json.dumps(old).encode()
        self.new = deepcopy(old)
        self.new.update(version='v1.9.0', source_commit='a' * 40, guides_revision='b' * 40)
        self.new['compatibility']['mac']['evidence'].update(
            date='2026-12-21', excel_build='new', reconciled_runs=13, total_runs=13, record='new report')
        self.new['downloads']['portfolioworkbench-model.xlsm'] = self.digest
        for path, data in self.artifacts.items():
            group = 'previews' if path.endswith('.png') else 'downloads'
            self.new[group][path.split('/')[-1]] = sha256(data).hexdigest()
        self.after = json.dumps(self.new, sort_keys=True, indent=2).encode()

    def test_documented_changes(self) -> None:
        """Reordering and formatting JSON does not affect the comparison."""
        self.assertIsNone(validate_manifest(self.before, self.after, self.digest, self.artifacts))

    def test_rejects_drift_and_missing_assets(self) -> None:
        """A changed PDF or any single preview fails even if absent from the Git diff."""
        for path in self.artifacts:
            for replacement in (b'wrong bytes', None):
                assets = dict(self.artifacts)
                if replacement is None:
                    del assets[path]
                else:
                    assets[path] = replacement
                with self.subTest(path=path, data=replacement), self.assertRaisesRegex(ValueError, path):
                    validate_manifest(self.before, self.after, self.digest, assets)
        with self.assertRaisesRegex(ValueError, 'portfolioworkbench-model.xlsm'):
            validate_manifest(self.before, self.after, 'f' * 64, self.artifacts)

    def test_refuses_other_fields_and_wrong_release(self) -> None:
        """Only the documented fields can change, including within platform metadata."""
        for keys, value in [
            (('version',), 'v1.8.1'), (('guides_revision',), 'main'), (('source_commit',), 'abc'),
            (('unexpected',), 1), (('compatibility', 'mac', 'label'), 'Renamed'),
            (('compatibility', 'windows', 'evidence'), {'date': 'today'}),
            (('compatibility', 'mac', 'evidence', 'extra'), 'unreviewed'),
            (('downloads', 'LICENSE.txt'), 'a' * 64), (('previews', 'social-preview.png'), 'b' * 64),
        ]:
            changed = deepcopy(self.new)
            parent = changed
            for key in keys[:-1]:
                parent = parent[key]
            parent[keys[-1]] = value
            with self.subTest(keys=keys), self.assertRaises(ValueError):
                validate_manifest(self.before, json.dumps(changed).encode(), self.digest, self.artifacts)
        self.new['compatibility']['mac']['evidence'].update(total_runs=12, reconciled_runs=12)
        with self.assertRaises(ValueError):
            validate_manifest(self.before, json.dumps(self.new).encode(), self.digest, self.artifacts)

    def test_rejects_ambiguous_or_unreadable_documents(self) -> None:
        """Both inputs must be parseable, without duplicate keys concealing changes."""
        repeated = self.after.replace(b'"schema_version": 1', b'"schema_version": 2, "schema_version": 1')
        for before, after in [(b'bad', self.after), (self.before, b'[]'), (self.before, repeated)]:
            with self.subTest(before=before[:4], after=after[:4]), self.assertRaises(ValueError):
                validate_manifest(before, after, self.digest, self.artifacts)
