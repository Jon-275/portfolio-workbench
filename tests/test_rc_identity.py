"""One release, one workbook: the committed files of a release state must all name the same bytes and build.

The current commit is in one of four states, and the test prints which one it checked:

- before S: the v1.7.0 workbook is still in place. Only the made-up history below is checked;
- S: the engine workbook, its approval and its records are in. The manifest still offers v1.7.0. The source
  commit may differ from it in exactly the corrections that ``release_workbook.CORRECTIONS`` names for it;
- R: the manifest offers v1.8.0, and the site may not go live yet;
- C: the activation file names the manifest's version and source, so the site may go live.

Any other mixture fails. At S ``tools/build_site.py`` fails too, by design: the manifest pins the old workbook.
"""
from __future__ import annotations

from collections.abc import Callable, Mapping
from hashlib import sha256
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from release_workbook import (APPROVAL, APPROVED_WORKBOOKS, CORRECTIONS, MANIFEST, RELEASE_ARTIFACTS, WORKBOOK,
                              EngineReleaseReceipt, ReleaseWorkbookReceipt, check_delta, check_source, read_git,
                              require_no_build_records, verify_stamp)
from test_release_workbook import HOST, commit, git, workbook

ROOT = Path(__file__).resolve().parents[1]
OLD, NEW = 'v1.7.0', 'v1.8.0'
OLD_WORKBOOK = '046192e0e7a4588b45033f08ae8094f4ab03b68bd5fdc6f761c8df63b9842495'
ACTIVATION = 'site/activation.json'
EVIDENCE = f'docs/development/{NEW}-mac-release-evidence.json'
RECORDS = [name for name, kind in RELEASE_ARTIFACTS.items() if kind == 'record']
Approvals = Mapping[str, ReleaseWorkbookReceipt | EngineReleaseReceipt]


def check_identity(root: Path, approved: Approvals) -> str:
    """Find the release state of the current commit, check it, and say what was checked."""
    def read(name: str) -> bytes:
        """Read one committed file."""
        return read_git(root, 'cat-file', 'blob', f'HEAD:{name}')

    data, manifest, activation = read(WORKBOOK), json.loads(read(MANIFEST)), json.loads(read(ACTIVATION))
    digest = sha256(data).hexdigest()
    versions = manifest['version'], activation['version']
    matched = activation == {name: manifest[name] for name in ('version', 'source_commit')}
    if digest == OLD_WORKBOOK:
        if versions != (OLD, OLD) or not matched or any(isinstance(item, EngineReleaseReceipt) for item in approved.values()):
            raise ValueError(f'The {OLD} workbook may not stand at {WORKBOOK} once {NEW} is approved or offered.')
        require_no_build_records(root)
        return f'Before the release commit: the {OLD} workbook is in place. Only a made-up history was checked.'
    if approved.get(digest) != EngineReleaseReceipt(NEW):
        raise ValueError(f'The release workbook is not approved as the engine workbook of {NEW}.')
    if versions not in ((OLD, OLD), (NEW, OLD), (NEW, NEW)) or matched != (versions[0] == versions[1]):
        raise ValueError('The manifest and the activation file do not belong to one release state.')
    for name in RECORDS:
        body = read(name)
        if digest.encode() not in body or (name.endswith('.json') and json.loads(body)['candidate_sha256'] != digest):
            raise ValueError(f'{name} names another workbook.')
    evidence = json.loads(read(EVIDENCE))
    stamp = dict(schema=1, commit=evidence['build_commit'], tree=evidence['build_tree'], host_key=evidence['host'],
                 status='owner Mac')
    verify_stamp(data, dict(stamp=stamp, sha256=digest))
    staged = versions == (OLD, OLD)
    if not staged and manifest['downloads'][Path(WORKBOOK).name] != digest:
        raise ValueError('The manifest offers another workbook.')
    state = ('Release commit S' if staged else 'Manifest commit R (nothing deploys)' if versions[1] == OLD
             else 'Activation commit C')
    said = (f'{state}: workbook {digest}, its approval, its stamp{"" if staged else ", the manifest"} and its four '
            'records agree.')
    if read_git(root, 'rev-parse', '--is-shallow-repository').strip() != b'false':
        return said + ' This is a shallow checkout: the changes since the build were not checked.'
    source = 'HEAD' if staged else manifest['source_commit']
    corrected = check_source(root, evidence['build_commit'], source)[1]
    if not staged:
        # At C the manifest commit is an earlier one: the one that wrote this source commit. A later correction of
        # the manifest, such as a newer revision of the guides, keeps that line and is not taken for it.
        released = 'HEAD' if versions[1] == OLD else read_git(
            root, 'log', '-1', '--format=%H', '-S', f'"source_commit": "{source}"', '--', MANIFEST).decode().strip()
        check_delta(root, source, released, {MANIFEST})
    return said + ' Since the build only the release files changed' + (
        f", and then {', '.join(sorted(corrected))}." if corrected else '.')


class ReleaseIdentity(unittest.TestCase):
    """Each state on a made-up history, and one fault at a time."""

    def setUp(self) -> None:
        """Commit a fictional build B, release S, manifest R and activation C."""
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name) / 'history'
        self.root.mkdir()
        git(self.root, 'init', '-q')
        self.enterContext(patch(f'{__name__}.OLD_WORKBOOK', sha256(b'previous').hexdigest()))
        self.old = dict(version=OLD, source_commit='9' * 40)
        self.manifest = self.old | {'downloads': {Path(WORKBOOK).name: sha256(b'previous').hexdigest()}}
        files = {name: b'prior' for name, kind in RELEASE_ARTIFACTS.items() if kind != 'record'}
        files |= {name: b'test' for name in ('tests/test_old.py', 'tests/test_other.py')}
        self.build = self.commit(files | {WORKBOOK: b'previous', 'docs/guide.md': b'guide',
                                          MANIFEST: self.json(self.manifest), ACTIVATION: self.json(self.old)})
        tree = git(self.root, 'rev-parse', 'HEAD^{tree}')
        self.stamp = dict(schema=1, host_key=HOST, commit=self.build, tree=tree, status='owner Mac')
        self.data = workbook(self.stamp)
        self.digest = sha256(self.data).hexdigest()
        self.approved: dict[str, ReleaseWorkbookReceipt | EngineReleaseReceipt] = {
            self.digest: EngineReleaseReceipt(NEW)}
        record = dict(candidate_sha256=self.digest, build_commit=self.build, build_tree=tree, host=HOST)
        self.files = {name: b'new ' + name.encode() for name in RELEASE_ARTIFACTS if name != MANIFEST}
        self.files |= {name: self.json(record) if name.endswith('.json') else self.digest.encode() for name in RECORDS}
        self.files[WORKBOOK] = self.data
        self.source = self.commit(self.files)
        self.offered = dict(version=NEW, source_commit=self.source, guides_revision=self.source, downloads={Path(WORKBOOK).name: self.digest})
        self.release = self.commit({MANIFEST: self.json(self.offered)})
        self.active = dict(version=NEW, source_commit=self.source)
        self.activated = self.commit({ACTIVATION: self.json(self.active), 'CHANGELOG.md': b'later'})

    @staticmethod
    def json(value: object) -> bytes:
        """Write one fictional record."""
        return json.dumps(value).encode()

    def commit(self, files: dict[str, bytes]) -> str:
        """Commit files on the current commit."""
        return commit(self.root, files)

    def at(self, start: str, files: dict[str, bytes] | None = None) -> str:
        """Check one commit of the history, with a further commit on it if files are given."""
        git(self.root, 'checkout', '-q', '--detach', start)
        if files:
            self.commit(files)
        return check_identity(self.root, self.approved)

    def test_each_state_is_recognised(self) -> None:
        """Before S, S, R and C each pass and say what was checked."""
        with patch.object(self, 'approved', {}):
            self.assertIn('Only a made-up history was checked', self.at(self.build))
            for name in RECORDS:
                with self.subTest(draft=name), self.assertRaisesRegex(ValueError, 'before the artifact commit'):
                    self.at(self.build, {name: b'draft'})
        found = self.at(self.source)
        self.assertIn('Release commit S', found)
        self.assertIn('only the release files changed', found)
        found = self.at(self.release)
        self.assertIn('R (nothing deploys)', found)
        self.assertIn('only the release files changed', found)
        found = self.at(self.activated)
        self.assertIn('Activation commit C', found)
        self.assertIn('only the release files changed', found)

    def test_the_old_workbook_may_not_come_back(self) -> None:
        """From S on, the v1.7.0 workbook at the release path is refused, though it is still an approved one."""
        for start in (self.source, self.release, self.activated):
            with self.subTest(start=start), self.assertRaisesRegex(ValueError, 'may not stand at'):
                self.at(start, {WORKBOOK: b'previous'})
        with patch.object(self, 'approved', {}), self.assertRaisesRegex(ValueError, 'may not stand at'):
            self.at(self.build, {ACTIVATION: self.json(self.active)})

    def test_other_mixtures_are_refused(self) -> None:
        """An unapproved workbook, an early activation and a wrong source belong to no state."""
        with patch.object(self, 'approved', {}), self.assertRaisesRegex(ValueError, 'not approved'):
            self.at(self.source)
        for start, name, value in ((self.source, ACTIVATION, self.active),
                                   (self.release, ACTIVATION, self.active | {'source_commit': self.release}),
                                   (self.source, ACTIVATION, self.old | {'source_commit': '8' * 40}),
                                   (self.release, MANIFEST, self.offered | {'version': 'v1.8.1'})):
            with self.subTest(name=name, value=value), self.assertRaisesRegex(ValueError, 'one release state'):
                self.at(start, {name: self.json(value)})

    def refused(self, message: str, check: Callable[[], str]) -> None:
        """Require one refusal."""
        with self.subTest(message=message), self.assertRaisesRegex(ValueError, message):
            check()

    def test_a_record_the_stamp_and_the_manifest_must_agree(self) -> None:
        """A different digest in one record, another build and another download are each refused."""
        for name in RECORDS:
            other = self.files[name].replace(self.digest.encode(), b'0' * 64)
            self.refused('names another workbook', lambda name=name, other=other: self.at(self.source, {name: other}))
        evidence = json.loads(self.files[EVIDENCE])
        for change in (dict(build_commit='1' * 40), dict(build_tree='1' * 40), dict(host=HOST | {'build': 'other'})):
            self.refused('reviewed Mac stamp', lambda change=change: self.at(
                self.source, {EVIDENCE: self.json(evidence | change)}))
        self.refused('offers another workbook', lambda: self.at(
            self.release, {MANIFEST: self.json(self.offered | {'downloads': {Path(WORKBOOK).name: '0' * 64}})}))

    def test_a_guide_corrected_after_the_release_passes(self) -> None:
        """A newer revision of the guides in the manifest is not taken for the manifest commit of the release."""
        self.assertIn('Activation commit C', self.at(self.activated, {'docs/guide.md': b'corrected'}))
        later = self.offered | {'guides_revision': git(self.root, 'rev-parse', 'HEAD')}
        self.assertIn('only the release files changed',
                      self.at(git(self.root, 'rev-parse', 'HEAD'), {MANIFEST: self.json(later)}))

    def test_only_release_files_change_after_the_build(self) -> None:
        """A guide changed at S or after it, and a manifest that points at R itself, are refused at S, R and C."""
        self.refused('Unexpected release change: docs/guide.md',
                     lambda: self.at(self.source, {'docs/guide.md': b'revised'}))
        self.refused('Unexpected release change: docs/guide.md',
                     lambda: self.at(self.release, {'docs/guide.md': b'revised'}))
        self.check_corrections()
        git(self.root, 'checkout', '-q', '--detach', self.source)
        late = self.commit({'docs/guide.md': b'revised'})
        changed = {MANIFEST: self.json(self.offered | {'source_commit': late})}
        self.refused('Unexpected release change: docs/guide.md', lambda: self.at(late, changed))
        itself = self.offered | {'source_commit': self.release}
        self.refused(f'Unexpected release change: {MANIFEST}', lambda: self.at(self.release, {MANIFEST: self.json(itself)}))
        self.refused(f'Unexpected release change: {MANIFEST}', lambda: self.at(
            git(self.root, 'rev-parse', 'HEAD'), {ACTIVATION: self.json(self.active | {'source_commit': self.release})}))

    def check_corrections(self) -> None:
        """The corrections named for one artifact commit pass, whole and on their own. Without the entry they do not."""
        blob = git(self.root, 'hash-object', '--stdin', stdin=b'corrected')
        names = {'tests/test_old.py': blob, APPROVAL: None}
        files = {name: b'corrected' for name in names}
        self.refused('Unexpected release change: tests/test_old.py', lambda: self.at(self.source, files))
        for commit_, message in ((self.release, 'Unexpected release change'), (self.build, 'Unexpected release change')):
            with patch.dict(CORRECTIONS, {commit_: names}, clear=True):
                self.refused(message, lambda: self.at(self.source, files))
        with patch.dict(CORRECTIONS, {self.source: names}, clear=True):
            self.assertIn('only the release files changed.', self.at(self.source))
            said = f'only the release files changed, and then tests/test_old.py, {APPROVAL}.'
            self.assertIn(said, self.at(self.source, files))
            corrected = git(self.root, 'rev-parse', 'HEAD')
            offered = {MANIFEST: self.json(self.offered | {'source_commit': corrected})}
            self.assertIn(said, self.at(corrected, offered))
            staged = git(self.root, 'rev-parse', 'HEAD')
            self.refused('Unexpected release change: tests/test_old.py',
                         lambda: self.at(staged, {'tests/test_old.py': b'again'}))
            self.assertIn(said, self.at(staged, {ACTIVATION: self.json(self.active | {'source_commit': corrected})}))
            self.refused('Missing release artifacts',
                         lambda: self.at(self.source, {'tests/test_old.py': b'corrected'}))
            self.refused('Another correction than the reviewed one: tests/test_old.py',
                         lambda: self.at(self.source, files | {'tests/test_old.py': b'more'}))
            for name in ('tests/test_other.py', 'docs/guide.md', 'CHANGELOG.md', 'tests/test_new.py'):
                self.refused(f'Unexpected release change: {name}',
                             lambda name=name: self.at(self.source, files | {name: b'revised'}))
            self.refused('Unexpected release change: tests/test_old.py', lambda: self.at(self.release, files))
        # An unlisted change between the build and the artifact commit is refused, with corrections after it too.
        git(self.root, 'checkout', '-q', '--detach', self.build)
        crowded = self.commit(self.files | {'docs/guide.md': b'revised'})
        with patch.dict(CORRECTIONS, {crowded: names}, clear=True):
            self.refused('Unexpected release change: docs/guide.md', lambda: self.at(crowded, files))

    def test_a_shallow_checkout_says_what_it_left_out(self) -> None:
        """Without the history the files are still compared, and the message names the check that was not made."""
        git(self.root, 'checkout', '-q', '-B', 'release', self.release)
        full, self.root = self.root, self.root.parent / 'shallow'
        git(full, 'clone', '-q', '--depth', '1', '--branch', 'release', full.as_uri(), str(self.root))
        self.assertIn('the changes since the build were not checked', self.at('HEAD'))
        self.refused('names another workbook', lambda: self.at('HEAD', {RECORDS[0]: b'no digest'}))


class ThisCommit(unittest.TestCase):
    """The real files, in whichever state they are."""

    def test_this_commit(self) -> None:
        """Check the current commit, and print which state it is in."""
        print(check_identity(ROOT, APPROVED_WORKBOOKS))


if __name__ == '__main__':
    unittest.main()
