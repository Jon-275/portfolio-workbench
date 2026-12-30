"""Local release replay needs the original Git history, absent on shallow checkouts.

A pull request's checkout holds one commit and no tag, so the test is skipped by name there. It runs on a
full clone, as a local job run is.
"""
import subprocess
from unittest import TestCase

from release_workbook import artifact_kind
from test_release_workbook import ROOT, git

BEFORE, RELEASE = '96522f36', 'v1.7.0'


def history_present() -> bool:
    """Say whether this checkout holds both ends of the v1.7.0 release's history."""
    return all(subprocess.run(['git', 'cat-file', '-e', f'{revision}^{{commit}}'], cwd=ROOT, check=False,
                              capture_output=True).returncode == 0 for revision in (BEFORE, RELEASE))


class ReleaseReplay(TestCase):
    """Run once against the v1.7.0 tag before the new release."""

    def test_previous_release_paths(self) -> None:
        """Classify the historical diff by path without expecting old releases to pass K9."""
        if not history_present():
            self.skipTest(f'this checkout holds no history from {BEFORE} to {RELEASE}: run on a full clone with its tags')
        names = git(ROOT, 'diff', '--name-only', BEFORE, RELEASE).splitlines()
        allowed = [name for name in names if artifact_kind(name)]
        refused = [name for name in names if name not in allowed]
        self.assertEqual((len(allowed), len(refused)), (5, 396))
        self.assertEqual(len(set(allowed + refused)), len(names))
