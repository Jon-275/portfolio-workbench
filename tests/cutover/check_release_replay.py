"""Local release replay needs the original Git history, absent on shallow checkouts."""
import json
from unittest import TestCase

from release_workbook import artifact_kind
from test_release_workbook import ROOT, git


class ReleaseReplay(TestCase):
    """Run once against the v1.7.0 tag before the new release."""

    def test_previous_release_paths(self) -> None:
        """Classify the historical diff by path without expecting old releases to pass K9."""
        names = git(ROOT, 'diff', '--name-only', '96522f36', 'v1.7.0').splitlines()
        allowed = [name for name in names if artifact_kind(name)]
        refused = [name for name in names if name not in allowed]
        print(json.dumps(dict(eligible=allowed, refused=refused)))
        self.assertEqual((len(allowed), len(refused)), (5, 396))
        self.assertEqual(len(set(allowed + refused)), len(names))
