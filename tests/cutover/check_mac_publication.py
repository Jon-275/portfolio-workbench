"""An edited plan and its restoration must each really run the base calculation."""
from unittest import TestCase

from cutover.mac_publication import require_transition


class TestTransition(TestCase):

    def test_skip_or_stale_fails(self):
        result = ['done|', 'base=done;compare=done', 'current|current|none|missing', 93, 59]
        require_transition(*result, end_age=93)
        for index, value in enumerate(['failed|', 'base=skipped;compare=done', 'stale|current|none', 95, 61]):
            changed = result.copy()
            changed[index] = value
            with self.subTest(index=index), self.assertRaises(ValueError):
                require_transition(*changed, end_age=93)
