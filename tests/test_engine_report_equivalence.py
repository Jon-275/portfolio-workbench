"""End-state 6 (Calc): B13, every formula cell of the kept sheets computed by the same LibreOffice in the
candidate and the release build and compared as saved text.

Landed red by unit K-6a (design r3/design-k6.md): each test fails only because its part is not built
(``engine_red``), counted as an expected failure; ``RED`` pins the count.
"""

from __future__ import annotations

import unittest

from engine_red import fails_only_as_not_built, not_built

RED = 1


class ReportEquivalence(unittest.TestCase):
    """The end-state's tests, red until their parts are built."""

    @unittest.expectedFailure
    def test_red_until_kept_sheets_equal(self) -> None:
        """B13 on the kept sheets."""
        not_built('candidate')


class RedCount(unittest.TestCase):
    """The red tests are counted and fail only as not built."""

    def test_red_tests_fail_only_as_not_built(self) -> None:
        """Each of the 1 red tests is marked and fails only as not built."""
        fails_only_as_not_built(self, ReportEquivalence, RED)


if __name__ == '__main__':
    unittest.main()
