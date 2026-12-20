"""End-state 7: B14 (0 formulas read ``Funding_Calc``, 0 hold ``#REF!``, the retired families counted by
family), B15 (candidate equals release except where listed), the 2.6 census and the one-runner and containment
rules (2.4). Each reads the candidate or its packager rules (K-6c), so none is candidate-free in K-6a.

Landed red by unit K-6a (design r3/design-k6.md): each test fails only because its part is not built
(``engine_red``), counted as an expected failure; ``RED`` pins the count.
"""

from __future__ import annotations

import unittest

from engine_red import fails_only_as_not_built, not_built

RED = 6


class RetiredSheetReaders(unittest.TestCase):
    """The end-state's tests, red until their parts are built."""

    @unittest.expectedFailure
    def test_red_until_no_funding_calc_reader(self) -> None:
        """B14 Funding_Calc readers and #REF!."""
        not_built('candidate')

    @unittest.expectedFailure
    def test_red_until_retired_families_ratchet(self) -> None:
        """B14 family census."""
        not_built('candidate')

    @unittest.expectedFailure
    def test_red_until_python_sheet_names(self) -> None:
        """B14 Python sheet-name literals."""
        not_built('candidate')

    @unittest.expectedFailure
    def test_red_until_candidate_equals_release(self) -> None:
        """B15."""
        not_built('candidate')

    @unittest.expectedFailure
    def test_red_until_re_pointed_readers(self) -> None:
        """The 2.6 census."""
        not_built('candidate')

    @unittest.expectedFailure
    def test_red_until_one_runner_and_containment(self) -> None:
        """2.4 packager rules."""
        not_built('candidate')


class RedCount(unittest.TestCase):
    """The red tests are counted and fail only as not built."""

    def test_red_tests_fail_only_as_not_built(self) -> None:
        """Each of the 6 red tests is marked and fails only as not built."""
        fails_only_as_not_built(self, RetiredSheetReaders, RED)


if __name__ == '__main__':
    unittest.main()
