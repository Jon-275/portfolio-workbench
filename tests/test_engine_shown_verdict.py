"""End-state 9 (Calc): the shown verdict (Summary B25), shortfall age (B26) and every re-pointed reader equal
``PathResult.first_failure_age`` and the run's short years, on the Texas Example, a plan short by a cent or more
and the ``sub-cent-unfunded`` household.

Landed red by unit K-6a (design r3/design-k6.md): each test fails only because its part is not built
(``engine_red``), counted as an expected failure; ``RED`` pins the count.
"""

from __future__ import annotations

import unittest

from engine_red import fails_only_as_not_built, not_built

RED = 4


class ShownVerdict(unittest.TestCase):
    """The end-state's tests, red until their parts are built."""

    @unittest.expectedFailure
    def test_red_until_texas_example(self) -> None:
        """The Texas Example."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_short_plan(self) -> None:
        """A plan short by a cent or more."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_sub_cent_unfunded(self) -> None:
        """The sub-cent Unfunded household."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_mutant_age_from_br(self) -> None:
        """The mutant reading the age from projection.shortfall_in_horizon at a cent."""
        not_built('product')


class RedCount(unittest.TestCase):
    """The red tests are counted and fail only as not built."""

    def test_red_tests_fail_only_as_not_built(self) -> None:
        """Each of the 4 red tests is marked and fails only as not built."""
        fails_only_as_not_built(self, ShownVerdict, RED)


if __name__ == '__main__':
    unittest.main()
