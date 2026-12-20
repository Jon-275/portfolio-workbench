"""End-state 1 (the devloop acceptance; Calc): each of the 13 plans (the Texas Example and the twelve-case
matrix) calculated on a fresh candidate in LibreOffice, then B7 by mode ``blocks``, B8 on every cell of the seven
ranges, status ``current`` with stored chunks equal to the live chunks, every other cell unchanged, and B11 and B12.

Landed red by unit K-6a (design r3/design-k6.md): each test fails only because its part is not built
(``engine_red``), counted as an expected failure; ``RED`` pins the count.
"""

from __future__ import annotations

import unittest

from engine_red import fails_only_as_not_built, not_built

RED = 1


class BasePlanParity(unittest.TestCase):
    """The end-state's tests, red until their parts are built."""

    @unittest.expectedFailure
    def test_red_until_base_plan_end_state(self) -> None:
        """B7, B8, B11, B12 and K-1's whole-copy rule on the 13 plans."""
        not_built('product')


class RedCount(unittest.TestCase):
    """The red tests are counted and fail only as not built."""

    def test_red_tests_fail_only_as_not_built(self) -> None:
        """Each of the 1 red tests is marked and fails only as not built."""
        fails_only_as_not_built(self, BasePlanParity, RED)


if __name__ == '__main__':
    unittest.main()
