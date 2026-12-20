"""End-state 5: B4 (closure census), B5 (segment formulas), chunks, the generated order, the 15-digit entry count,
the B7b census on the candidate and the block sources. Every part reads the built candidate or K-6c's generator, so
none is candidate-free in K-6a; the reader refusal census's Python side is ``test_reader_refusal_parity``.

Landed red by unit K-6a (design r3/design-k6.md): each test fails only because its part is not built
(``engine_red``), counted as an expected failure; ``RED`` pins the count.
"""

from __future__ import annotations

import unittest

from engine_red import fails_only_as_not_built, not_built

RED = 6


class EngineContext(unittest.TestCase):
    """The end-state's tests, red until their parts are built."""

    @unittest.expectedFailure
    def test_red_until_closure_census(self) -> None:
        """B4 with the Mix and Rules ranges allowed."""
        not_built('candidate')

    @unittest.expectedFailure
    def test_red_until_segment_formulas(self) -> None:
        """B5."""
        not_built('candidate')

    @unittest.expectedFailure
    def test_red_until_chunks(self) -> None:
        """Chunk count, longest chunk and longest formula."""
        not_built('candidate')

    @unittest.expectedFailure
    def test_red_until_generated_order(self) -> None:
        """The generated order equals the reader's."""
        not_built('candidate')

    @unittest.expectedFailure
    def test_red_until_fifteen_digit_entries(self) -> None:
        """Closure entry cells not exact at 15 digits, expected 0."""
        not_built('candidate')

    @unittest.expectedFailure
    def test_red_until_block_sources(self) -> None:
        """The Plan row mask, Mix references, Rules cells and the cap rows."""
        not_built('candidate')


class RedCount(unittest.TestCase):
    """The red tests are counted and fail only as not built."""

    def test_red_tests_fail_only_as_not_built(self) -> None:
        """Each of the 6 red tests is marked and fails only as not built."""
        fails_only_as_not_built(self, EngineContext, RED)


if __name__ == '__main__':
    unittest.main()
