"""End-state 2 (harness, Calc, no workbook): B9, the VBA written view against ``ledger_view`` by hex on K-5's
chained population, and the constructed households of the cases no population has.

Landed red by unit K-6a (design r3/design-k6.md): each test fails only because its part is not built
(``engine_red``), counted as an expected failure; ``RED`` pins the count.
"""

from __future__ import annotations

import unittest

from engine_red import fails_only_as_not_built, not_built

RED = 12


class LedgerParity(unittest.TestCase):
    """The end-state's tests, red until their parts are built."""

    @unittest.expectedFailure
    def test_red_until_vba_ledger_view(self) -> None:
        """Case vba-ledger-view."""
        not_built('ledger')

    @unittest.expectedFailure
    def test_red_until_review_forced(self) -> None:
        """Case review-forced."""
        not_built('ledger')

    @unittest.expectedFailure
    def test_red_until_review_then_state_refusal(self) -> None:
        """Case review-then-state-refusal."""
        not_built('ledger')

    @unittest.expectedFailure
    def test_red_until_state_refusal_then_review(self) -> None:
        """Case state-refusal-then-review."""
        not_built('ledger')

    @unittest.expectedFailure
    def test_red_until_sub_cent_unfunded(self) -> None:
        """Case sub-cent-unfunded."""
        not_built('ledger')

    @unittest.expectedFailure
    def test_red_until_between_dollars(self) -> None:
        """Case between-dollars."""
        not_built('ledger')

    @unittest.expectedFailure
    def test_red_until_funded_after_closed_window(self) -> None:
        """Case funded-after-closed-window."""
        not_built('ledger')

    @unittest.expectedFailure
    def test_red_until_m_only(self) -> None:
        """Case m-only."""
        not_built('ledger')

    @unittest.expectedFailure
    def test_red_until_two_pass(self) -> None:
        """Case two-pass."""
        not_built('ledger')

    @unittest.expectedFailure
    def test_red_until_negative_zero_ledger(self) -> None:
        """Case negative-zero-ledger."""
        not_built('ledger')

    @unittest.expectedFailure
    def test_red_until_one_offs_order(self) -> None:
        """Case one-offs-order."""
        not_built('ledger')

    @unittest.expectedFailure
    def test_red_until_audit_path_entry(self) -> None:
        """Case audit-path-entry."""
        not_built('ledger')


class RedCount(unittest.TestCase):
    """The red tests are counted and fail only as not built."""

    def test_red_tests_fail_only_as_not_built(self) -> None:
        """Each of the 12 red tests is marked and fails only as not built."""
        fails_only_as_not_built(self, LedgerParity, RED)


if __name__ == '__main__':
    unittest.main()
