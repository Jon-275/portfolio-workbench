"""End-state 3 (Calc, on the candidate): the run-state cases B1 to B6 and the product cases, K-1's product
cases under their K-1 names.

Landed red by unit K-6a (design r3/design-k6.md): each test fails only because its part is not built
(``engine_red``), counted as an expected failure; ``RED`` pins the count.
"""

from __future__ import annotations

import unittest

from engine_red import fails_only_as_not_built, not_built

RED = 37


class ProductState(unittest.TestCase):
    """The end-state's tests, red until their parts are built."""

    @unittest.expectedFailure
    def test_red_until_base_success(self) -> None:
        """Case base-success."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_plan_input_edit_turns_stale(self) -> None:
        """Case plan-input-edit-turns-stale."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_law_edit_turns_stale(self) -> None:
        """Case law-edit-turns-stale."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_logical_value_replaced_by_its_text_turns_stale(self) -> None:
        """Case logical-value-replaced-by-its-text-turns-stale."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_market_setting_edit_keeps_base_current(self) -> None:
        """Case market-setting-edit-keeps-base-current."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_base_stops_before_write(self) -> None:
        """Case base-stops-before-write."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_review_year(self) -> None:
        """Case review-year."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_review_seam_absent_from_product(self) -> None:
        """Case review-seam-absent-from-product."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_input_cell_error_is_named(self) -> None:
        """Case input-cell-error-is-named."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_subnormal_ledger_value_is_refused(self) -> None:
        """Case subnormal-ledger-value-is-refused."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_ledger_negative_zero_written_as_zero(self) -> None:
        """Case ledger-negative-zero-written-as-zero."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_packager_refuses_both_runners(self) -> None:
        """Case packager-refuses-both-runners."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_seventeen_digit_entry_makes_context_error(self) -> None:
        """Case seventeen-digit-entry-makes-context-error."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_input_negative_zero_context(self) -> None:
        """Case input-negative-zero-context."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_reader_refusal_parity(self) -> None:
        """Case reader-refusal-parity."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_shown_verdict_and_age_from_engine(self) -> None:
        """Case shown-verdict-and-age-from-engine."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_input_changes_during_run(self) -> None:
        """Case input-changes-during-run."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_formula_in_a_result_range_is_refused(self) -> None:
        """Case formula-in-a-result-range-is-refused."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_written_result_must_show_current(self) -> None:
        """Case written-result-must-show-current."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_write_fails_and_restores(self) -> None:
        """Case write-fails-and-restores."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_restore_brings_back_blank_cells(self) -> None:
        """Case restore-brings-back-blank-cells."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_restore_fails_too(self) -> None:
        """Case restore-fails-too."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_stopped_write_is_not_current(self) -> None:
        """Case stopped-write-is-not-current."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_second_request_is_busy(self) -> None:
        """Case second-request-is-busy."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_save_and_reopen_stays_current(self) -> None:
        """Case save-and-reopen-stays-current."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_over_long_text_makes_context_invalid(self) -> None:
        """Case over-long-text-makes-context-invalid."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_pasted_17_digit_input_is_invalid(self) -> None:
        """Case pasted-17-digit-input-is-invalid."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_derived_17_digit_cell_calculates(self) -> None:
        """Case derived-17-digit-cell-calculates."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_entry_literal_replaced_by_equal_formula(self) -> None:
        """Case entry-literal-replaced-by-equal-formula."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_inputs_not_ready_is_invalid(self) -> None:
        """Case inputs-not-ready-is-invalid."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_status_precedence(self) -> None:
        """Case status-precedence."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_input_above_cap_is_refused(self) -> None:
        """Case input-above-cap-is-refused."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_stale_state_shows_no_ungreyed_ledger_figure(self) -> None:
        """Case stale-state-shows-no-ungreyed-ledger-figure."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_review_state_withholds_later_years(self) -> None:
        """Case review-state-withholds-later-years."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_calculate_count_per_run(self) -> None:
        """Case calculate-count-per-run."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_candidate_never_reaches_release(self) -> None:
        """Case candidate-never-reaches-release."""
        not_built('product')

    @unittest.expectedFailure
    def test_red_until_second_workbook_open_and_active(self) -> None:
        """Case second-workbook-open-and-active."""
        not_built('product')


class RedCount(unittest.TestCase):
    """The red tests are counted and fail only as not built."""

    def test_red_tests_fail_only_as_not_built(self) -> None:
        """Each of the 37 red tests is marked and fails only as not built."""
        fails_only_as_not_built(self, ProductState, RED)


if __name__ == '__main__':
    unittest.main()
