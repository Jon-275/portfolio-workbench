"""Keep the state tax table and its index in every build that offers more than one state."""

from unittest import TestCase

import state_quote_slots
import state_tax_table
import tax_policy


class StateQuoteContractTests(TestCase):
    def test_every_multi_state_build_writes_the_table(self) -> None:
        """The engine reads the table, so every multi-state build writes it."""
        for catalog in (False, True):
            written: dict[tuple[str, str], object] = {}

            def put(sheet: str, address: str, value: object, style: str) -> None:
                """Keep each authored cell."""
                written[sheet, address] = value

            flags = dict(with_state_filing=True, with_state_catalog=True) if catalog else {}
            tax_policy.configure_workbook_state_policy(put, with_single_filing_profile=True,
                                                      with_multi_state_policy=True, **flags)
            with self.subTest(catalog=catalog):
                self.assertIn((state_tax_table.SHEET, state_tax_table.INDEX_CELL), written)
                rows = state_tax_table.row_numbers()
                self.assertIn((state_tax_table.SHEET, f'{state_tax_table.SELECTED}{rows["Surtax rate"]}'), written)

    def test_the_index_matches_case_and_refuses_unknown_states(self) -> None:
        """The index uses EXACT for every listed state and ends in #N/A, never in a zero-tax state."""
        index = state_quote_slots.jurisdiction_index('S')
        for position, state in enumerate(state_quote_slots.DISPATCH_ORDER, 1):
            self.assertIn(f'IF(EXACT(S,"{state}"),{position},', index)
        self.assertTrue(index.endswith('NA()' + ')' * len(state_quote_slots.DISPATCH_ORDER)))
        self.assertNotIn('MATCH', index)
