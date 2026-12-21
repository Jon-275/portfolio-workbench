"""B13. Reprice the same release and candidate on all thirteen product cases."""

import unittest

import report_equivalence as reports


class Controls(unittest.TestCase):
    def test_formula_scope_includes_market_and_replaced_details(self) -> None:
        book = reports.ROOT / 'workbook' / 'retirement-model.xlsm'
        with reports.FormulaView(book) as view:
            # The tracked v1.7 package predates the two catalog formulas in the release build.
            with self.assertRaisesRegex(ValueError, 'Tax_Tables'):
                reports.scope(view)
            formulas = {(s, a): cell.formula for s in reports.COUNTS
                        for a, cell in view.sheet(s).items() if cell.is_formula}
            self.assertEqual(len(formulas), 34609)
            self.assertEqual(sum(reports.COUNTS.values()), 34611)
            self.assertIn(('Market_Paths', 'BB3'), formulas)
            self.assertEqual(len(reports.GRID), 1122)
            self.assertTrue(reports.GRID <= formulas.keys())
            self.assertEqual(len(reports.cases()), 13)

    def test_no_rounding_coercion_or_gate_exceptions(self) -> None:
        key = ('Planning Metrics', 'B25')
        blank = ('Conversion Detail', 'A5')
        for other in (('n', '1.00000000000001'), ('str', '1'), ('str', ''), ('e', '#REF!'), None):
            self.assertTrue(reports.differences({key: ('n', '1')}, {key: other}))
        self.assertTrue(reports.differences({key: ('n', '-0')}, {key: ('n', '0')}))
        self.assertFalse(reports.differences({blank: ('str', '')}, {blank: None}))
        self.assertTrue(reports.differences({blank: ('str', '')}, {blank: ('n', '0')}))

    def test_missing_chunks_do_not_count_as_equal_withheld_results(self) -> None:
        with self.assertRaisesRegex(ValueError, 'current'):
            reports.require_current({'B2': 'none', 'B3': 'Calculate the plan.'})
        state = {'B2': 'current', 'B3': '', 'B101': 'current', 'B102': '', 'B1': reports.engine_context.engine_version()}
        with self.assertRaises(ValueError):
            reports.require_current(state)
        for col in 'BCDEFGH':
            for row in (13, 14, 104, 105):
                state[f'{col}{row}'] = reports.prefix() + col
        reports.require_current(state)
        for key, value in [('B1', 'old'), ('C14', ''), ('D105', 'different'), ('B3', 'stale')]:
            with self.subTest(key=key), self.assertRaises(ValueError):
                reports.require_current({**state, key: value})

    def test_short_status_requires_reconciliation(self) -> None:
        self.assertEqual(reports.short('Funded', 0.009), 0)
        self.assertEqual(reports.short('Unfunded', 0.01), 1)
        with self.assertRaisesRegex(ValueError, 'sub-cent'):
            reports.short('Unfunded', 0.009)
        with self.assertRaises(ValueError):
            reports.short('Review', 0.)

    def test_custom_result_uses_the_release_status_labels(self) -> None:
        for result in ('Funded', 'Cash shortfall', 'Request not fully funded', 'Check funding calculation'):
            self.assertEqual(reports.custom(result), {'C57': result, 'H58': 4})
        self.assertEqual(reports.custom(''), {'C57': None, 'H58': 1})
        with self.assertRaises(ValueError):
            reports.custom('Unfunded')

    def test_omitted_or_repeated_case_does_not_close_matrix(self) -> None:
        names = list(reports.cases())
        reports.require_full(names)
        for missing in (names[:-1], names[1:] + [names[-1]]):
            with self.assertRaises(ValueError):
                reports.require_full(missing)


class ReportEquivalence(unittest.TestCase):
    def test_kept_sheets_equal(self) -> None:
        names = reports.run()
        reports.require_full(names)


if __name__ == '__main__':
    unittest.main()
