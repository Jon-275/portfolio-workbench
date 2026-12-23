"""B13. Reprice the same release and candidate on all thirteen product cases."""

import unittest

import report_equivalence as reports


class Controls(unittest.TestCase):
    def test_formula_scope_includes_market_and_replaced_details(self) -> None:
        book = reports.ROOT / 'workbook' / 'retirement-model.xlsm'
        with reports.FormulaView(book) as view:
            # The tracked v1.7 package still holds the trial model, which the companion draft does not.
            with self.assertRaisesRegex(ValueError, 'Changed sheet scope.*Trial_Inputs'):
                reports.scope(view)
            formulas = {(s, a): cell.formula for s in reports.COUNTS
                        for a, cell in view.sheet(s).items() if cell.is_formula}
            # It predates the two catalog formulas of the build and holds the 4,791 row 7 templates.
            self.assertEqual(len(formulas), 23845 + 4791)
            self.assertEqual(sum(reports.COUNTS.values()), 23847)
            self.assertNotIn(reports.STAGING, reports.COUNTS)
            self.assertEqual(len(reports.GRID), 1122)
            self.assertTrue(reports.GRID <= formulas.keys())
            self.assertEqual(len(reports.cases()), 13)

    def test_new_market_checks_are_separate_from_paired_formulas(self) -> None:
        """The candidate adds 30 controls without replacing a single paired market cache."""
        from types import SimpleNamespace

        sheets = set(reports.COUNTS) | reports.RETIRED | set(reports.candidate_layout.RELEASE_SHEETS)
        sheets.remove('Funding_Calc')
        sheets.update((*reports.candidate_layout.ENGINE_SHEETS, reports.STATE, 'Path_Ledger'))
        template = SimpleNamespace(is_formula=True, formula='1')
        counts = dict(reports.COUNTS)
        counts[reports.DETAIL] -= 1122
        cells = {s: {f'A{i}': template for i in range(5, n + 5)} for s, n in counts.items()}
        for sheet, address in reports.BANNERS | reports.CAPTIONS | reports.MARKET_CHECKS:
            cells[sheet][address] = template
        view = SimpleNamespace(sheetnames=sheets, sheet=cells.__getitem__)
        after = reports.scope(view, engine=True)
        self.assertEqual(len(after), 22761)
        self.assertEqual(len(after.keys() - reports.ADDED), 22725)
        cells['Risk_Data'].pop('Z44')
        with self.assertRaisesRegex(ValueError, 'Risk_Data'):
            reports.scope(view, engine=True)

    def test_only_the_reviewed_market_helpers_are_additions(self) -> None:
        """An equal-sized formula replacement cannot widen the retained report scope."""
        import engine_denominators
        import engine_market_ranks
        import engine_market_status

        with reports.FormulaView(reports.ROOT / 'workbook' / 'retirement-model.xlsm') as view:
            before = {key: view.cell(*key).formula for key in (
                ('Risk_Data', 'Z1'), ('Planning Metrics', 'B8'), ('Inputs', 'B71'))}
            self.assertEqual(view.cell('Inputs', 'B71').value, 'OK')
        status = engine_market_status.formulas(before['Risk_Data', 'Z1'], engine_market_ranks.rank_checks())
        after = {('Risk_Data', key): formula for key, formula in status.items()}
        for key in (('Inputs', 'B71'), ('Planning Metrics', 'B8')):
            after[key] = engine_denominators.formula(*key, before[key])
        self.assertEqual(reports.MARKET_CHECKS, {('Risk_Data', f'Z{r}') for r in range(15, 45)})
        self.assertEqual(set(after) - before.keys(), reports.MARKET_CHECKS)
        reports.require_repairs(before, after)
        for key in after:
            with self.subTest(changed=key), self.assertRaises(ValueError):
                reports.require_repairs(before, {**after, key: '1'})
        moved = after.copy()
        moved['Risk_Data', 'Z45'] = moved.pop(('Risk_Data', 'Z44'))
        with self.assertRaises(ValueError):
            reports.require_repairs(before, moved)

    def test_market_checks_and_targets_are_real_saved_values(self) -> None:
        """A valid setting and an absent market batch have independent expectations."""
        guards = {f'Risk_Data!Z{r}': ['b', '1' if r <= 40 else '0'] for r in range(15, 45)}
        reports.require_market_checks(guards)
        for addr, (_, flag) in guards.items():
            for wrong in (['b', '1' if flag == '0' else '0'], ['str', flag], None):
                with self.subTest(addr=addr, wrong=wrong), self.assertRaises(ValueError):
                    reports.require_market_checks({**guards, addr: wrong})
        for changed in ({}, {**guards, 'Risk_Data!Z45': ['b', '0']}):
            with self.assertRaises(ValueError):
                reports.require_market_checks(changed)
        original = {('Inputs', 'B71'): ('str', 'OK'), ('Inputs', 'B41'): ('n', '0.04'),
                    ('Planning Metrics', 'B8'): ('n', '1350000')}
        reports.require_target(original)
        reports.require_target({**original, ('Planning Metrics', 'B8'): ('n', '0')})
        for key, value in ((('Inputs', 'B71'), ('str', 'Enter a positive rate')),
                           (('Inputs', 'B41'), ('n', '0')), (('Inputs', 'B41'), ('n', 'inf')),
                           (('Planning Metrics', 'B8'), ('str', '')), (('Planning Metrics', 'B8'), ('n', 'nan'))):
            with self.assertRaises(ValueError):
                reports.require_target({**original, key: value})

    def test_no_rounding_coercion_or_gate_exceptions(self) -> None:
        key = ('Planning Metrics', 'B25')
        blank = ('Conversion Detail', 'A5')
        for other in (('n', '1.00000000000001'), ('str', '1'), ('str', ''), ('e', '#REF!'), None):
            self.assertTrue(reports.differences({key: ('n', '1')}, {key: other}))
        self.assertTrue(reports.differences({key: ('n', '-0')}, {key: ('n', '0')}))
        self.assertTrue(reports.differences({blank: ('str', '')}, {blank: None}))
        self.assertTrue(reports.differences({blank: ('str', '')}, {blank: ('n', '0')}))

    def test_all_conversion_positions_and_provenance(self) -> None:
        self.assertEqual(len(reports.SLOTS), 1210)
        self.assertEqual(len(reports.TRANSFERS), 1144)
        self.assertEqual(sum(reports.COUNTS.values()) - len(reports.GRID), 22725)
        self.assertEqual(reports.TRANSFERS['F58'], ('Income_Targeting', 'B37'))
        self.assertEqual(reports.TRANSFERS['L59'], ('Income_Targeting', 'C29'))
        self.assertEqual(reports.TRANSFERS['M59'], ('Income_Targeting', 'D24'))
        self.assertEqual(reports.TRANSFERS['C57'], ('Income_Targeting', 'C31'))
        self.assertFalse(set(reports.TRANSFERS) & {'F57', 'B56', 'I58', 'S59'})

    def test_only_verified_signed_zero_and_true_blanks_change_on_transfer(self) -> None:
        sheet = reports.DETAIL
        source = {key: ('n', '2') for key in reports.TRANSFERS.values()}
        source[sheet, 'R22'] = ('n', '-0')
        source[sheet, 'F5'] = ('str', '')
        source[reports.TARGET, 'C31'] = ('str', 'Funded')
        target = {(sheet, a): source[key] for a, key in reports.TRANSFERS.items()}
        target[sheet, 'R22'] = ('n', '0')
        target[sheet, 'H58'] = ('n', '4')
        del target[sheet, 'F5']
        submitted = {a: 2. for a in reports.TRANSFERS}
        submitted.update(R22=-0., F5=None, C57='Funded', H58=4)
        live = {a: reports.engine_fixture.encode_cell(submitted.get(a)) for a in reports.SLOTS}
        live['R22'] = 'n 0 0 0 0'
        zeros = {'R22': '1 0 0 0'}
        counted = ['Conversion Detail!R22']
        proof = reports.ledger(source, target, submitted, live, zeros, counted)
        self.assertEqual(proof['unexpected'], {})
        self.assertEqual(len(proof['raw_changes']), 2)
        self.assertEqual(proof['writer_normalizations'], counted)
        self.assertEqual(proof['source_review'], {})
        already_positive = reports.ledger(source, target, dict(submitted, R22=0.), live, {'R22': '0 0 0 0'}, [])
        self.assertFalse(already_positive['unexpected'])
        self.assertIn(counted[0], already_positive['source_review'])
        for raw in (('str', ''), ('n', '-0'), ('n', '0.0'), ('n', '1e-15'), None):
            changed = {**target, (sheet, 'R22'): raw}
            self.assertTrue(reports.ledger(source, changed, submitted, live, zeros, counted)['unexpected'])
        for a in ('V59', 'V56', 'F5', 'H58', 'A59', 'C57'):
            changed = {**target, (sheet, a): ('n', '0')}
            self.assertTrue(reports.ledger(source, changed, submitted, live, zeros, counted)['unexpected'])
        for trace, names, snapshot in (({}, counted, live), (zeros, [], live), (zeros, counted * 2, live),
                                       (zeros, ['Conversion Detail!R23'], live),
                                       (zeros, counted, dict(live, R22='n 1 0 0 0')),
                                       (zeros, counted, dict(live, V56='t '))):
            self.assertTrue(reports.ledger(source, target, submitted, snapshot, trace, names)['unexpected'])

    def test_zero_witness_requires_the_measured_slot_and_exact_prepared_literal(self) -> None:
        readings = ['A5:V55 17 17 1 0 0 0', 'B24:D29 5 2 0 0 0 0', 'B37 0 0 1 0 0 0']
        self.assertEqual(reports.zero_witness(readings), {'R22': '1 0 0 0', 'R59': '0 0 0 0', 'F58': '1 0 0 0'})
        for bad in (readings[:1], ['A5:V55 17 22 0 0 0 0'], ['A5:V55 0 0 1 0 1 0']):
            with self.assertRaises(ValueError):
                reports.zero_witness(readings + bad)
        actual = {'R22': ('n', '0.0'), 'C57': ('str', 'Funded'), 'H58': ('n', '4')}
        expected = {'R22': -0., 'C57': 'Funded', 'H58': 4}
        reports.verify_prepared(actual, expected)
        for bad in ({'R22': ('n', '-0')}, {'H58': ('str', '4')}, {'V56': ('str', '')}):
            with self.assertRaises(ValueError):
                reports.verify_prepared({**actual, **bad}, expected)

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
