"""Exercise the disposable B19 review seam and check its receipt without office automation."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import engine_parity as parity
from input_order import ROWS
import product_review as review
import review_seam
from risk_engine import annual
from workbook_formulas import Cell
import test_risk_conversion_grid as households


def report_formulas() -> dict[str, dict[str, Cell]]:
    """Recreate the pre-denominator report gates from the tracked workbook in memory."""
    from lxml import etree
    import conversion_layout
    import cp4_gate
    import dashboard
    import engine_candidate as candidate
    import engine_context
    import python_baseline
    import report_census
    import risk_presentation
    import tab_cleanup
    from workbook_formulas import X

    tables: dict[str, dict[str, Cell]] = {}
    with review.FormulaView(python_baseline.published_workbook()) as book:
        # The census lists the calculation sheets of today's build. The publication also holds the ten sheets the
        # cutover removed: the census would take them for reports and read all their formulas (over 6 GB).
        shown = {*report_census.REPORT_SHEETS, *report_census.INPUT_SHEETS, *report_census.RESULT_SHEETS,
                 report_census.STATE_SHEET}
        hidden = tuple(sheet for sheet in book.sheetnames if sheet not in shown)
        with patch.object(report_census, 'CALCULATION_SHEETS', hidden):
            found = report_census.census(book)
        zeros = candidate.print_area_cells(book)
        report = candidate.CandidateReport()
        for name in found.cells:
            root = etree.fromstring(book.archive.read(book.parts[name]))
            candidate._expand_shared(root, book, name)
            candidate._gate_sheet(root, book, name, found, set(found.chart_sources.get(name, ())),
                                  zeros.get(name, set()), report)
            conversion_layout.apply(root, name, report)
            tables[name] = {c.attrib['r']: Cell(c.findtext(X + 'f'), None, 'f') for c in root.iter(X + 'c')
                            if c.find(X + 'f') is not None}
    for sheet in candidate.SHOWN_BANNERS:
        tables.setdefault(sheet, {})['B1'] = Cell('Engine_Banner', None, 'f')
    # The tracked workbook is older than the line on Summary (cp6-u2) and the two legal limits on Plan Inputs (cp6-u1).
    tables['Summary'][candidate.RESULT_LINE] = Cell(engine_context.result_formula(), None, 'f')
    tables['Plan Inputs'].update({address: Cell(text, None, 'f') for address, text in candidate.limit_formulas().items()})
    # The tracked workbook is older than the four cells that say when Social Security is paid (cp5-h1-2, cp5-h1-4).
    authored: dict[str, str] = {}
    dashboard.configure(lambda sheet, cell, value, style=None: authored.update({f'{sheet}!{cell}': str(value)}))
    for address in ('Q7', 'Q8', 'Q9', 'Q10'):
        text = authored[f'{dashboard.SHEET}!{address}'].removeprefix('=')
        tables[dashboard.SHEET][address] = Cell(f'IF(Engine_BaseStatus="current",{text},"")', None, 'f')
    # The tab cleanup took cells and a sheet out of the build and added the codes of three paths to Risk Results.
    for sheet, (ranges, _) in tab_cleanup.REMOVED.items():
        for address in cp4_gate.addresses(ranges):
            tables.get(sheet, {}).pop(address, None)
    for sheet in tab_cleanup.REMOVED_SHEETS:
        tables.pop(sheet, None)
    for column, (_, case) in zip('FHJ', risk_presentation.CASES, strict=True):
        text = risk_presentation.display(risk_presentation.result(f'AX{case}')).removeprefix('=')
        tables[risk_presentation.SHEET][f'{column}31'] = Cell(f'IF(Engine_BaseStatus="current",{text},"")', None, 'f')
    return tables


class ReviewControls(unittest.TestCase):
    def test_stale_before_review(self) -> None:
        commands = review.commands({'Summary!B1': 'banner', 'Report_Data!Q2': 'zero'})
        self.assertLess(commands.index('gates stale banner Summary B1'), commands.index('arm'))
        self.assertEqual(len([c for c in commands if c.startswith(f'plan 4 {ROWS[53]} ')]), 2)
        self.assertIn('gates stale zero Report_Data Q2', commands)

        # Only the current-base, positive-rate FI target joins the original report census.
        import engine_denominators
        import python_baseline
        import report_census

        tables = report_formulas()
        # The census follows a calculation sheet by its reads alone: gating one would load 1.6 million formulas.
        self.assertEqual(set(tables) - {*report_census.REPORT_SHEETS, *report_census.INPUT_SHEETS,
                                        *report_census.RESULT_SHEETS}, set())
        # The text of state on three market pages (cp6-freshness), which the tracked workbook does not have either.
        for key, text in review.PAGES.items():
            sheet, _, address = key.partition('!')
            tables[sheet] = {address: Cell(text, None, 'f')}
        # The notes of the early-loss tests came with the funds. The tracked workbook does not have them either.
        for key in ('Risk Results!B38', 'Risk_Settings!A27', 'Summary!B83'):
            sheet, _, address = key.partition('!')
            tables.setdefault(sheet, {})[address] = Cell('IF(Engine_BaseStatus="current",Risk_Data!Z1,"")', None, 'f')
        metrics = tables['Planning Metrics']
        original = metrics['B8'].formula
        assert original is not None
        target = engine_denominators.formula('Planning Metrics', 'B8', original)
        with patch.object(review, 'FormulaView') as view:
            view.return_value.__enter__.return_value.sheet.side_effect = lambda name: tables.get(name, {})
            with self.assertRaisesRegex(ValueError, 'Review census changed'):
                review.gates(python_baseline.published_workbook())
            metrics['B8'] = Cell(target, None, 'f')
            cells = review.gates(python_baseline.published_workbook())
            self.assertEqual(len(cells), 4063)
            self.assertEqual(cells['Planning Metrics!B8'], 'blank')
            self.assertEqual(cells['Summary!B4'], 'line')
            metrics['XFD1'] = metrics.pop('B8')
            with self.assertRaisesRegex(ValueError, 'Review census changed'):
                review.gates(python_baseline.published_workbook())
        commands = review.commands(cells)
        for phase in ('stale', 'live', 'reopened'):
            addresses = [a for line in commands if line.startswith(f'gates {phase} blank Planning~Metrics ')
                         for a in line.split()[4:]]
            self.assertEqual(addresses.count('B8'), 1)

    """Reject absent hooks, stale tails, missing withheld cells and fabricated review metadata."""

    def test_third_decision_is_unposted_after_two_real_years(self) -> None:
        """The Python seam leaves the solver and all subsequent model runs untouched."""
        model = households.household('texas-example')
        original = annual.solve_funding_recorded
        view = review.expected(model)
        self.assertIs(annual.solve_funding_recorded, original)
        self.assertEqual(len(model.run(model.baseline_returns, audit=True).years), 60)
        self.assertEqual(view.review, 7)
        self.assertEqual(len(view.cells), 58968)
        self.assertEqual(sum(value is not None for value in view.cells.values()), 1163)
        actual = {col: value for (sheet, row, col), value in view.cells.items()
                  if sheet == 'Funding_Detail' and row == 7 and value is not None}
        self.assertEqual(actual, {'A': 2029., 'C': 'Needs review', 'AS': 'StepBudget', 'AT': 13.,
                                  'L': 1., 'AU': 'local quote budget'})

    def test_private_driver_injects_only_the_selected_year(self) -> None:
        """Never ship or install a replacement workbook module in the application profile."""
        with TemporaryDirectory() as scratch, patch.object(parity, 'install_profile') as installed:
            review.install(Path(scratch))
        sources = installed.call_args.args[1]
        self.assertEqual(set(sources), {'EngineStateDriver', 'ParityCodec'})
        driver = sources['EngineStateDriver']
        for name in ('EngineWalk', 'EngineYear'):
            self.assertEqual(driver.count(f'library.replaceByName("{name}", reviewCode)'), 1)
        self.assertIn('EngineWalk_TestReview', driver)
        self.assertIn('EngineYear_TestCalendar', driver)
        self.assertIn('2029', driver)
        self.assertIn('MacroExecutionMode', driver)
        self.assertIn('review.xlsx', driver)
        review_seam.assert_unarmed(parity.loader_sources())
        for bad in ('', driver, driver + driver):
            with self.assertRaises(ValueError):
                review.instrument(bad)

    def test_hiding_is_checked_both_live_and_reopened(self) -> None:
        """A missing observation, a leaked zero and a missing banner are observable failures."""
        cells = {'Summary!B8': 'blank', 'Report_Data!Q2': 'zero', 'Report_Data!A2': 'chart',
                 'Annual Detail!B1': 'banner'}
        lines = [f'{kind} {key}' for key, kind in cells.items()]
        self.assertEqual(review.withheld(lines, cells), {'blank': 1, 'zero': 1, 'chart': 1, 'banner': 1})
        for bad in [lines[:-1], lines + lines[:1], ['zero Summary!B8', *lines[1:]],
                    ['blank Summary!B9', *lines[1:]]]:
            with self.assertRaises(ValueError):
                review.withheld(bad, cells)

    def test_reopen_never_normalizes_a_missing_or_different_value(self) -> None:
        """Refuse a lost blank or materially changed numeric result in the persisted prefix."""
        self.assertFalse(review.saved_change(None, None))
        self.assertFalse(review.saved_change(2029, 2029.))
        for pair in ((0., None), (None, 0.), ('StepBudget', ''), (1., 1.01), (0., 1e-14), (1., True)):
            with self.assertRaises(ValueError):
                review.saved_change(*pair)

    def test_full_receipt_rejects_stale_tail_and_posted_review_counters(self) -> None:
        """Check all seven rectangular receipts, not just the six populated review fields."""
        import candidate_layout
        from conversion_reference import detail_cells
        from engine_fixture import encode_cell

        model = households.household('texas-example')
        view = review.expected(model)
        comparison = detail_cells(model.plan_inputs)
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            for tag in ('prior', 'live', 'reopened'):
                (root / f'{tag}-conversion.txt').write_text(''.join(
                    encode_cell(comparison['Conversion Detail', f'{col}{row}']) + '\n'
                    for row in range(5, 60) for col in 'ABCDEFGHIJKLMNOPQRSTUV'))
            for sheet, columns in candidate_layout.headers().items():
                text = ''.join(encode_cell(view.cells[sheet, row, col]) + '\n'
                               for row in range(5, 131) for col, _ in columns)
                for tag in ('live', 'reopened'):
                    (root / f'{tag}-{sheet}.txt').write_text(text)
            counts = review.check_ledgers(root, view, comparison)
            self.assertEqual(counts['blank_base_cells'], 57805)
            self.assertEqual(counts['save_changes'], [])
            for tag, row, column in [('live', 7, 15), ('reopened', 130, 1)]:
                target = root / f'{tag}-Funding_Detail.txt'
                original = target.read_text()
                lines = original.splitlines()
                index = (row - 5) * len(candidate_layout.headers()['Funding_Detail']) + column - 1
                self.assertEqual(lines[index], 'b')
                lines[index] = encode_cell(0.)
                target.write_text('\n'.join(lines) + '\n')
                with self.assertRaises(ValueError):
                    review.check_ledgers(root, view, comparison)
                target.write_text(original)

    def test_review_status_requires_the_exact_prefix_and_no_current_comparison(self) -> None:
        """A successful plan followed by a review must replace the year count and expire the comparison."""
        state = {'B2': 'review', 'B3': review.BANNER, 'B6': 2029., 'B7': 'StepBudget', 'B8': 3., 'B9': 35.,
                 'B10': 37., 'B101': 'stale', 'B102': review.BANNER}
        with TemporaryDirectory() as tmp, patch.object(review.market_transaction, 'parse') as parser:
            folder = Path(tmp)
            (folder / 'reopened.txt').touch()
            cells = {('Engine_State', key): value for key, value in state.items()}
            parser.return_value = ('protected 111', cells)
            self.assertEqual(review.read_state(folder, 'reopened'), 'protected 111')
            for key, value in [('B2', 'current'), ('B6', 2028.), ('B8', 61.), ('B10', 95.), ('B101', 'current')]:
                parser.return_value = ('protected 111', {**cells, ('Engine_State', key): value})
                with self.assertRaisesRegex(ValueError, 'unexpected review state'):
                    review.read_state(folder, 'reopened')
