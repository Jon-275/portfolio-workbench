"""End-state 5 of design K-6: the base context on the engine candidate.

Two classes. ``ContextGeneratorTest`` needs no workbook: the segment branches and their
Python copy, the chunks, the status precedence, the banner, the cap rows and the block
sources. ``CandidateContextTest`` reads the built candidate (``engine_candidate_workbook``):
the closure census (B4) and its mutant, the chunk count and the longest chunk at build
values, the generated order, the 15-digit entry count and the ``Rules`` pin. It fails, never
skips, when no candidate is built.

Not built here, each named: the reader refusal census of B7b (K-6a builds its Python side,
K-6d maps it to the reader); the 15-digit entry count on every end-state 1 plan (K-6d writes
those plans); the reader's own load order (K-6d's ``EngineSheetRead``; here the generated
order is pinned to the registry's block order, which the reader follows).
"""

from __future__ import annotations

from collections import Counter
import re
import unittest

import engine_candidate
import engine_candidate_workbook
import engine_context as ec
from engine_context import (
    BANNERS, CAP_OK, MAX_CHUNK_TEXT, MAX_FORMULA, RULES, STATES, ClosureError, block_areas, cap_cells,
    chunk_formulas, closure, plan_rows, segment, segment_formula, status_formula,
)
from filing_profile import PROFILE_ROW
from input_order import ENTRIES
from irmaa_history import HISTORY
from risk_engine.money_cap import EXPENSE_ROWS, MONEY_ROWS, STAGED_MONEY_ROWS
from risk_engine.plan_inputs import load_plan_inputs
from risk_engine.scenario import SCENARIO_INPUT_ROWS
from vba_modules import ENGINE
from workbook_formulas import Cell, FormulaError, FormulaView, column_letter, references

# The K-1 value set (``engine_fixture_workbook``): values that read the same in some way.
K1_VALUES: tuple[tuple[object, bool], ...] = (
    (None, False), ('', False), (True, False), ('TRUE', False), (1, False), (0, False), (False, False),
    ('1', False), ('0', False), (1, True), (0, True), ('', True), (True, True), (1e-300, False),
    (-0.0, False), (123456789012345.0, False), (0.1, False), ('a|b', False), ('n1', False),
)


class ContextGeneratorTest(unittest.TestCase):
    """The generator's own rules, with no workbook."""

    def test_segments_tell_apart_every_k1_value(self) -> None:
        """B5: distinct values, and a literal and a formula of equal value, never share a segment."""
        shown = [segment(value, formula=formula) for value, formula in K1_VALUES]
        self.assertNotIn(None, shown[:-1])
        self.assertEqual(len(set(shown)), len(shown), shown)
        self.assertEqual(segment(None), 'vb|')
        self.assertEqual(segment(True, formula=True), 'fl1|')
        self.assertEqual(segment('ab'), 'vt2:ab|')
        self.assertEqual(segment(100000.0), 'vn1.00000000000000E+05|')

    def test_a_number_past_fifteen_digits_is_an_error(self) -> None:
        """2.3: an entry its 15-digit text does not give back makes the segment, so the context, an error."""
        self.assertIsNone(segment(0.1 + 0.2))
        self.assertIsNone(segment(2910.962001853568))
        self.assertTrue(ec.exact_at_fifteen_digits(2910.96200185357))
        self.assertTrue(ec.exact_at_fifteen_digits('2910.962001853568'))

    def test_segment_formula_has_every_branch_and_the_guard(self) -> None:
        """B5: the formula marker, each kind branch in order, the 15-digit guard and the end mark."""
        formula = segment_formula("'Plan Inputs'!$C$9")
        self.assertTrue(formula.startswith("IF(_xlfn.ISFORMULA('Plan Inputs'!$C$9),\"f\",\"v\")&"))
        positions = [formula.index(f'{test}(') for test, *_ in ec.SEGMENT_BRANCHES]
        self.assertEqual(positions, sorted(positions))
        self.assertIn("""IF(SIGN('Plan Inputs'!$C$9-TEXT('Plan Inputs'!$C$9,"0.00000000000000E+00")),NA(),""", formula)
        self.assertTrue(formula.endswith('&"|"'))
        self.assertLess(len(formula), MAX_FORMULA)

    def test_chunks_keep_order_and_length(self) -> None:
        """Chunks hold every segment once, in order, each formula at most ``MAX_FORMULA`` characters."""
        references = [f'E{row}' for row in range(2, 1502)]
        chunks = chunk_formulas(references)
        self.assertTrue(chunks[0].startswith(f'"{ec.CONTEXT_PREFIX}"&'))
        self.assertTrue(all(len(chunk) <= MAX_FORMULA for chunk in chunks))
        joined = '&'.join(chunks).split('&')[1:]
        self.assertEqual(joined, references)

    def test_status_precedence(self) -> None:
        """invalid > none > stale > review > current; an error anywhere lands in invalid."""
        self.assertEqual(STATES, ('invalid', 'none', 'stale', 'review', 'current'))
        formula = status_formula(6)
        positions = [formula.index(f'"{state}"') for state in STATES]
        self.assertEqual(positions, sorted(positions))
        self.assertTrue(formula.startswith('IFERROR(') and formula.endswith(',"invalid")'))
        self.assertIn('SUMPRODUCT(--EXACT(Engine_LiveContext,Engine_BaseContext))<>6', formula)

    def test_live_error_diagnostics(self) -> None:
        """Both the failed input and its consuming block have to survive Calc's numeric error coercion."""
        direct = ('Tax_Tables', 'B6')
        self.assertEqual(ec.input_error(direct, (direct,)), 'IF(ISERROR(Tax_Tables!$B$6),"Tax_Tables!B6","")')
        formula = ec.input_error(('Inputs', 'B25'), (('Plan Inputs', 'D28'), ('Plan Inputs', 'F28')))
        for token in ('Inputs!B25', 'ISERROR(Inputs!$B$25)', 'formula', 'Plan Inputs!D28', 'Plan Inputs!F28',
                      "ISERROR('Plan Inputs'!$D$28)", "ISERROR('Plan Inputs'!$F$28)"):
            self.assertIn(token, formula)
        self.assertIn('Engine_InputErrors', ec.INPUTS_READY)
        self.assertIn('LEN(Engine_LiveContext)>32767', ec.status_formula(6))

    def test_all_python_whitespace_is_rejected_for_a_name(self) -> None:
        self.assertEqual(set(ec.NAME_WHITESPACE), {chr(i) for i in range(0x110000) if chr(i).isspace()})
        self.assertIn('SUBSTITUTE(', ec.name_ready())
        self.assertIn('Inputs!$B$7', ec.name_ready())
        self.assertIn('\u00a0', ec.name_ready())
        self.assertIn(ec.name_ready(), ec.INPUTS_READY)

    def test_banner_for_each_state(self) -> None:
        """Each state but current has its banner text; current shows none."""
        formula = ec.banner_formula()
        for state in ('invalid', 'none', 'stale'):
            self.assertIn(BANNERS[state], formula)
        self.assertIn('Later years are not shown.', formula)
        self.assertTrue(formula.endswith(',""))))'))

    def test_cap_rows_equal_money_cap(self) -> None:
        """B17: the cap cells cover the money rows and the expense cells, and VBA's rows agree."""
        formulas = '\n'.join(formula for _, formula in cap_cells())
        for row in MONEY_ROWS:
            self.assertIn(f'Inputs!$B${row}', formulas)
        for row in EXPENSE_ROWS:
            self.assertIn(f'Inputs!$C${row}', formulas)
        self.assertIn(CAP_OK, ec.cap_check_formula())
        plan = next(module for module in ENGINE if module.name == 'EnginePlan').path.read_text(encoding='ascii')
        body = plan.split('Function IsMoneyRow', 1)[1].split('IsMoneyRow = True', 1)[0]
        rows: set[int] = set()
        for first, last in re.findall(r'\b([0-9]{1,3})(?: To ([0-9]{1,3}))?\b', body.split('Case', 1)[1]):
            rows.update(range(int(first), int(last or first) + 1))
        self.assertEqual(rows, {*MONEY_ROWS, *STAGED_MONEY_ROWS})
        # The status of a staged row refuses more than the cap, so no cap cell reads one.
        self.assertFalse([row for row in STAGED_MONEY_ROWS if f'Inputs!$B${row}' in formulas])

    def test_plan_mask_is_what_the_python_reader_reads(self) -> None:
        """Scope item 6: the Plan row mask is generated from what ``_entered`` reads, not typed."""
        history = {row for entry in HISTORY for row in (entry.magi, entry.status, entry.year)}
        expected = {4, PROFILE_ROW, 130, 131, 132} | (set(SCENARIO_INPUT_ROWS) - {122, 123}) | history
        expected |= set(range(143, 154))
        self.assertEqual(set(plan_rows()), expected)
        self.assertEqual(list(plan_rows()), sorted(expected))

    def test_generated_reader_mapping(self) -> None:
        """The packaged reader takes the exact resolved rows and five named rectangles."""
        source = next(item.path for item in ENGINE if item.name == 'EngineSheetRead').read_text(encoding='ascii')
        self.assertIn(ec.reader_mapping(), source)
        self.assertEqual(source.count('Private Function PlanEntry('), 1)
        self.assertEqual(source.count('Private Sub ReadBaseAreas('), 1)
        self.assertIn('EnginePlan_LoadBase', source)
        self.assertIn('LoadExpenses held', source)
        self.assertNotIn('Engine_In_Market', source)
        self.assertNotIn('Engine_In_Samples', source)

    def test_product_market_reader(self) -> None:
        """The sixth block follows the typed store, without view or sample data and without a reload."""
        import engine_market_layout as layout

        reader = next(item.path for item in ENGINE if item.name == 'EngineSheetRead').read_text('ascii')
        self.assertIn(layout.reader_mapping(), reader)
        self.assertEqual(layout.SETTING_ROWS, (*range(5, 10), *range(29, 37), *range(14, 27)))
        prepare = reader.split('Public Function EngineSheetRead_PrepareMarket(', 1)[1].split('End Function', 1)[0]
        self.assertLess(prepare.index('EngineSheetRead_PrepareBase()'), prepare.index('EngineInputs_AddBlock("Market"'))
        self.assertIn('EngineInputs_PutFlag', prepare)
        self.assertIn('EngineInputs_Clear', prepare.split('Discard:', 1)[1])
        check = reader.split('Public Sub EngineSheetRead_CheckMarket(', 1)[1].split('End Sub', 1)[0]
        self.assertIn('EngineSheetRead_RefreshMarket', check)
        self.assertIn('EngineSheetRead_Matches', check)
        self.assertIn('vbBinaryCompare', check)
        self.assertIn('marketValues(k)', check)
        self.assertNotIn('EngineInputs_', check)
        self.assertNotIn('EnginePlan_', check)
        self.assertIn('EngineSheetRead_Owns(area, sheetLabel)', reader)
        self.assertIn('ThisWorkbook.Names(areaLabel).RefersTo', reader)
        self.assertNotIn('"Engine_MarketContext"', reader)

    def test_profile_and_expense_sources(self) -> None:
        """The source of a literal is the ordered input sheet, before its authored relay."""
        from filing_profile import SINGLE_DORMANT_INPUTS
        import input_order

        reader = next(item.path for item in ENGINE if item.name == 'EngineSheetRead').read_text(encoding='ascii')
        for r, value in SINGLE_DORMANT_INPUTS.items():
            self.assertIn(f'    held({r}, 1) = {value}#', reader)
        for r in range(75, 83):
            for c in 'BC':
                self.assertIn(input_order.relay(f'{c}{r}').replace('"', '""'), reader)
        self.assertIn('ValidateExpenseLinks held, expressions, literalValues, literalExpressions', reader)
        self.assertIn('ApplySingleDefaults held', reader)

    def test_product_policy_sources(self) -> None:
        """All non-sheet values and catalog addresses must come from the independent registers."""
        import base_policy_source

        reader = next(item.path for item in ENGINE if item.name == 'EngineSheetRead').read_text(encoding='ascii')
        self.assertIn(base_policy_source.render(), reader)
        self.assertIn('EngineStatePolicy_Admitted(code)', reader)
        self.assertIn('If ready <> EngineFacts_YearTotal() + 1 Then', reader)
        self.assertIn('EngineYear_SetConstants settings, 2', reader)
        self.assertIn('EngineLegal_SetConstants settings(1)', reader)
        self.assertIn('EngineStatePolicy_SetLaw law, 90', reader)
        self.assertEqual(len(base_policy_source.catalog_entries()), 19)
        self.assertIn(ec.catalog_ready(), ec.INPUTS_READY)
        numeric = [(cell, value) for cell, value in ec.catalog_entries() if isinstance(value, int)]
        self.assertTrue(numeric)
        for address, value in numeric:
            ref = f'{ec.LAW_SHEET}!{ec.absolute(address)}'
            self.assertIn(f'ISNUMBER({ref}),SIGN({ref}-{value})=0', ec.catalog_ready())

    def test_bad_range_bounds_never_disappear_from_the_graph(self) -> None:
        """An invalid source cannot look like a literal because its rectangle iterates zero cells."""
        for address in ('B3:B2', 'B2:A3', 'B3:A2', 'A0', 'XFE1', 'A1048577', 'B:A', '3:2',
                        '0:1', 'XFD:XFE', '1048576:1048577'):
            with self.subTest(address=address), self.assertRaises(FormulaError):
                references('SUM(' + address + ')', ec.STATE_SHEET)
        edge, = references('$XFD$1048576', ec.STATE_SHEET)
        self.assertEqual(list(edge.cells()), ['XFD1048576'])

    def test_the_mix_block_is_every_fund_entry_and_watched_text(self) -> None:
        """Each cell an engine makes the mix from is a source of the block, as it stands on its own sheet."""
        import fund_layout

        cells = ec.block_cells(FormulaView.__new__(FormulaView), {})['Mix']
        self.assertEqual(len(cells), len(set(cells)))
        entries = {(sheet, cell) for sheet, held in fund_layout.entry_cells().items() for cell in held}
        names = {*((fund_layout.ASSET_SHEET, cell) for cell in fund_layout.MIX_NAME_CELLS),
                 *((fund_layout.FUND_SHEET, f'B{row}') for row in fund_layout.OWN_ROWS)}
        self.assertEqual(set(cells), entries - names | set(fund_layout.watch_cells()))
        # Five entries a listed fund, ten a fund of one's own, and the texts of the listed figures, seven funds to a cell.
        self.assertEqual(Counter(sheet for sheet, _ in cells), {'Asset_Allocation': 10 + 3 * 40 + 5, 'Fund_List': 35 * 5 + 8 * 10 + 5})

    def test_each_listed_fund_is_in_one_watched_text(self) -> None:
        """The texts of the listed figures are joined a few funds to a cell. No fund is left out and none is held twice."""
        import fund_layout
        import fund_plan

        groups = fund_layout.watch_groups()
        self.assertEqual([row for _, rows in groups for row in rows], list(fund_layout.LISTED_ROWS))
        self.assertEqual({len(rows) for _, rows in groups}, {fund_layout.WATCH_GROUP})
        written: dict[tuple[str, str], str] = {}
        fund_plan.configure_list(lambda sheet, address, value, *rest: written.__setitem__((sheet, address), value))
        watch = fund_layout.USED['watch']
        for cell, rows in groups:
            with self.subTest(cell):
                self.assertEqual(written[fund_layout.FUND_SHEET, cell], '=' + '&";"&'.join(f'${watch}{row}' for row in rows))
        for row in fund_layout.LISTED_ROWS:
            text = written[fund_layout.FUND_SHEET, f'{watch}{row}']
            # The ticker, the type, the five figures, the early-loss answer and the state-tax answer of the fund's own row.
            self.assertEqual([part for part in (*(f'${column}{row}' for column in 'ACDEFGHM'), f'${fund_layout.STATE_COLUMN}{row}') if part not in text], [])
        # The joined texts stand in the last of the hidden columns, so no person sees or changes them.
        self.assertEqual((fund_layout.HIDDEN_COLUMNS[0], fund_layout.HIDDEN_COLUMNS[1]), (fund_layout.USED['entered'], fund_layout.WATCHED))
        # The helpers of a long formula start in the column after them, where nothing of the fund list stands.
        import formula_split

        after = fund_layout.get_column_letter(ec.column_index(fund_layout.WATCHED) + 1)
        self.assertEqual(formula_split.HELPER_CELLS[fund_layout.FUND_SHEET], f'{after}1')

    def test_blocks_follow_the_registry(self) -> None:
        """The blocks are read in the registry's order, and Rules are the four build constants."""
        self.assertEqual(tuple(block_areas()), tuple(block for block in ec.BASE_BLOCKS if block != 'Mix'))
        self.assertEqual(ec.registry_blocks()[:len(ec.BASE_BLOCKS)], ec.BASE_BLOCKS)
        self.assertEqual(RULES, (('real_wage_growth', False), ('benefit_floor', True), ('retained_basis', True),
                                 ('dated_history', True)))

    def test_fixture_shares_the_branches(self) -> None:
        """K-1's fixture and the candidate use one set of kind markers."""
        import engine_fixture_workbook

        self.assertIs(engine_fixture_workbook.SEGMENT_BRANCHES, ec.SEGMENT_BRANCHES)


def long_formula_helpers(view: FormulaView) -> set[tuple[str, str]]:
    """The helper cells of the candidate's long formulas (unit K9-6), which the graphs count apart."""
    return {(sheet, reference.replace('$', '')) for sheet in view.sheetnames
            for reference in engine_candidate.formula_parts(view, sheet)}


class CandidateContextTest(unittest.TestCase):
    """The context on the built candidate. A missing candidate fails these tests."""

    view: FormulaView

    @classmethod
    def setUpClass(cls) -> None:
        """Open the candidate for this tree."""
        cls.view = FormulaView(engine_candidate_workbook.candidate())

    @classmethod
    def tearDownClass(cls) -> None:
        """Close the candidate."""
        cls.view.close()

    def test_scoped_base_order(self) -> None:
        """Check dependencies of the state cells and derived inputs, not Excel execution or report freshness."""
        from collections import Counter
        import base_calculation_order as order

        graph = order.precedents(self.view)
        helpers = long_formula_helpers(self.view)
        # The tab cleanup took out 78 cells of the 39 law figures here, 93 of the market list and 6 sums of Tax_Tables.
        # The market list then took the 11 entry rows and 98 law figures of v1.8.0: two cells each, and 7 chunks.
        # The fund list took the 90 Mix cells of the state sheet away, and brought the figures of 40 funds, the plan's ten rows and
        # an identity cell for each of the 330 fund and mix entries and the 37 watched texts, in the context and in the market list.
        # VXF, BNDX and VGIT brought 51 cells of their rows and 15 entries. The texts of the listed figures are now joined seven
        # funds to a cell: 5 cells more on Fund_List, and 10 watched texts where there were 37, so Engine_State holds 49 cells fewer.
        self.assertEqual(Counter(s for s, _ in set(graph) - helpers), {
            'Inputs': 478, 'Fund_List': 608 + 80 + 51 + 5, 'Asset_Allocation': 553, 'Tax_Tables': 46 - 6, 'Engine_State': 4736 + 162 - 49})
        self.assertEqual(Counter(s for s, _ in set(graph) & helpers), {'Engine_State': 92, 'Inputs': 63, 'Asset_Allocation': 38})
        for chain in (
            [('Inputs', 'B15'), ('Asset_Allocation', 'B94'), ('Asset_Allocation', 'A16'), ('Inputs', 'B71')],
            [('Inputs', 'B136'), ('Tax_Tables', 'B281'), ('Tax_Tables', 'H284'), ('Inputs', 'B129')],
        ):
            chain.extend([('Inputs', 'B70'), (ec.STATE_SHEET, 'B4')])
            for source, dependent in zip(chain, chain[1:]):
                # A long formula reads some of its sources through its helper cells.
                read, seen = set(graph[dependent]), set()
                while read & helpers - seen:
                    seen |= read & helpers
                    read |= {source for helper in seen for source in graph[helper]}
                self.assertIn(source, read)
        visits = ('Inputs', 'Fund_List', 'Asset_Allocation', 'Tax_Tables', 'Inputs', 'Engine_State')
        self.assertFalse(order.unresolved(graph, visits))
        for i in range(len(visits)):
            with self.subTest(omit=i):
                self.assertIn((ec.STATE_SHEET, 'B2'), order.unresolved(graph, visits[:i] + visits[i + 1:]))

    def test_scoped_report_order(self) -> None:
        """Trace the VBA visits: the base visits settle the market identity, the later ones the reports."""
        from collections import Counter
        from pathlib import Path
        import base_calculation_order as order

        source = (Path(__file__).resolve().parents[1] / 'tools/vba/engine/EngineSheetRead.bas').read_text('ascii')
        body = source.split('Public Sub EngineSheetRead_Refresh(', 1)[1].split('End Sub', 1)[0]
        reports = source.split('Private Sub RefreshReports(', 1)[1].split('End Sub', 1)[0]
        self.assertIn('RefreshReports reports', body)
        first = re.findall(r'^    RefreshSheet "([^"]+)"$', body, re.M)
        later = re.findall(r'^    RefreshSheet "([^"]+)", refresh$', reports, re.M)
        self.assertEqual(first, ['Inputs', 'Fund_List', 'Asset_Allocation', 'Tax_Tables', 'Inputs', 'Engine_State'])
        graph, readers = order.report_precedents(self.view)
        # The last 67 are the formulas of the 11 input rows that cp4-l1a1 placed, and their checks by cp4-l1a2. The
        # context segments of their 33 entry cells and their 11 error checks are in the first and the third number,
        # and so are the segment and the error check of each of the 98 law figures (cp4-l2b).
        helpers = long_formula_helpers(self.view)
        # Task cp5-h7-a added 21 formulas (see test_cutover_phase_5) and six helpers; the reports read five of those.
        # Task cp5-c1 added four: the checks of two HSA rows, and the notice of unused HSA money in two places.
        # Task cp5-h5b added five helpers: the past-return check, Inputs!B142, is split into more parts.
        # Task cp5-h4-4 added eight: the notice of last year's wages and its parts, and the two cells of Plan Inputs that show it.
        # Task cp5-h4-5 added ten: the notice of the HSA coverage and its parts, what the report pages show of all notices, and a cell of Plan Inputs.
        # Task cp5-h1-1 added one helper: the core checks, Inputs!B71, also ask for a claim age from 62 to 70.
        # Task cp5-h1-2 added three formulas and eight helpers of Summary!B58, and took out two (see test_cutover_phase_5).
        # Task cp5-h1-3 added one formula, the label of the primary's benefit on Summary (B145), and no helper.
        # Task cp5-h1-4 added six: the notice of withheld benefits and its parts, its cell of Plan Inputs, and two counts on Report_Data.
        # The tab cleanup added the three path codes and took out what tab_cleanup.FORMULAS counts for the sheets of this graph.
        # Task cp6-u2 added the result line of Summary, and cp6-u1 two ages and two limits on Plan Inputs.
        # The fund list added 2,641: see test_scoped_base_order, and the text of the funds in the printed plan.
        # The Treasury answers added 267: 88 on Fund_List, 17 on Asset_Allocation, 162 on Engine_State.
        # VXF, BNDX and VGIT added 16: see test_scoped_base_order, and their texts in the printed plan.
        self.assertEqual(len(set(graph) - helpers), 6635 + 1 + 797 + 42 + 1559 + 67 + 21 + 4 + 8 + 10 + 3 - 2 + 1 + 6 + 1 + 4
                         - 78 - 93 - 6 - 386 - 1 + 3 + 225 + 2641 + 267 + 16)
        self.assertEqual(Counter(s for s, _ in set(graph) & helpers),
                         {'Engine_State': 92, 'Inputs': 71, 'Summary': 5 + 8, 'Asset_Allocation': 38})
        self.assertEqual({s: Counter(t for t, _ in set(items) - helpers) for s, items in readers.items()}, {
            'Risk_Data': {'Summary': 65, 'Risk Results': 768 + 4, 'Report_Data': 378, 'Risk_Settings': 2}})
        self.assertEqual({s: sorted(set(items) & helpers) for s, items in readers.items()}, {
            'Risk_Data': [('Summary', 'O12'), ('Summary', 'O13'), ('Summary', 'O3')]})
        self.assertFalse(order.unresolved(graph, first + later))
        # The market identity is on the state sheet, so the base visits settle it before any report visit.
        controls = order.market_controls(self.view)
        self.assertEqual(Counter(s for s, _ in set(controls) - helpers), {
            # The check of a birth month reads the survivor's share of the benefit, Inputs!B55 (cp5-h1-4).
            # VXF, BNDX and VGIT: see test_scoped_base_order. The market list holds 25 cells fewer.
            'Engine_State': 2396 + 82 - 25, 'Inputs': 477 + 1, 'Fund_List': 608 + 80 + 51 + 5, 'Asset_Allocation': 553, 'Tax_Tables': 46 - 6})
        self.assertEqual(Counter(s for s, _ in set(controls) & helpers), {'Engine_State': 36, 'Inputs': 63, 'Asset_Allocation': 38})
        self.assertFalse(order.unresolved(controls, first))
        for i in range(len(first)):
            with self.subTest(omit=i):
                self.assertIn((ec.STATE_SHEET, 'AL3'), order.unresolved(controls, first[:i] + first[i + 1:]))
        self.assertFalse({'Trial_Inputs', 'Market_Paths'} & set(first + later))
        self.assertLess(later.index('Risk_Trials'), later.index('Risk_Data'))
        self.assertLess(later.index('Risk_Data'), later.index('Risk_Settings', later.index('Risk_Data')))
        self.assertIn('RefreshSheet "Funding_Path_Data", False', reports)
        for cell in ('KA8', 'KB8', 'KA1007', 'KB1007'):
            self.assertTrue(self.view.cell('Risk_Trials', cell).is_formula, cell)
        for removed in ('Planning Metrics', 'Risk_Data', 'Report_Data', 'Income_Targeting'):
            with self.subTest(removed=removed):
                missing = order.unresolved(graph, first + [sheet for sheet in later if sheet != removed])
                self.assertTrue(any(s != removed for s, _ in missing))

    def test_path_view_is_visible_blank_and_bound(self) -> None:
        """Check the stored key separately from its user-editable selector."""
        from xml.etree import ElementTree
        import engine_view_layout as layout

        self.assertEqual({k: self.view.names[k] for k in layout.names()}, layout.names())
        book = ElementTree.fromstring(self.view.archive.read('xl/workbook.xml'))
        sheet = book.find('.//{*}sheet[@name="Path_Ledger"]')
        self.assertEqual(sheet.get('state', 'visible'), 'visible')
        root = ElementTree.fromstring(self.view.archive.read(self.view.parts[layout.SHEET]))
        self.assertEqual(root.find('{*}sheetProtection').get('sheet'), '1')
        self.assertEqual(self.view.cell(layout.SHEET, 'B3').value, 1)
        # Over 800 characters, so its arguments are in helper cells (unit K9-6) and it is read whole.
        self.assertEqual(engine_candidate.whole_formula(self.view, layout.SHEET, 'H3'), layout.status_formula())
        self.assertLessEqual(len(root.find('.//{*}c[@r="H3"]/{*}f').text), ec.MAX_FORMULA)
        empty = {f'{col}{row}' for col in 'ABCDEFGH' for row in range(7, 132)} | {'K3', 'L3', 'M3', 'N3'}
        cells = {cell.get('r'): cell for cell in root.findall('.//{*}sheetData/{*}row/{*}c')}
        self.assertEqual(len(empty.intersection(cells) - {'K3', 'L3', 'M3', 'N3'}), 1000)
        self.assertFalse([address for address in empty if address in cells and len(cells[address])])

    def test_market_reader_names_and_snapshot(self) -> None:
        """The live key and writable rectangles resolve to the original native capture layout."""
        import engine_market_layout as layout

        names = layout.names(self.view)
        self.assertEqual(names, {
            'Engine_Out_MarketTrials': 'Risk_Trials!$B$8:$JZ$2040',
            'Engine_Out_MarketIDs': 'Risk_Trials!$A$8:$A$2040',
            'Engine_Out_MarketHeader': 'Risk_Data!$Z$6:$Z$7',
            'Engine_Out_MarketDetails': 'Risk_Data!$Z$9:$Z$14',
            'Engine_Out_MarketPaths': 'Funding_Path_Data!$B$8:$GBH$10',
            'Engine_Out_MarketPathIDs': 'Funding_Path_Data!$A$8:$A$10',
            'Engine_LiveMarketContext': 'Engine_State!$BB$3',
            'Engine_MarketContext': 'Risk_Data!$Z$8',
            'Engine_MarketStatus': 'Risk_Data!$Z$1',
            'Engine_MarketReady': 'Engine_State!$AL$3'})
        self.assertEqual({k: self.view.names[k] for k in names}, names)
        risk = load_plan_inputs(self.view.path).risk
        expected = [risk.stress_years, *risk.guardrail, risk.return_basis, risk.pairs, risk.seed,
                    risk.volatility, int(risk.vary_inflation), risk.inflation_sd, risk.persistence,
                    risk.inflation_lower, risk.inflation_upper, *risk.stress_returns]
        self.assertEqual([self.view.cell('Risk_Settings', f'B{r}').value for r in layout.SETTING_ROWS], expected)
        with FormulaView(self.view.path) as mutated:
            mutated.local_names['Risk_Trials', 'RiskTrialResults'] = 'Risk_Trials!$B$8:$KA$2040'
            with self.assertRaises(ValueError):
                layout.names(mutated)

    def test_fixed_rank_display_reads_only_committed_ids(self) -> None:
        """All representative paths use the committed M14 order even after a save."""
        import engine_market_ranks as ranks
        for i, check in enumerate(ranks.rank_checks()):
            place = f'Z{i + 12}'
            witness = self.view.cell('Risk_Data', place)
            self.assertFalse(witness.is_formula)
            self.assertIsNone(witness.value)
            self.assertEqual(self.view.cell('Risk_Data', f'Z{i + 41}').formula, check)
            for col in 'GHIJKLMNOPQRSTUVWXYZ':
                formula = self.view.cell('Risk_Data', f'A{col}{i + 5}').formula
                self.assertEqual(formula.count(f'$Z${i + 12}'), 2)
                self.assertNotIn('MATCH(', formula)
        self.assertNotIn('$KA$', self.view.cell('Risk_Data', 'Z1').formula)

    def test_market_key_covers_every_setting(self) -> None:
        """Drop each risk literal in turn. A key with missing market inputs must be refused."""
        import engine_market_layout as layout

        with FormulaView(self.view.path) as mutated:
            formulas = mutated.sheet(layout.HOME)
            for row in layout.SETTING_ROWS:
                address, = [a for a, cell in formulas.items() if a.startswith('BB') and cell.formula
                            and f'Risk_Settings!B{row})' in cell.formula]
                old = formulas[address]
                try:
                    formulas[address] = Cell('0', None, 'f')
                    with self.subTest(row=row), self.assertRaises(ValueError):
                        layout.names(mutated)
                finally:
                    formulas[address] = old

    def test_market_key_covers_every_base_entry(self) -> None:
        """An entry that makes the plan out of date also makes the market batch out of date, but for the scenario names."""
        reached: set[tuple[str, str]] = set()
        pending = [('Engine_State', 'BB3')]
        while pending:
            sheet, address = node = pending.pop()
            if node in reached:
                continue
            reached.add(node)
            cell = self.view.cell(sheet, address)
            if cell.is_formula:
                pending.extend((item.sheet, found) for item in references(cell.formula, sheet, self.view)
                               for found in item.cells())
        entries = closure(self.view).entries
        self.assertGreater(len(entries), 900)
        self.assertEqual(sorted(set(entries) - reached),
                         [('Plan Inputs', ENTRIES[f'{column}7']) for column in 'DEF'])

    def test_order_rejects_an_unexpected_read_or_cycle(self) -> None:
        """A report input, oversized range or circular state formula cannot silently pass the schedule."""
        import base_calculation_order as order

        for formula in ('Summary!A1', 'Income_Targeting!B5', 'Inputs!A:A', 'B2', 'MissingName', 'SUM(B3:B2)'):
            with self.subTest(formula=formula), FormulaView(self.view.path) as view:
                state = dict(view.sheet(ec.STATE_SHEET))
                state['B2'] = Cell(formula, None, 'f')
                view._sheets[ec.STATE_SHEET] = state
                with self.assertRaises(ValueError):
                    order.precedents(view)

    def test_broken_or_cyclic_defined_names_are_rejected(self) -> None:
        with FormulaView(self.view.path) as view:
            view.names.update(FirstSource='SecondSource', SecondSource='FirstSource', BrokenSource='#REF!')
            for expr in ('FirstSource', 'BrokenSource', 'IF(TRUE,1,#REF!)'):
                with self.subTest(expr=expr), self.assertRaises(FormulaError):
                    references(expr, ec.STATE_SHEET, view)
            self.assertEqual(references('"#REF!"', ec.STATE_SHEET, view), [])
            view.names['RepeatedSource'] = 'Inputs!B15'
            self.assertEqual(len(references('RepeatedSource+RepeatedSource', ec.STATE_SHEET, view)), 2)

    def test_document_version(self) -> None:
        from xml.etree import ElementTree
        from product_version import PRODUCT_VERSION

        core = ElementTree.fromstring(self.view.archive.read('docProps/core.xml'))
        self.assertEqual([c.text for c in core.findall('{*}version')], [PRODUCT_VERSION])
        self.assertEqual(self.view.sheet(ec.STATE_SHEET)['B1'].value, PRODUCT_VERSION)
        self.assertEqual(ec.engine_version(), PRODUCT_VERSION)

    def test_precision_guard_tracks_exact_entry_closure(self) -> None:
        import entry_precision

        found = ec.closure(self.view)
        source = entry_precision.READER.read_text(encoding='ascii')
        entries = entry_precision.entered(self.view)
        self.assertIn(entry_precision.render(entries), source)
        self.assertNotIn(('Inputs', 'B55'), found.entries)
        # The tab cleanup took 39 law figures out of the 967. The funds and mixes have 330 entries, where the asset classes had 105, and the Treasury answers add 40.
        # VXF, BNDX and VGIT add 15. The watched texts are 10: five cells of seven listed funds each, and the five starter mixes.
        self.assertEqual((len(entries), len(found.entries)), (967 - 39 - 105 + 330 + 40 + 15, 967 - 39 - 105 + 330 + 40 + 15 + 10))
        self.assertEqual(set(found.entries) & set(found.derived), set())
        self.assertNotIn(entry_precision.render(entries[1:]), source)
        base = source.split('Public Function EngineSheetRead_PrepareBase()', 1)[1].split('End Function', 1)[0]
        market = source.split('Public Sub EngineSheetRead_CheckMarket(', 1)[1].split('End Sub', 1)[0]
        self.assertEqual(source.count('    CheckEntryPrecision\n'), 2)
        self.assertLess(base.index('    CheckEntryPrecision\n'), base.index('    ready = EngineSheetRead_Area('))
        self.assertLess(market.index('    CheckEntryPrecision\n'), market.index('EngineSheetRead_Matches('))

    def test_issued_policy_catalog(self) -> None:
        """Confirm exact types and values of the policy markers on the ordered workbook."""
        import base_policy_source

        cells = self.view.sheet(ec.LAW_SHEET)
        for address, value in base_policy_source.catalog_entries():
            self.assertIsNone(cells[address].formula)
            self.assertEqual(cells[address].value, value, address)
            self.assertEqual(cells[address].kind, 'n' if isinstance(value, int) else 's')

    def test_issued_expense_relays(self) -> None:
        """Confirm every actual candidate expense link and its literal source, even on an empty row."""
        import input_order

        entries = self.view.sheet(input_order.SHEET)
        resolved = self.view.sheet(ec.PLAN_SHEET)
        for row in range(75, 83):
            for column in 'BC':
                address = f'{column}{row}'
                source = entries.get(input_order.ENTRIES[address])
                self.assertEqual('=' + resolved[address].formula, input_order.relay(address))
                self.assertTrue(source is None or source.formula is None)
                self.assertEqual(resolved[address].value, '' if source is None else source.value)
        for reserved in ('B83', 'C83'):
            self.assertNotIn(reserved, resolved)

    def test_closure_census(self) -> None:
        """B4: the closure reaches entry cells only through allowed cells; locked literals are named."""
        found = closure(self.view)
        print(f'closure: {len(found.entries)} entry cells, {len(found.derived)} derived cells, '
              f'{len(found.locked)} locked literals: {", ".join(f"{s}!{a}" for s, a, _ in found.locked)}')
        self.assertEqual({sheet for sheet, _ in found.entries}, {'Plan Inputs', 'Tax_Tables', 'Asset_Allocation', 'Fund_List'})
        self.assertEqual([f'{sheet}!{address}' for sheet, address, _ in found.locked], ['Inputs!B83', 'Inputs!C83'])
        self.assertEqual(found.by_block['Rules'], ())

    def test_closure_refuses_a_state_cell_outside_the_blocks(self) -> None:
        """B4 mutant: an active input that reads a stored chunk is refused."""
        view = FormulaView(self.view.path)
        try:
            active = dict(view.sheet(ec.PLAN_SHEET))
            active['B15'] = Cell(f'{ec.STATE_SHEET}!$B${ec.STORED_ROW}', None, 'f')
            view._sheets[ec.PLAN_SHEET] = active
            with self.assertRaises(ClosureError):
                closure(view)
        finally:
            view.close()

    def test_no_review_instrumentation_in_candidate(self) -> None:
        """The actual packaged workbook must contain neither the test setter nor a call to it."""
        from pyopenvba import ExcelFile
        from review_seam import assert_unarmed
        import engine_candidate_workbook
        with ExcelFile(engine_candidate_workbook.candidate()) as workbook:
            modules = dict(workbook.vba_modules())
        self.assertIn('EngineWalk', modules)
        assert_unarmed(modules)

    def test_error_mapping_covers_block_inputs_and_caps(self) -> None:
        layout = ec.state_layout(self.view)
        guards = [value for address, value in layout.cells.items() if address.startswith('M') and address != 'M1']
        self.assertEqual(len(guards), len(layout.closure.feeds) + len(cap_cells()) + 5)
        self.assertEqual(layout.names['Engine_InputErrors'], f'Engine_State!$M$2:$M${len(guards) + 1}')
        for index, (block, entries) in enumerate(layout.closure.feeds.items()):
            address = f'N{index + 2}'
            helper = layout.cells.get(address, '')
            if helper:
                self.assertIn(address, guards[index])
            self.assertEqual(guards[index], '=' + ec.input_error(block, entries, address if helper else ''))
            for sheet, cell in (block, *entries):
                self.assertIn(f'{sheet}!{cell}', guards[index] + helper)
        self.assertLess(max(map(len, guards)), ec.MAX_FORMULA)
        extra = guards[len(layout.closure.feeds):][:5]
        for sheet, cell in (*layout.closure.constants, ('Inputs', 'B136')):
            self.assertIn('ISERROR(' + ec.ref(sheet, cell, local=ec.STATE_SHEET) + ')', ''.join(extra))
        self.assertTrue(all('InputAboveCap' in value for value in guards[-len(cap_cells()):]))

    def test_state_sheet_matches_the_generator(self) -> None:
        """The candidate's Engine_State holds what the generator lays out for its own release."""
        import conversion_context

        layout = conversion_context.extend(ec.state_layout(self.view))
        state = self.view.sheet(ec.STATE_SHEET)
        for address, expected in layout.cells.items():
            cell = state.get(address)
            self.assertIsNotNone(cell, address)
            assert cell is not None
            # A formula is read whole: the long ones have arguments in helper cells (unit K9-6).
            whole = engine_candidate.whole_formula(self.view, ec.STATE_SHEET, address)
            shown = f'={whole}' if whole is not None else cell.value
            self.assertEqual(shown, expected, address)
        for name, text in layout.names.items():
            self.assertEqual(self.view.names.get(name), text, name)

    def test_chunks_at_build_values(self) -> None:
        """The chunk count, the longest chunk formula and the longest chunk text at build values."""
        layout = ec.state_layout(self.view)
        state = self.view.sheet(ec.STATE_SHEET)
        shown: dict[str, str] = {}
        for row in range(ec.SEGMENT_FIRST_ROW, ec.SEGMENT_FIRST_ROW + layout.segments):
            source = state[f'{ec.SEGMENT_SOURCE_COLUMN}{row}'].value
            assert isinstance(source, str)
            sheet, address = source.rsplit('!', 1)
            if source == f'{ec.STATE_SHEET}!{ec.CELLS["Engine_Version"]}':
                text = segment(ec.engine_version())
            elif source == f'{ec.STATE_SHEET}!{ec.CELLS["Engine_CapCheck"]}':
                text = segment(CAP_OK, formula=True)
            else:
                cell = self.view.cell(sheet, address)
                value = None if cell.kind == '' and cell.value in (None, '') else cell.value
                text = segment(value, formula=cell.formula is not None)
            self.assertIsNotNone(text, source)
            shown[f'{ec.SEGMENT_COLUMN}{row}'] = text or ''
        formulas = [str(layout.cells[f'{column_letter(2 + index)}{ec.LIVE_ROW}'])[1:] for index in range(layout.chunks)]
        self.assertEqual(len(formulas), layout.chunks)
        texts = []
        for formula in formulas:
            parts = formula.split('&')
            prefix = parts[0].strip('"') if parts[0].startswith('"') else ''
            texts.append(prefix + ''.join(shown[part] for part in parts if not part.startswith('"')))
        print(f'context: {layout.segments} segments, {layout.chunks} chunks, longest chunk formula '
              f'{max(map(len, formulas))} characters, longest chunk text {max(map(len, texts))} characters')
        self.assertLessEqual(max(map(len, formulas)), MAX_FORMULA)
        self.assertLessEqual(max(map(len, texts)), MAX_CHUNK_TEXT)

    def test_generated_order_follows_the_blocks(self) -> None:
        """Entry cells are ordered by block (the registry's order, then the law sources), then the order the closure reaches them."""
        found = closure(self.view)
        expected: list[tuple[str, str]] = []
        for block in (*ec.BASE_BLOCKS, ec.SOURCES):
            expected.extend(cell for cell in found.by_block[block] if cell not in expected)
        self.assertEqual(list(found.entries), expected)

    def test_entry_cells_start_exact(self) -> None:
        """2.3: no closure entry cell needs more than 15 digits on the candidate (the build would be invalid)."""
        found = closure(self.view)
        inexact = ec.inexact_entries(self.view, found.entries)
        print(f'entry cells not exact at 15 digits: {len(inexact)}')
        self.assertEqual(inexact, [])
        outside = [('Tax_Tables', address) for address in ('F310', 'F311', 'F317', 'F360', 'F380')]
        self.assertFalse(set(outside) & set(found.entries))

    def test_rules_equal_the_python_reader(self) -> None:
        """Scope item 6: the Rules constants equal what Python's reader gives on the candidate."""
        conventions = load_plan_inputs(self.view.path).conventions
        values = dict(RULES)
        self.assertEqual(values['real_wage_growth'], conventions.real_wage_growth)
        self.assertEqual(values['benefit_floor'], conventions.benefit_floor)
        self.assertEqual(values['retained_basis'], conventions.retained_basis)


if __name__ == '__main__':
    unittest.main()
