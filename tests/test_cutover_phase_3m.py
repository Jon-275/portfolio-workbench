"""Phase 3m of the cutover (unit K9-3m): the market identity lives on ``Engine_State``.

The states of the market result are unchanged: ``none``, ``missing``, ``incomplete``, ``stale``,
``current``, ``invalid`` and the written ``running``, ``cancelled`` and ``failed``. The build moves
the market identity block from ``Market_Paths`` to ``Engine_State`` at the same addresses: the
assumption record ``BB3``, the readiness cells ``AL3:AL6`` and what they read (``BA1:BD725``,
``AK3:AL6``, ``F3``, ``AO6:AY22``). Invariants held here:

- M1. Same text: ``Engine_State!BB3`` equals ``Market_Paths!BB3``, in the build, after each
  readiness case and in a completed run.
- M2. Same readiness: ``Engine_State!AL3:AL6`` equal the old cells, message text included.
- M3. One home: the names of the live record and of readiness point at ``Engine_State``; the
  stored record stays the one written cell ``Risk_Data!Z8``.
- M4. No reader left: outside the trial model no formula, name, engine VBA line or engine-route
  Python reads the block on ``Market_Paths``. The 129 trial templates of row 7 that still read
  other ``Market_Paths`` cells are counted and named; K9-4 removes them with the trial model.
- M5. Closed: every precedent of ``BB3`` and ``AL3`` is on an input sheet or on ``Engine_State``,
  or is the entered path code ``Risk_Trials!B3``. All 26 market settings are reached.
- M6. Stored results are untouched: a completed run reads ``current`` and each of its 4,072
  stored copies equals the live record.
- M8. Refresh order: the base visits of the VBA refresh settle the identity, and no visit
  names a sheet of the trial model.

M7 (an identity over 32,767 characters fails closed) is Excel's to show and is not held here.

``Sources`` needs no workbook and ``Built`` reads the fresh engine build. ``Readiness`` holds the
six cases and the 76 trial-number cases of ``tests/phase_readiness_acceptance.py`` on the engine
build, with the script's own entries and expected values; it and ``CompletedRun`` need Calc. Without
``ENGINE_PARITY_REQUIRE_CALC=1`` those two classes are skipped by name; with it a missing Calc fails.
"""

from __future__ import annotations

from collections import Counter
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest import mock

from openpyxl.utils import get_column_letter

import base_calculation_order as order
from cutover import dispositions, market_controls
from cutover.phase_reader import read_market_context
from cutover.workbook_readers import extras
import cutover_record
import engine_market_layout as layout
import engine_parity as parity
import fresh_risk_fixture
from native_capture_acceptance import prepare_trial_copy
import phase_readiness_acceptance as script
from risk_engine.market_layout import funding_paths, trial
from risk_engine.plan_inputs import load_plan_inputs
from risk_engine.scenario import ScenarioError
from workbook_formulas import FormulaView, area, references
from workbook_recalc import recalculate
from xlsx_acceptance import prepare_xlsx
from xlsx_read import Workbook

ROOT = Path(__file__).resolve().parents[1]
ENGINE_VBA = ROOT / 'tools' / 'vba' / 'engine'
HOME, OLD = 'Engine_State', 'Market_Paths'
BLOCK = ('BA1:BD725', 'AK3:AL6', 'F3', 'AO6:AY22')
READINESS = ('AL3', 'AL4', 'AL5', 'AL6')
# The trial model: the nine sheets K9-4 removes.
TRIAL_MODEL = (OLD, 'Random_Numbers', 'Trial_Inputs', 'Trial_Cash_Flow', 'Trial_Projection', 'Trial_Roth_Access',
               'Trial_Healthcare', 'Trial_Checks', 'Trial_Funding_Calc')
# The one formula that differs in its new home: AL4 no longer compares the state and the household
# profile with the trial model's copies of them.
TRIAL_COPIES = (',EXACT(Inputs!$B$136,Trial_Inputs!$B$136)', ',EXACT(Inputs!$B$137,Trial_Inputs!$B$137)')
NAMES = {'Engine_LiveMarketContext': 'Engine_State!$BB$3', 'Engine_MarketReady': 'Engine_State!$AL$3',
         'Engine_MarketContext': 'Risk_Data!$Z$8', 'Engine_MarketStatus': 'Risk_Data!$Z$1'}
# The market input message is always shown; only the run status it reads is withheld with the reports.
MESSAGE = ('IF(Engine_State!AL3<>"OK",Engine_State!AL3,'
           'IF(Engine_BaseStatus="current",IF(Risk_Data!Z9="","",Risk_Data!Z9),""))')
REFUSAL = 'Refuse "Check the market assumption record at Engine_State!BB3."'
BASE_VISITS = ['Inputs', 'Asset_Allocation', 'Tax_Tables', 'Inputs', 'Engine_State']
# Row 7 of the two capture sheets still reads other Market_Paths cells: three trial templates, and the
# flexible spending cut of each of the 126 years. K9-4 removes row 7 with the trial model.
ROW_7_READERS = {'Risk_Trials': ['C7', 'I7', 'J7'],
                 'Funding_Path_Data': [f'{get_column_letter(37 + 38 * year)}7' for year in range(126)]}
# Every product file that names Market_Paths, with how often. The engine route keeps two: one line
# of the build's own description, and the reader's fallback for the published v1.7.0 layout. The
# build takes the name of the draft sheet it copies from the draft's own author.
ENGINE_ROUTE = {'tools/engine_candidate.py': 1, 'tools/risk_engine/scenario.py': 19}
# Authors of the draft sheet, which K9-4 shrinks or removes with the trial model.
DRAFT_AUTHORS = {'tools/native_capture.py': 4, 'tools/native_results.py': 2, 'tools/native_funding_paths.py': 1,
                 'tools/native_random.py': 1, 'tools/native_risk.py': 3, 'tools/model_plan.py': 4,
                 'tools/plan_report.py': 1, 'tools/report_census.py': 1}
# Readers of the formula model only, which retire with it in K9-4 and K9-5.
FORMULA_MODEL = {'tools/native_bootstrap.py': 10, 'tools/state_policy_runner.py': 9, 'tools/filing_risk_identity.py': 5,
                 'tools/filing_policy_runner.py': 4, 'tools/filing_native_candidate.py': 2,
                 'tools/check_workbook_commit.py': 2, 'tools/vba/RunMarketRisk.bas': 5,
                 'tools/vba/RunnerFilingPreflight.fragment': 3, 'tools/vba/RunnerMultiStatePreflight.fragment': 2,
                 'tools/vba/RunnerStatePreflight.fragment': 1, 'tools/vba/tests/RunnerChecks.fragment': 1}
# The saved selections the readiness script lays over Inputs!B12, and what the formula workbook's reader
# does with each. The engine reader reads no saved cell, so all four load as the entered values; the
# two refusals have no engine counterpart and are counted in the test.
SAVED_SELECTIONS = ((None, 'reads 0'), (0, 'reads 0'), (125, 'refused'), (0.00000001, 'refused'))
ENTERED_REFUSALS = (('D12', '0'), ('D36', 'pasted text'), ('D37', None))


def visits() -> tuple[list[str], list[str]]:
    """The sheets the VBA refresh visits, in order: the base visits, then the report visits."""
    source = (ENGINE_VBA / 'EngineSheetRead.bas').read_text('ascii')
    body = source.split('Public Sub EngineSheetRead_Refresh(', 1)[1].split('End Sub', 1)[0]
    reports = source.split('Private Sub RefreshReports(', 1)[1].split('End Sub', 1)[0]
    if body.index('RefreshSheet "Engine_State"') > body.index('RefreshReports reports'):
        raise AssertionError('The reports are refreshed before the state sheet.')
    return (re.findall(r'^    RefreshSheet "([^"]+)"$', body, re.M),
            re.findall(r'^    RefreshSheet "([^"]+)", refresh$', reports, re.M))


def block_addresses() -> list[str]:
    """Every address of the market identity block."""
    return [address for part in BLOCK for address in area(part, HOME).cells()]


class Sources(unittest.TestCase):
    """M3, M4 and M8 in the sources: the layout, the VBA reader and the product files."""

    def test_names_and_layout_point_at_engine_state(self) -> None:
        """The live record and readiness are on Engine_State, and the old sheet constant is gone."""
        self.assertEqual((getattr(trial, 'CONTEXT', None), getattr(trial, 'READY', None)),
                         (NAMES['Engine_LiveMarketContext'], NAMES['Engine_MarketReady']))
        self.assertFalse(hasattr(trial, 'MARKET'))
        self.assertEqual(layout.CONTROLS, {name: NAMES[name] for name in (
            'Engine_LiveMarketContext', 'Engine_MarketStatus', 'Engine_MarketReady')})
        self.assertEqual(len(block_addresses()), 2900 + 8 + 1 + 187)

    def test_reader_block_is_the_generated_one(self) -> None:
        """The VBA reader binds the two names to Engine_State, and no engine module names an old sheet."""
        reader = (ENGINE_VBA / 'EngineSheetRead.bas').read_text('ascii')
        self.assertIn(layout.reader_mapping(), reader)
        for address in ('$BB$3', '$AL$3'):
            self.assertEqual(reader.count(f'EngineSheetRead_DirectArea(areaLabel, "{HOME}", "{address}")'), 1)
        self.assertEqual(reader.count(REFUSAL), 1)
        modules = {path.name: path.read_text('ascii') for path in sorted(ENGINE_VBA.glob('*.bas'))}
        self.assertLessEqual({'EngineSheetRead.bas', 'EngineWriter.bas', 'EngineMarket.bas', 'EngineMarketRows.bas',
                              'EngineViewRead.bas'}, modules.keys())
        self.assertEqual([(name, word) for name, text in modules.items()
                          for word in ('Market_Paths', 'Trial_Inputs') if word in text], [])

    def test_a_block_formula_naming_the_old_sheet_is_refused(self) -> None:
        """A draft formula that spells out its own sheet would still read the old sheet after the move."""
        cell = SimpleNamespace(formula=f'{layout.DRAFT}!AL5', value=None)
        view = SimpleNamespace(sheet=lambda name: {'AL6': cell})
        with mock.patch.object(layout, 'references', return_value=[]), self.assertRaises(ValueError) as caught:
            layout.home_cells(view)
        self.assertIn(f'{layout.DRAFT}!AL6 names {layout.DRAFT}', str(caught.exception))

    def test_refresh_visits_no_sheet_of_the_trial_model(self) -> None:
        """The refresh visits the state sheet with the base inputs, and no trial-model sheet at all."""
        first, later = visits()
        self.assertEqual(first, BASE_VISITS)
        self.assertEqual(sorted(set(TRIAL_MODEL) & set(first + later)), [])
        self.assertLess(later.index('Risk_Trials'), later.index('Risk_Data'))

    def test_product_files_that_name_the_old_sheet(self) -> None:
        """Every product file that names Market_Paths is listed with its count; the engine route keeps two."""
        found = {}
        for path in sorted((ROOT / 'tools').rglob('*')):
            if path.suffix in ('.py', '.bas', '.fragment', '.sh') and '__pycache__' not in path.parts:
                if count := path.read_text(encoding='utf-8').count(OLD):
                    found[path.relative_to(ROOT).as_posix()] = count
        self.assertEqual(found, {**ENGINE_ROUTE, **DRAFT_AUTHORS, **FORMULA_MODEL})
        self.assertEqual(sum(found.values()), 81)
        scenario = (ROOT / 'tools' / 'risk_engine' / 'scenario.py').read_text(encoding='utf-8')
        self.assertEqual(scenario.count("_MARKET_CONTROL_SHEETS = ('Engine_State', 'Market_Paths')"), 1)


class Built(unittest.TestCase):
    """M1 to M5 and M8 on the fresh engine build, read without recalculating it."""

    book: Path
    view: FormulaView

    @classmethod
    def setUpClass(cls) -> None:
        """Open the fresh engine build."""
        cls.book = fresh_risk_fixture.fresh_risk_workbook()
        cls.view = FormulaView(cls.book)
        cls.addClassCleanup(cls.view.close)

    def test_block_is_moved_cell_for_cell(self) -> None:
        """Each formula and caption of the block is on Engine_State with the same text and the same saved value."""
        home, old = self.view.sheet(HOME), self.view.sheet(OLD)
        formulas = [address for address in block_addresses() if address in old and old[address].is_formula]
        captions = [address for address in block_addresses()
                    if address in old and not old[address].is_formula and old[address].value not in (None, '')]
        self.assertEqual((len(formulas), len(captions)), (1559, 749))
        self.assertEqual([address for address in formulas
                          if address not in home or home[address].formula != old[address].formula], ['AL4'])
        trimmed = old['AL4'].formula
        for copy in TRIAL_COPIES:
            self.assertEqual(trimmed.count(copy), 1)
            trimmed = trimmed.replace(copy, '')
        self.assertEqual(home['AL4'].formula, trimmed)
        self.assertEqual([address for address in (*formulas, *captions) if home[address].value != old[address].value], [])
        self.assertEqual([address for address in captions if home[address].is_formula], [])
        filled = [address for address in block_addresses()
                  if address in home and (home[address].is_formula or home[address].value not in (None, ''))]
        self.assertEqual(sorted(filled), sorted((*formulas, *captions)))
        self.assertEqual([(address, sheet) for address in formulas for sheet in TRIAL_MODEL
                          if f'{sheet}!' in home[address].formula], [])

    def test_no_reader_of_the_old_identity(self) -> None:
        """Outside the trial model only row 7 of the capture sheets names Market_Paths, and not the block."""
        block = [area(part, OLD) for part in BLOCK]
        readers: dict[str, list[str]] = {}
        in_block = []
        for sheet in self.view.sheetnames:
            if sheet in TRIAL_MODEL or OLD.encode() not in self.view.archive.read(self.view.parts[sheet]):
                continue
            for address, cell in self.view.sheet(sheet).items():
                if not cell.formula or OLD not in cell.formula:
                    continue
                readers.setdefault(sheet, []).append(address)
                in_block.extend(
                    f'{sheet}!{address}' for item in references(cell.formula, sheet, self.view) for part in block
                    if item.sheet == OLD and item.min_col <= part.max_col and part.min_col <= item.max_col
                    and item.min_row <= part.max_row and part.min_row <= item.max_row)
        self.assertEqual({sheet: sorted(cells) for sheet, cells in readers.items()},
                         {sheet: sorted(cells) for sheet, cells in ROW_7_READERS.items()})
        self.assertEqual(sum(map(len, readers.values())), 129)
        self.assertEqual(in_block, [])
        self.assertEqual({name: text for name, text in self.view.names.items() if OLD in text}, {})
        self.assertEqual({key: text for key, text in self.view.local_names.items()
                          if OLD in text and key[0] not in TRIAL_MODEL}, {})
        self.assertEqual([key for key, sheet, _, formula in extras(self.view)
                          if OLD in formula and sheet not in TRIAL_MODEL], [])
        self.assertEqual({name: self.view.names.get(name, '').replace("'", '') for name in NAMES}, NAMES)
        self.assertEqual({name: layout.names(self.view)[name] for name in NAMES}, NAMES)
        for sheet, addresses in (('Risk_Trials', ('B7', 'JZ7')), ('Funding_Path_Data', ('B7', 'GBH7'))):
            for address in addresses:
                self.assertEqual(self.view.cell(sheet, address).formula, NAMES['Engine_LiveMarketContext'])
        self.assertEqual(self.view.cell('Risk_Data', 'AB2').formula, 'Engine_State!AL3')
        self.assertEqual(self.view.cell('Risk_Data', 'BB20').formula, 'IF($Z$1="current",Engine_State!$BB$3,"")')
        for address, count in (('Z1', 2), ('Z5', 2), ('Z44', 2)):
            self.assertEqual(self.view.cell('Risk_Data', address).formula.count(HOME + '!'), count)
        self.assertEqual(self.view.cell('Risk_Settings', 'A44').formula, MESSAGE)

    def test_identity_closes_over_kept_sheets(self) -> None:
        """BB3 and AL3 are settled by the base visits from the input sheets, in 721 segments over 26 settings."""
        controls = order.market_controls(self.view)
        self.assertEqual(Counter(sheet for sheet, _ in controls),
                         {HOME: 1544, 'Inputs': 419, 'Asset_Allocation': 60, 'Tax_Tables': 46})
        direct = {item.sheet for sheet, address in controls if sheet == HOME
                  for item in references(self.view.cell(sheet, address).formula, sheet, self.view)}
        self.assertEqual(direct, {HOME, 'Inputs', 'Plan Inputs', 'Tax_Tables', 'Asset_Allocation', 'Risk_Settings',
                                  'Risk_Trials'})
        path_code = {(address, tuple(item.cells())) for sheet, address in controls if sheet == HOME
                     for item in references(self.view.cell(sheet, address).formula, sheet, self.view)
                     if item.sheet == 'Risk_Trials'}
        self.assertEqual(path_code, {('F3', ('B3',))})
        self.assertFalse(self.view.cell('Risk_Trials', 'B3').is_formula)
        inventory = market_controls.inventory(self.view, cutover_record.control)
        self.assertEqual((len(inventory['sources']), len(inventory['chunks']), len(inventory['settings'])),
                         (721, 46, 26))
        self.assertEqual(self.view.cell(HOME, 'BB3').formula,
                         '"native-risk-v6|"&' + '&'.join(f'BD{row}' for row in range(5, 51)))
        first, _ = visits()
        self.assertEqual(order.unresolved(controls, first), set())
        for index in range(len(first)):
            with self.subTest(omit=index):
                self.assertIn((HOME, 'AL3'), order.unresolved(controls, first[:index] + first[index + 1:]))

    def test_unrun_values(self) -> None:
        """The build ships ready and unrun, with the same record and readiness in both homes."""
        with Workbook(self.book) as book:
            home, old, data = book[HOME], book[OLD], book['Risk_Data']
            record = home['BB3'].value
            self.assertTrue(isinstance(record, str) and record.startswith('native-risk-v6|'))
            self.assertEqual((record.count('|'), len(record) < 32767), (722, True))
            self.assertEqual(old['BB3'].value, record)
            self.assertEqual([(home[address].value, old[address].value) for address in READINESS], [('OK', 'OK')] * 4)
            self.assertEqual((data['Z1'].value, data['Z5'].value, data['AB2'].value), ('none', 'incomplete', 'OK'))
            self.assertIn(data['Z8'].value, (None, ''))
            self.assertIn(book['Risk_Settings']['A44'].value, (None, ''))

    def test_readers_take_both_layouts(self) -> None:
        """The Python readers take the engine build and the published v1.7.0 workbook."""
        published = fresh_risk_fixture.fresh_formula_workbook()
        self.assertEqual((load_plan_inputs(self.book).risk.pairs, load_plan_inputs(published).risk.pairs), (1000, 1000))
        with Workbook(self.book) as book, Workbook(published) as formula:
            self.assertEqual(read_market_context(self.book), book[HOME]['BB3'].value)
            self.assertNotIn(HOME, formula.parts)
            self.assertEqual(read_market_context(published), formula[OLD]['BB3'].value)

    def test_entry_rules_for_pay_and_spending(self) -> None:
        """The readiness script's entry rules: pay and both budgets may be blank, their neighbours may not."""
        script.check_entry_rules(self.book)


class Readiness(unittest.TestCase):
    """The readiness script's six cases and trial-number cases, recalculated on the engine build."""

    book: Path
    office: str
    root: Path

    @classmethod
    def setUpClass(cls) -> None:
        """Take the fresh engine build and a folder for the recalculated copies."""
        if not parity.calc_required():
            raise unittest.SkipTest('Readiness recalculates the build: it requires ENGINE_PARITY_REQUIRE_CALC=1')
        cls.book = fresh_risk_fixture.fresh_risk_workbook()
        cls.office = parity.SOFFICE or 'soffice'
        directory = TemporaryDirectory(prefix='phase-3m-')
        cls.addClassCleanup(directory.cleanup)
        cls.root = Path(directory.name)

    def refused(self, path: Path, place: str) -> None:
        """The engine reader refuses a workbook and names the entry."""
        with self.assertRaises(ScenarioError) as caught:
            load_plan_inputs(path)
        self.assertIn(place, str(caught.exception))

    def held(self, cleared: Path, folder: Path, case: tuple) -> int:
        """Recalculate one case, hold the script's checks, and return how many of them were held."""
        label = case[0]
        inputs, changes, base, market = script.case_entries(cleared, case)
        entered = folder / ('scenario' + cleared.suffix)
        prepare_xlsx(cleared, entered, changes, compact=True)
        (folder / 'calculated').mkdir()
        result = recalculate(entered, folder / 'calculated', folder / 'profile', self.office, 600)
        with Workbook(result) as book:
            home, old = book[HOME], book[OLD]
            record = home['BB3'].value
            got = (book['Inputs']['B71'].value, book['Inputs']['B70'].value, home['AL3'].value,
                   book['Risk_Settings']['A44'].value)
            both = [(home[address].value, old[address].value) for address in ('BB3', *READINESS)]
        print(f'{label}: Inputs!B71 {got[0]!r}, Inputs!B70 {got[1]!r}, {HOME}!AL3 {got[2]!r}, '
              f'Risk_Settings!A44 {got[3]!r}', flush=True)
        self.assertEqual(got[:3], (base, 4 if base == 'OK' else 0, market))
        checks = 4  # the three cells and the assumption record, read or refused
        if market != 'OK':
            self.assertEqual(got[3], market)
            checks += 1
        else:
            # The script reads no message here. The run status is blank: nothing was run.
            self.assertIn(got[3], (None, ''))
        self.assertEqual([pair for pair in both if pair[0] != pair[1]], [])
        if market == 'OK':
            self.assertEqual(read_market_context(result), record)
        else:
            with self.assertRaises(ValueError) as caught:
                read_market_context(result)
            self.assertIn(market, str(caught.exception))
        if base == 'OK':
            plan = load_plan_inputs(result)
            self.assertEqual([plan.values[row] for row in (12, 36, 37)],
                             [inputs[f'D{row}'] or 0 for row in (12, 36, 37)])
            checks += 3
        else:
            self.refused(result, 'Inputs!D37')
            checks += 1
        if label == 'retired':
            for selection, _ in SAVED_SELECTIONS:
                changed = folder / f'saved-{selection}.xlsx'
                script.replace_input(result, changed, 'B12', selection, cache=True)
                saved = load_plan_inputs(changed)
                self.assertEqual((saved.values[12], saved.digest), (0, plan.digest), selection)
            checks += sum(verdict == 'reads 0' for _, verdict in SAVED_SELECTIONS)
            for address, value in ENTERED_REFUSALS:
                changed = folder / f'entered-{address}.xlsx'
                script.replace_input(result, changed, address, value)
                self.refused(changed, f'Inputs!{address}')
                checks += 1
        if label == 'retirement at 106':
            for address in ('D12', 'D36'):
                changed = folder / f'active-{address}.xlsx'
                script.replace_input(result, changed, address, None)
                self.refused(changed, f'Inputs!{address}')
                checks += 1
        return checks

    def test_six_cases_hold_on_the_engine_build(self) -> None:
        """Each case gives the script's base check, row count, market check, message and reader results."""
        self.assertEqual([case[0] for case in script.CASES], [
            'retired', 'explicit zero retirement budget', 'retirement at 100', 'retirement at 105',
            'retirement at 106', 'retirement during base plan'])
        self.assertEqual(Counter(verdict for _, verdict in SAVED_SELECTIONS), {'reads 0': 2, 'refused': 2})
        cleared = self.root / ('source' + self.book.suffix)
        prepare_trial_copy(self.book, cleared)
        held = 0
        for index, case in enumerate(script.CASES):
            with self.subTest(case=case[0]):
                folder = self.root / str(index)
                folder.mkdir()
                held += self.held(cleared, folder, case)
        # Each check is an exact comparison, as in the script. The two it made that the engine reader has no
        # counterpart for are the refused saved selections.
        lost = sum(verdict == 'refused' for _, verdict in SAVED_SELECTIONS)
        self.assertEqual({'checks': held + lost, 'held': held, 'not_held': lost}, dispositions.READINESS)

    def test_trial_numbers_and_path_counts(self) -> None:
        """The script's 76 trial-number and path-count cases on the build's own trial-number check."""
        with redirect_stdout(StringIO()) as printed:
            script.check_trial_numbers(self.book, self.office, self.root)
        self.assertEqual(printed.getvalue(), 'PASS 76 trial number and path-count cases.\n')


class CompletedRun(unittest.TestCase):
    """M1 and M6 on a completed 1,000-pair run of the build."""

    def test_completed_run_is_current(self) -> None:
        """The run reads current, and every stored copy of the record equals the live one."""
        if not parity.calc_required():
            self.skipTest('The completed run requires ENGINE_PARITY_REQUIRE_CALC=1')
        with Workbook(fresh_risk_fixture.fresh_risk_run()) as book:
            data, home = book['Risk_Data'], book[HOME]
            record = home['BB3'].value
            self.assertTrue(isinstance(record, str) and record.startswith('native-risk-v6|'))
            self.assertEqual((data['Z1'].value, data['Z5'].value, data['Z6'].value), ('current', 'current', 'complete'))
            self.assertEqual((data['Z44'].value, data['AB2'].value, home['AL3'].value), (True, 'OK', 'OK'))
            self.assertIsNone(data['Z8'].formula)
            self.assertEqual((data['Z8'].value, data['BB20'].value, book[OLD]['BB3'].value), (record,) * 3)
            rows = 2 * data['Z10'].value + 33
            self.assertEqual(rows, 2033)
            trials, paths = book[trial.SHEET], book[funding_paths.DATA_SHEET]
            copies = [trials[f'{column}{row}'].value for column in ('B', trial.SIGNATURE)
                      for row in range(trial.FIRST, trial.FIRST + rows)]
            copies += [paths[f'{column}{row}'].value for column in ('B', funding_paths.SIGNATURE)
                       for row in range(funding_paths.FIRST_ROW, funding_paths.LAST_ROW + 1)]
            self.assertEqual((len(copies), set(copies)), (4072, {record}))
            status = book['Risk_Settings']['A44'].value
            self.assertEqual((status, data['Z9'].value), ('Updated 1,000 paired paths and 33 stress cases.',) * 2)


if __name__ == '__main__':
    unittest.main()
