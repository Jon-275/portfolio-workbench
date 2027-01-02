"""Phase 3m of the cutover (unit K9-3m): the market identity lives on ``Engine_State``.

The states of the market result are unchanged: ``none``, ``missing``, ``incomplete``, ``stale``,
``current``, ``invalid`` and the written ``running``, ``cancelled`` and ``failed``. The build moves
the market identity block from ``Market_Paths`` to ``Engine_State`` at the same addresses: the
assumption record ``BB3``, the readiness cells ``AL3:AL6`` and what they read (``BA1:BD789``,
``AK3:AL6``, ``F3``, ``AO6:AY22``). Invariants held here:

- M1. Same text: the block on ``Engine_State`` is the block the draft authors on its staging
  sheet ``Market_Paths``, formula for formula and caption for caption.
- M2. Same readiness: ``Engine_State!AL3:AL6`` are the authored cells, message text included.
- M3. One home: the names of the live record and of readiness point at ``Engine_State``; the
  stored record stays the one written cell ``Risk_Data!Z8``.
- M4. No reader left: no formula, name, engine VBA line or engine-route Python reads
  ``Market_Paths``. Cutover unit K9-4 removed the trial model and the 129 templates of row 7
  that read it, so the built workbook has no such sheet.
- M5. Closed: every precedent of ``BB3`` and ``AL3`` is on an input sheet or on ``Engine_State``.
  All 26 market settings are reached.
- M6. Stored results are untouched: a completed run reads ``current`` and each of its 4,072
  stored copies equals the live record.
- M8. Refresh order: the base visits of the VBA refresh settle the identity, and no visit
  names a sheet of the trial model.

M7 (an identity over 32,767 characters fails closed) is Excel's to show and is not held here.

``Sources`` needs no workbook and ``Built`` reads the fresh engine build. ``Readiness`` holds the
six cases of ``tests/phase_readiness_acceptance.py`` on the engine build, with the script's own
entries and expected values; it and ``CompletedRun`` need Calc. Without
``ENGINE_PARITY_REQUIRE_CALC=1`` those two classes are skipped by name; with it a missing Calc fails.
The script's 76 trial-number cases read the path selector of the trial model and retired with it
(``dispositions.TRIAL_MODEL_TESTS``).
"""

from __future__ import annotations

from collections import Counter
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest import mock

import base_calculation_order as order
from cutover import dispositions, market_controls
from cutover.phase_reader import read_market_context
from cutover.workbook_readers import extras
import cutover_record
import engine_candidate
import engine_candidate_workbook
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
# Since the funds took the place of the asset classes the block has 377 rows more and the grid of the correlations is ten wide.
BLOCK = ('BA1:BD1166', 'AK3:AL6', 'F3', 'AO6:AX32')
READINESS = ('AL3', 'AL4', 'AL5', 'AL6')
# The trial model: the nine sheets K9-4 removed.
TRIAL_MODEL = (OLD, 'Random_Numbers', 'Trial_Inputs', 'Trial_Cash_Flow', 'Trial_Projection', 'Trial_Roth_Access',
               'Trial_Healthcare', 'Trial_Checks', 'Trial_Funding_Calc')
NAMES = {'Engine_LiveMarketContext': 'Engine_State!$BB$3', 'Engine_MarketReady': 'Engine_State!$AL$3',
         'Engine_MarketContext': 'Risk_Data!$Z$8', 'Engine_MarketStatus': 'Risk_Data!$Z$1'}
# The market input message is always shown; only the run's message is withheld with the reports.
MESSAGE = ('IF(Engine_State!AL3<>"OK",Engine_State!AL3,'
           'IF(Risk_Data!Z1="current",Risk_Data!Z9&"",""))')
REFUSAL = 'Refuse "The market assumption record has the wrong form."'
BASE_VISITS = ['Inputs', 'Fund_List', 'Asset_Allocation', 'Tax_Tables', 'Inputs', 'Engine_State']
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
        self.assertEqual(len(block_addresses()), 4 * 1166 + 8 + 1 + 270)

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
        """Every product file that names Market_Paths is listed with its count, in the record K9-4 keeps."""
        found = {}
        for path in sorted((ROOT / 'tools').rglob('*')):
            if path.suffix in ('.py', '.bas', '.fragment', '.sh') and '__pycache__' not in path.parts:
                if count := path.read_text(encoding='utf-8').count(OLD):
                    found[path.relative_to(ROOT).as_posix()] = count
        self.assertEqual(found, {file: counts[OLD] for file, counts in dispositions.REMOVED_SHEET_NAMES.items()
                                 if OLD in counts})
        self.assertEqual(layout.DRAFT, OLD)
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
        """Each formula and caption the draft authors on its staging sheet is on Engine_State with the same text.

        The draft is authored here and not calculated, so the saved values are not compared with it:
        test_cutover_phase_4 holds the block's text and its values in the build.
        """
        with TemporaryDirectory(prefix='phase-3m-draft-') as folder:
            with FormulaView(engine_candidate_workbook.author(Path(folder))) as draft:
                old = dict(draft.sheet(OLD))
        home = self.view.sheet(HOME)
        self.assertEqual(sorted(set(old) - set(block_addresses())), [])
        formulas = [address for address in block_addresses() if address in old and old[address].is_formula]
        captions = [address for address in block_addresses()
                    if address in old and not old[address].is_formula and old[address].value not in (None, '')]
        # Less the 45 law figures of the tab cleanup: a caption, a segment and a check of each, and 3 chunks.
        # The 11 entry rows and 98 law figures of v1.8.0 have the same three each, and 7 chunks.
        # The funds brought 337 more segments with a check and a caption each, 21 chunks, and a grid of ten names and correlations in
        # place of five. The Treasury answers brought 40 segments and 2 chunks.
        # VXF, BNDX and VGIT brought 15 segments, and the 32 texts of the listed figures became 5: 12 segments and a chunk fewer.
        self.assertEqual((len(formulas), len(captions)), (1559 - 93 + 225 + 735 + 82 - 25, 749 - 45 + 109 + 372 + 40 - 12))
        # Unit K9-6 moved arguments of AL4, AL5 and AL6 to helper cells: each text is read with its helpers put back.
        self.assertEqual([address for address in formulas if address not in home
                          or engine_candidate.whole_formula(self.view, HOME, address) != old[address].formula], [])
        self.assertEqual([address for address in formulas if home[address].formula != old[address].formula],
                         ['AL4', 'AL5', 'AL6'])
        self.assertEqual([address for address in captions if home[address].value != old[address].value], [])
        self.assertEqual([address for address in captions if home[address].is_formula], [])
        filled = [address for address in block_addresses()
                  if address in home and (home[address].is_formula or home[address].value not in (None, ''))]
        self.assertEqual(sorted(filled), sorted((*formulas, *captions)))
        self.assertEqual([(address, sheet) for address in formulas for sheet in TRIAL_MODEL
                          if f'{sheet}!' in home[address].formula], [])

    def test_no_reader_of_the_old_identity(self) -> None:
        """No sheet of the build is a trial-model sheet, and no formula, name or rule names Market_Paths."""
        self.assertEqual(sorted(set(TRIAL_MODEL) & set(self.view.sheetnames)), [])
        self.assertEqual([sheet for sheet in self.view.sheetnames
                          if OLD.encode() in self.view.archive.read(self.view.parts[sheet])], [])
        self.assertEqual({name: text for name, text in self.view.names.items() if OLD in text}, {})
        self.assertEqual({key: text for key, text in self.view.local_names.items() if OLD in text}, {})
        self.assertEqual([key for key, _, _, formula in extras(self.view) if OLD in formula], [])
        self.assertEqual({name: self.view.names.get(name, '').replace("'", '') for name in NAMES}, NAMES)
        self.assertEqual({name: layout.names(self.view)[name] for name in NAMES}, NAMES)
        self.assertEqual(self.view.cell('Risk_Data', 'AB2').formula, 'Engine_State!AL3')
        self.assertEqual(self.view.cell('Risk_Data', 'BB20').formula, 'IF($Z$1="current",Engine_State!$BB$3,"")')
        for address, count in (('Z1', 2), ('Z5', 2), ('Z44', 2)):
            self.assertEqual(self.view.cell('Risk_Data', address).formula.count(HOME + '!'), count)
        self.assertEqual(self.view.cell('Risk_Settings', 'A44').formula, MESSAGE)

    def test_identity_closes_over_kept_sheets(self) -> None:
        """BB3 and AL3 are settled by the base visits from the input sheets, in 1,150 segments over 26 settings."""
        controls = order.market_controls(self.view)
        # The helper cells of the long formulas (unit K9-6) are counted apart: the cells of before are unchanged.
        helpers = {(sheet, reference.replace('$', '')) for sheet in order.SHEETS
                   for reference in engine_candidate.formula_parts(self.view, sheet)}
        # The tab cleanup took out a segment and a check of 45 law figures, 3 chunks and 6 sums of Tax_Tables.
        # The funds took the place of the asset classes in Asset_Allocation and Engine_State, and brought Fund_List.
        # Task cp5-h1-4 added one of Inputs: the check of a birth month reads the survivor's share of the benefit, B55.
        self.assertEqual(Counter(sheet for sheet, _ in set(controls) - helpers),
                         # VXF, BNDX and VGIT: 51 cells of their rows and the 5 joined texts here, and 25 cells fewer on the state sheet.
                         {HOME: 2396 + 82 - 25, 'Fund_List': 608 + 80 + 51 + 5, 'Asset_Allocation': 553, 'Inputs': 477 + 1, 'Tax_Tables': 46 - 6})
        self.assertEqual(Counter(sheet for sheet, _ in set(controls) & helpers),
                         {HOME: 36, 'Inputs': 63, 'Asset_Allocation': 38})
        direct = {item.sheet for sheet, address in controls if sheet == HOME
                  for item in references(self.view.cell(sheet, address).formula, sheet, self.view)}
        self.assertEqual(direct, {HOME, 'Inputs', 'Plan Inputs', 'Tax_Tables', 'Fund_List', 'Asset_Allocation', 'Risk_Settings'})
        self.assertEqual(self.view.cell(HOME, 'F3').formula, 'MAX(Inputs!B53,0)')
        inventory = market_controls.inventory(self.view, cutover_record.control)
        self.assertEqual((len(inventory['sources']), len(inventory['chunks']), len(inventory['settings'])),
                         (1150, 72, 26))
        self.assertEqual(self.view.cell(HOME, 'BB3').formula,
                         '"native-risk-v6|"&' + '&'.join(f'BD{row}' for row in range(5, 77)))
        first, _ = visits()
        self.assertEqual(order.unresolved(controls, first), set())
        for index in range(len(first)):
            with self.subTest(omit=index):
                self.assertIn((HOME, 'AL3'), order.unresolved(controls, first[:index] + first[index + 1:]))

    def test_unrun_values(self) -> None:
        """The build ships ready and unrun."""
        with Workbook(self.book) as book:
            home, data = book[HOME], book['Risk_Data']
            record = home['BB3'].value
            self.assertTrue(isinstance(record, str) and record.startswith('native-risk-v6|'))
            # One mark after the version and one after each segment. The line of each listed fund holds 8 more and of each starter
            # mix 5: 35 times 8 and 5 times 5. The 35 lines are in 5 segments, were 32 in 32, and the three new funds have 15 entries.
            self.assertEqual((record.count('|'), len(record) < 32767), (1163 + 15 - 27 + 305, True))
            self.assertEqual([home[address].value for address in READINESS], ['OK'] * 4)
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
    """The readiness script's six cases, recalculated on the engine build."""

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
            home = book[HOME]
            record = home['BB3'].value
            got = (book['Inputs']['B71'].value, book['Inputs']['B70'].value, home['AL3'].value,
                   book['Risk_Settings']['A44'].value)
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
            self.assertEqual((data['Z8'].value, data['BB20'].value), (record,) * 2)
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
