"""Phase 5 of the cutover (unit K9-5): the formula model is gone from the workbook and from the source.

The built workbook loses ``Targeting_Calc``, the last sheet that priced the plan with formulas, and the
``Appendix`` row that opened it. The draft the build starts from no longer authors the model: no funding
search, no conversion search, and no formula in rows 5 to 130 of the five ledgers or in the detail rows of
``Conversion Detail``. The source that authored them is deleted. Every figure stays.

- T1. Sheet set: the build holds ``SHEETS``, the 28 sheets of before less ``Targeting_Calc``, and since the tab cleanup less
  ``Funding_Paths``.
- T2. No dangling reference: no part of the package names a removed sheet or holds ``#REF!``.
- T3. Figures fixed: every formula and saved value on the sheets is that of the build of before, but for
  the ``Appendix`` index. It is shown once by comparing the two packages and the two completed runs; the
  counts are in the pull request. Here the build's formula count and the completed run's figures hold it.
- T4. The draft holds no model: the plan has no cell on ``Funding_Calc`` or ``Targeting_Calc``, the model
  rows of the ledgers and of ``Conversion Detail`` are blank, and the build finds nothing to clear.
- T5. One refresh edit: the engine's refresh visits only sheets the build holds; the engine source differs
  from the one before by that one line, and no other engine module changed.
- T6. Nothing under ``tools/`` or ``tests/`` imports a deleted module.
- T7. Nothing hidden: every test that retired is recorded with its reason and the tests that hold what is
  left, those nothing holds are counted, every retired workflow command has its row, and none is open.
- T8. The comparison works: ``Income_Targeting``, ``Conversion Detail`` and their charts read the engine.

``Sources`` needs no workbook, ``Built`` reads the fresh build and ``CompletedRun`` a completed run of it.
Without ``ENGINE_PARITY_REQUIRE_CALC=1`` the recalculation is skipped by name; with it a missing Calc fails.

Two exceptions are counted here and not hidden. The draft still has a sheet named ``Market_Paths``: it
holds only the market identity block, which the build moves to ``Engine_State`` before it drops the sheet.
And the published v1.7.0 workbook is still the formula model: the reader takes its layout, and the
transitional fixture of ``fresh_risk_fixture`` gives it to the tests that read its record, until the release
replaces it.
"""

from __future__ import annotations

from collections import Counter
import json
from pathlib import Path
import re
from subprocess import run
import sys
from tempfile import TemporaryDirectory
import time
import unittest
from zipfile import ZipFile

import candidate_layout
import check_workbook_commit
import conversion_layout
import cp4_gate
from cutover import dispositions
import engine_candidate
import engine_market_layout
import engine_parity as parity
import example_values
import fresh_risk_fixture
import package_macro
import tab_cleanup
from risk_engine.market_layout import funding_paths, trial
from test_cp6_scope import code_digest
from test_cutover_phase_3 import known_tests
from test_cutover_phase_4 import digest, imports, python_files
from vba_modules import ENGINE
import workbook_budget
from workbook_formulas import FormulaView
from xlsx_read import Workbook

ROOT = Path(__file__).resolve().parents[1]
OPTION = '--test-ordered-state-catalog-runtime'
# The formula model's two calculation sheets. The build of before held the first; neither is authored now.
REMOVED = ('Targeting_Calc', 'Funding_Calc')
SHEETS = ('Start Here', 'Summary', 'Plan Inputs', 'Inputs', 'Appendix', 'Planning Metrics', 'Asset_Allocation',
          'Fund_List', 'Income_Targeting',
          'Risk_Settings', 'Tax_Tables', 'Annual Detail', 'Risk Results', 'Cash_Flow', 'Projection',
          'Roth_Access', 'Healthcare', 'Checks', 'Conversion Detail', 'Report_Data', 'Risk_Data',
          'Funding_Path_Data', 'Risk_Trials', 'Year_Policy', 'Funding_Detail', 'Engine_State', 'Path_Ledger')
# The source files deleted whole.
DELETED = ('tools/funding_search.py', 'tools/run_risk.py', 'tools/prepare_native_cache.py', 'tools/state_rules.py',
           'tools/formula_sources.py', 'tools/oregon_shared_quote.py')
# The model rows of the draft: rows 5 to 130 of the five ledgers, and the 51 detail rows of the comparison.
MODEL_ROWS = {**{sheet: (candidate_layout.FIRST_ROW, candidate_layout.LAST_ROW) for sheet in candidate_layout.RELEASE_SHEETS},
              conversion_layout.DETAIL: (5, 55)}
# The engine modules before this unit, without the one this unit edits: how many, and the SHA-256 of their
# names and digests. Then that module before the edit, its one procedure the edit changed, as it was before, and
# the line the edit deleted. The digests are held against the CP3 record of the CP4 gate, since a task of milestone
# L05 may edit a module where it declares it; the procedure is held in the tree.
OTHER_MODULES = (30, '72488f23102ed7870eadd4ad4f6cd37c77253ecabbbf81803b23fb438aa55881')
REFRESH_MODULE = ('EngineSheetRead', 'de0ad64178bca87a4314fdc0fc6aff69af610c985e6c2425e8d9c826c942a746')
# The procedure without its comments, since cp6-d2b wrote its header (with them the digest was bd922452...).
REFRESH_PART = ('RefreshReports', '27c2cb914fbcc83f7646ca91291a3804f8c4de0629ff1224a5321c1428d6da5e')
REFRESH_LINE = '    RefreshSheet "Targeting_Calc", refresh\n'
# Task cp6-speed added two visits after Risk Results: line A3 of the two stored sheets repeats its message.
MESSAGE_LINES = '    RefreshSheet "Risk_Trials", refresh\n    RefreshSheet "Funding_Path_Data", refresh\n'
# The tab cleanup of v1.8.0 took out the last visit, to a sheet it removed.
LAST_VISIT = '    RefreshSheet "Funding_Paths", refresh\n'
# The build of before: formula cells in all, and on the sheet this unit removes.
BEFORE_FORMULAS, MODEL_FORMULAS = 291712, 263638
# Task cp4-l1a1 placed 11 input rows: three links and an active value on Inputs and one on Plan Inputs for each.
# Task cp4-l1a2 added a check of each on Inputs and their status in B154.
# Task cp4-l1b added a context segment for each of their 33 entry cells and an error check of each row on Engine_State.
# Task cp4-l2b added a context segment and an error check of each of the 98 law figures.
# Task cp5-h7-a added 21: the notice of the start age and its parts (B155:G155 of Inputs), the VARIES mark of the 11
# rows of cp4-l1a1, and the cells that show the notice, one on Plan Inputs and three on Summary.
# Task cp5-c1 added 4: the checks of the HSA's owner and its share of care (I121 and I124 of Inputs), and the notice of HSA money
# the plan does not use (B158), with the cell of Plan Inputs that shows it.
# Task cp5-h4-4 added 8: the notice of last year's wages and its parts (B157:G157), and the two cells of Plan Inputs that show it.
# Task cp5-h4-5 added 10: the notice of the HSA coverage and its parts (B156:E156), what the report pages show of all notices
# (B160:F160), and the cell of Plan Inputs that shows the first.
# Task cp5-h1-2 added 3 and took out 2: the two ages of Report_Data at which benefits start and start again, and the label of the
# spouse's benefit on Summary (B181). No entry is worked out from two others any more, so Engine_State has one row of checks less.
# Task cp5-h1-3 added 1: the label of the primary's benefit on Summary (B145), which was a text.
# Task cp5-h1-4 added 6: the notice of withheld benefits and its parts (B159, D159, E159), the cell of Plan Inputs that shows it,
# and the two counts of years without a benefit on Report_Data.
STAGED_FORMULAS = 67 + 33 + 11 + 98 + 98 + 21 + 4 + 8 + 10 + 3 - 2 + 1 + 6
# Task cp6-u2 added the line on Summary that says what state the result is in.
RESULT_LINE = 1
# Task cp6-u1 added four on Plan Inputs: the age beside each birth year and the limits beside the two savings.
PLAN_INPUTS_STATUS = 4
# Task cp6-freshness added one on each of the two sheets that keep the last market run: whether that run is out of date.
MARKET_STATES = 2
# The tab cleanup of v1.8.0 took out more than it added; the module counts both for each sheet.
TAB_CLEANUP = sum(tab_cleanup.FORMULAS.values())
# The market list took the 11 entry rows and 98 law figures of v1.8.0: two cells each, and 7 chunks.
MARKET_KEY = 2 * (11 + 98) + 7
# The Treasury answers added 88, 17 and 162 on the first three sheets. The funds took the place of the five asset classes. Summary names the funds of the plan, and it, Risk
# Results and Risk_Settings have one note each for a plan with no stock or property funds.
# VXF, BNDX and VGIT added 60 on Fund_List and the 5 joined texts of the listed figures. Engine_State has 49 fewer: it holds 5 texts, were 32.
FUNDS = {'Fund_List': 720 + 88 + 65, 'Asset_Allocation': 769 + 17, 'Engine_State': 1148 + 162 - 49, 'Summary': 2, 'Risk Results': 1,
         'Risk_Settings': 1}
FIXTURE_SHEET = 'Engine_Inputs'
# The fewest Python files the import census must read under tools/ and tests/.
SCANNED = 680
# What the comparison settings on Engine_State read.
SETTINGS = {'B103': 'B5', 'C103': 'B21', 'D103': 'B36'}


def model_cells(sheet: str, cells: dict[str, object]) -> list[str]:
    """The addresses of a sheet's model rows that hold anything but a blank."""
    first, last = MODEL_ROWS[sheet]
    return sorted(address for address, value in cells.items()
                  if first <= int(re.sub('[A-Z]+', '', address)) <= last and value not in (None, ''))


class Sources(unittest.TestCase):
    """T4 to T7 in the sources: what is deleted, what the draft holds, and what became of each test."""

    def test_deleted_files_are_gone(self) -> None:
        """The files are deleted, and no Python file under tools/ or tests/ imports one or a retired helper."""
        self.assertEqual([name for name in DELETED if (ROOT / name).exists()], [])
        dead = {Path(name).stem for name in DELETED} | set(dispositions.FORMULA_MODEL_HELPERS)
        self.assertEqual(len(dead), len(DELETED) + len(dispositions.FORMULA_MODEL_HELPERS))
        files = python_files()
        self.assertEqual({path.relative_to(ROOT).as_posix(): sorted(imports(path) & dead) for path in files
                          if imports(path) & dead}, {})
        # The Python engine's own Oregon module has the name of a deleted formula module and stays.
        living = {'tools/risk_engine/oregon_shared_quote.py'}
        self.assertEqual(sorted(path.relative_to(ROOT).as_posix() for path in files if path.stem in dead), sorted(living))
        print(f'import census: {len(files)} Python files')
        self.assertGreater(len(files), SCANNED)
        for name, did in dispositions.FORMULA_MODEL_HELPERS.items():
            self.assertTrue(not (ROOT / 'tests' / f'{name}.py').exists() and len(did.split()) >= 8, name)

    def test_refresh_visits_built_sheets_only(self) -> None:
        """The engine refreshes only sheets of the build, and its source differed from before by one line."""
        sources = {module.name: module.path.read_text('ascii') for module in ENGINE}
        visited = [sheet for text in sources.values() for sheet in re.findall(r'^\s*RefreshSheet "([^"]+)"', text, re.M)]
        # Fund_List is visited twice, each time before Asset_Allocation, which reads it.
        # Engine_Inputs is the sheet of the small test fixture; the product's branch never visits it.
        self.assertEqual((len(visited), sorted(set(visited) - set(SHEETS))), (39, [FIXTURE_SHEET]))
        self.assertEqual([(name, sheet) for name, text in sources.items() for sheet in REMOVED if sheet in text], [])
        recorded = dict(line.split('\t') for line in cp4_gate.recorded_engine())
        lines = [f'{name}\t{held}' for name, held in recorded.items() if name != REFRESH_MODULE[0]]
        self.assertEqual((len(lines), digest(lines)), OTHER_MODULES)
        after = '    RefreshSheet "Conversion Detail", refresh\n    RefreshSheet "Income_Targeting", refresh\nEnd Sub\n'
        now = sources[REFRESH_MODULE[0]]
        self.assertEqual(now.count(after), 1)
        edited = dict(cp4_gate.module_parts(now))[REFRESH_PART[0]]
        self.assertEqual(edited.count(MESSAGE_LINES), 1)
        self.assertEqual(code_digest(edited.replace(MESSAGE_LINES, '').replace(after, REFRESH_LINE + after.replace('End Sub', LAST_VISIT + 'End Sub'))), REFRESH_PART[1])
        # The whole module of before can be made only from the CP3 text, so not once a task declares an edit of it.
        if cp4_gate.text_digest(now) == recorded[REFRESH_MODULE[0]]:
            self.assertEqual(cp4_gate.text_digest(now.replace(after, REFRESH_LINE + after)), REFRESH_MODULE[1])

    def test_draft_holds_no_model(self) -> None:
        """The plan authors neither calculation sheet nor a model row, and the build finds nothing to clear."""
        with TemporaryDirectory(prefix='phase-5-') as folder:
            work = Path(folder)
            for tool, *arguments in (('model_plan.py', OPTION, ROOT / 'workbook' / 'build-template.xlsx', work / 'plan.json'),
                                     ('author_model.py', work / 'plan.json', work / 'authored.xlsx'),
                                     ('package_model.py', ROOT / 'workbook' / 'build-template.xlsx', work / 'plan.json',
                                      work / 'authored.xlsx', work / 'draft.xlsx')):
                done = run([sys.executable, ROOT / 'tools' / tool, *arguments], capture_output=True, text=True, check=False)
                self.assertEqual(done.returncode, 0, done.stderr[-2000:])
            plan = json.loads((work / 'plan.json').read_text(encoding='utf-8'))
            self.assertEqual([sheet for sheet in REMOVED if sheet in plan['order'] or plan['cells'].get(sheet)], [])
            self.assertEqual({sheet: model_cells(sheet, plan['cells'][sheet])[:5] for sheet in MODEL_ROWS
                              if model_cells(sheet, plan['cells'][sheet])}, {})
            self.assertEqual(sorted(sheet for sheet in MODEL_ROWS if sheet not in plan['cells']), [])
            with FormulaView(work / 'draft.xlsx') as draft:
                self.assertEqual([sheet for sheet in REMOVED if sheet in draft.sheetnames], [])
                held = {sheet: [address for address, cell in draft.sheet(sheet).items()
                                if cell.is_formula or cell.value not in (None, '')] for sheet in MODEL_ROWS}
                self.assertEqual({sheet: model_cells(sheet, dict.fromkeys(cells, 1))[:5] for sheet, cells in held.items()
                                  if model_cells(sheet, dict.fromkeys(cells, 1))}, {})
            report = engine_candidate.build(work / 'draft.xlsx', work / 'engine.xlsx')
            self.assertEqual(report.cleared, dict.fromkeys(MODEL_ROWS, 0))
            self.assertEqual(report.dropped, (engine_market_layout.DRAFT,))
            self.assertEqual((report.removed_links, report.removed_cells), ([], []))
        self.assertEqual(engine_candidate.DROPPED, (engine_market_layout.DRAFT,))

    def test_retired_checks_are_recorded(self) -> None:
        """Every test that retired with the model is recorded once, with its reason and the tests that really hold it."""
        current = known_tests()
        rows = dispositions.FORMULA_MODEL_TESTS
        retired = {test: row for row in rows for test in row.tests}
        self.assertEqual(sum(len(row.tests) for row in rows), len(retired))
        self.assertEqual(sorted(set(retired) & current), [])
        for row in rows:
            self.assertTrue(row.tests and row.reason.strip())
            self.assertEqual(sorted(set(row.held_by) - current), [], row.reason)
        kept = {'test_cutover_phase_5.Sources.test_retired_checks_are_recorded'}
        mapping = dispositions.transition(set(retired) | kept, current)['mapping']
        self.assertEqual(Counter(row['status'] for row in mapping.values()), {'retired': len(retired), 'kept': 1})
        gone = {test.split('.')[0] for test in retired} - {test.split('.')[0] for test in current}
        self.assertEqual([module for module in sorted(gone) if (ROOT / 'tests' / f'{module}.py').exists()], [])
        counts = dispositions.FORMULA_MODEL_COUNTS
        not_held = sum(len(row.tests) for row in rows if not row.held_by)
        print(f'retired with the formula model: {len(retired)} tests in {len(gone)} whole modules; not held: {not_held}')
        self.assertEqual({'tests': len(retired), 'modules': len(gone), 'digest': digest(sorted(retired)), 'not_held': not_held},
                         {name: counts[name] for name in ('tests', 'modules', 'digest', 'not_held')})
        for name, lost in dispositions.FORMULA_MODEL_CHECKS.items():
            self.assertTrue((ROOT / name).is_file() and lost.strip(), name)
        # No command is left open, and the holder named for a retired test is not itself retired.
        self.assertEqual((dispositions.OPEN, dispositions.release_jobs()['open']), ({}, 0))
        earlier = {test for row in dispositions.TRIAL_MODEL_TESTS for test in row.held_by}
        earlier |= {test for holders, _ in (*dispositions.RETIRED.values(), *dispositions.RETIRED_TESTS.values())
                    for test in holders}
        self.assertEqual(sorted(earlier & set(retired)), [])
        self.assertEqual(sorted(earlier - current), [])

    def test_no_other_test_is_gone(self) -> None:
        """The tests of before, less the retired ones, plus the added ones, are the tests of now."""
        current = known_tests()
        counts = dispositions.FORMULA_MODEL_COUNTS
        retired = {test for row in dispositions.FORMULA_MODEL_TESTS for test in row.tests}
        moved = {old: new for old, new, _ in dispositions.FORMULA_MODEL_MOVES}
        self.assertEqual(len(moved), len(set(moved.values())))
        self.assertEqual(sorted((set(moved) | retired) & current), [])
        self.assertEqual(sorted(set(moved.values()) - current), [])
        self.assertEqual(sorted(set(moved) & retired), [])
        own = {test for test in current if test.startswith('test_cutover_phase_5.')}
        added = set(dispositions.FORMULA_MODEL_ADDED) | own
        self.assertEqual(sorted(added - current), [])
        self.assertEqual(sorted(added & set(moved.values())), [])
        self.assertEqual(len(added), counts['added'])
        # A moved test is one ID gone and one ID new, so it leaves the count as it was.
        # Units K9-6 and K9-7 then added tests of their own, and the closeout retired and added some, which
        # their records count the same way.
        after, last, closeout = dispositions.LONG_FORMULA_COUNTS, dispositions.IFERROR_COUNTS, dispositions.CLOSEOUT_COUNTS
        self.assertEqual(after['before'], counts['before'] - len(retired) + len(added))
        self.assertEqual(last['before'], after['before'] - after['tests'] + after['added'])
        self.assertEqual(closeout['before'], last['before'] - last['tests'] + last['added'])
        # The records after the closeout carry the count to now (dispositions.tests_now).
        self.assertEqual(len(current), dispositions.tests_now())


class Built(unittest.TestCase):
    """T1, T2, T3 and T8 on the fresh build, read without recalculating it."""

    book: Path
    view: FormulaView

    @classmethod
    def setUpClass(cls) -> None:
        """Open the fresh build."""
        cls.book = fresh_risk_fixture.fresh_risk_workbook()
        cls.view = FormulaView(cls.book)
        cls.addClassCleanup(cls.view.close)

    def test_sheet_set(self) -> None:
        """The build holds the 27 sheets, and no part of it names a removed sheet or holds a broken reference."""
        self.assertEqual((tuple(self.view.sheetnames), len(SHEETS)), (SHEETS, 27))
        words = [sheet.encode() for sheet in REMOVED] + [b'#REF!']
        with ZipFile(self.book) as archive:
            parts = [name for name in archive.namelist() if name != 'xl/vbaProject.bin']
            self.assertIn('docProps/app.xml', parts)
            found = [(name, word.decode()) for name in parts for word in words if word in archive.read(name)]
        self.assertEqual(found, [])
        self.assertEqual([name for name, text in self.view.names.items() if any(sheet in text for sheet in REMOVED)], [])
        package_macro.verify_engine_candidate(self.book)
        self.assertEqual(check_workbook_commit.audit_engine_candidate(self.book, shipped=True), 0)
        self.assertLessEqual(set(REMOVED), set(check_workbook_commit.RETIRED_IN_CANDIDATE))
        index = [cell.value for address, cell in self.view.sheet('Appendix').items() if address.startswith('B')]
        self.assertEqual([text for text in index if text in ('Conversion calculation', 'Withdrawal calculation')], [])
        self.assertIn('Conversion detail', index)

    def test_comparison_views(self) -> None:
        """The comparison's two sheets hold no model formula, read the engine, and keep their four chart ranges."""
        names = conversion_layout.chart_names()
        self.assertEqual(sorted(names), ['RMChartConversion' + column for column in 'ALSU'])
        local = {name: text for (sheet, name), text in self.view.local_names.items() if sheet == conversion_layout.DETAIL}
        self.assertEqual({name: local.get(name) for name in names}, names)
        for address, source in SETTINGS.items():
            self.assertIn(f'ISBLANK(Income_Targeting!${source[0]}${source[1:]})', self.view.cell('Engine_State', address).formula)
        detail = self.view.sheet(conversion_layout.DETAIL)
        self.assertEqual(sorted(address for address, cell in detail.items() if cell.is_formula), ['A2', 'D3'])
        view = self.view.sheet(conversion_layout.VIEW)
        formulas = {address: cell.formula for address, cell in view.items() if cell.is_formula}
        self.assertEqual(len(formulas), 45)
        self.assertEqual([address for address, text in formulas.items() if any(sheet in text for sheet in REMOVED)], [])
        summary = conversion_layout._summary()
        self.assertEqual({address: formulas.get(address) for address in summary}, summary)

    def test_budget(self) -> None:
        """The build is within its budget with 27 sheets, and its formula cells are those of before less the model's."""
        measured = workbook_budget.measure(self.book)
        budget = workbook_budget.load_budget(ROOT / 'tests' / 'workbook_budget.json', 'build')
        print('build: ' + ', '.join(f'{name} {value}' for name, value in measured.totals.items()))
        self.assertEqual(workbook_budget.findings(measured, budget, exempt=('file_bytes',)), [])
        self.assertEqual((measured.totals['sheets'], budget['sheets']), (len(SHEETS), len(SHEETS)))
        self.assertEqual(measured.totals['formula_cells'], budget['formula_cells'])
        # Unit K9-6 split the 17 formulas over 800 characters into helper cells, which are formula cells too.
        helpers = sum(len(engine_candidate.formula_parts(self.view, sheet)) for sheet in self.view.sheetnames)
        self.assertEqual(measured.totals['formula_cells'] - helpers, BEFORE_FORMULAS - MODEL_FORMULAS + STAGED_FORMULAS + RESULT_LINE
                         + PLAN_INPUTS_STATUS + MARKET_STATES + TAB_CLEANUP + MARKET_KEY
                         + sum(FUNDS.values()))
        self.assertEqual((budget['long_formulas'], budget['longest_formula']), (1110, 799))


class CompletedRun(unittest.TestCase):
    """T3 on a completed 1,000-pair run of the build, and what recalculating it costs."""

    completed: Path

    @classmethod
    def setUpClass(cls) -> None:
        """Take the completed run of the fresh build."""
        if not parity.calc_required():
            raise unittest.SkipTest('The completed run requires ENGINE_PARITY_REQUIRE_CALC=1')
        cls.completed = fresh_risk_fixture.fresh_risk_run()

    def test_run_is_current(self) -> None:
        """The run is current with the counts and the three paths of the example, on the 27 sheets."""
        with Workbook(self.completed) as book:
            self.assertEqual(tuple(sheet for sheet in SHEETS if sheet not in book.parts), ())
            self.assertEqual([sheet for sheet in REMOVED if sheet in book.parts], [])
            data, home = book['Risk_Data'], book['Engine_State']
            record = home['BB3'].value
            self.assertTrue(isinstance(record, str) and record.startswith('native-risk-v6|'))
            self.assertEqual((data['Z1'].value, data['Z5'].value, data['Z6'].value), ('current', 'current', 'complete'))
            self.assertEqual((data['Z8'].value, data['BB20'].value), (record, record))
            self.assertEqual([data[f'Z{row}'].value for row in (10, 11)], [1000, 2026])
            trials, paths = book[trial.SHEET], book[funding_paths.DATA_SHEET]
            ids = [trials[f'A{row}'].value for row in range(trial.FIRST, trial.LAST + 1)]
            self.assertEqual(sum(value not in (None, '') for value in ids), 2033)
            path_ids = [paths[f'A{row}'].value for row in range(funding_paths.FIRST_ROW, funding_paths.LAST_ROW + 1)]
            self.assertEqual(tuple(path_ids), fresh_risk_fixture.EXAMPLE_RANKS)
            status = book['Risk_Settings']['A44'].value
            self.assertEqual((status, data['Z9'].value), ('Updated 1,000 paired paths and 33 stress cases.',) * 2)

    def test_recalculation_time(self) -> None:
        """Recalculating the completed run fits the fixture's limit, and the seconds it took are printed."""
        with TemporaryDirectory(prefix='phase-5-') as folder:
            started = time.monotonic()
            example_values.recalculate(self.completed, Path(folder) / 'recalculated.xlsx', soffice=parity.SOFFICE or 'soffice',
                                       timeout=fresh_risk_fixture.RUN_TIMEOUT, market_status='current')
            seconds = time.monotonic() - started
        print(f'completed-run recalculation: {seconds:.0f} s (fixture limit {fresh_risk_fixture.RUN_TIMEOUT} s)')
        self.assertLess(seconds, fresh_risk_fixture.RUN_TIMEOUT)


if __name__ == '__main__':
    unittest.main()
