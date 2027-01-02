"""Phase 4 of the cutover (unit K9-4): the trial model is gone from the workbook and from the source.

The built workbook loses the nine sheets that priced one market path at a time (``REMOVED``) and row 7
of the two capture sheets, the templates that read them. The source that authored them is deleted, and
``tools/build_model.sh`` keeps one route. Stored results, ranks, names and every figure stay.

- T1. Sheet set: the build holds ``SHEETS``, the 37 sheets of before less the nine.
- T2. No dangling reference: no part of the package names a removed sheet or holds ``#REF!``.
- T3. Stored layout fixed: the engine's output names, the row 6 headers, the rank helpers and the
  status column of ``Risk_Data`` are where they were, with the same text.
- T4. Figures fixed: the market identity block keeps its text, but for ``Engine_State!F3``, which no
  longer reads the removed path code and gives the same value. A completed run is current, and its
  counts and stored copies are those of before. Equality of every saved value with the build of
  before is shown once by comparing the two packages, and its counts are in the pull request.
- T5. One build, one runner: one build route, the engine modules only, and no engine module changed.
- T6. Nothing imports a deleted module, and the ``' Python:`` headers of the engine modules resolve.
- T7. Every test that retired with the model is recorded with its reason, and no other test is gone: the
  tests of before, less the recorded retirements, plus the recorded additions, are the tests of now.

``Sources`` needs no workbook, ``Built`` reads the fresh build and ``CompletedRun`` a completed run of
it. Without ``ENGINE_PARITY_REQUIRE_CALC=1`` the recalculation is skipped by name; with it a missing
Calc fails.

One exception is counted here and not hidden: the draft the build starts from still has a sheet
named ``Market_Paths``. It holds only the market identity block, which the build moves to
``Engine_State`` before it drops the sheet (``STAGING``).
"""

from __future__ import annotations

import ast
from collections import Counter
from collections.abc import Iterable
from hashlib import sha256
from pathlib import Path
import re
from tempfile import TemporaryDirectory
import time
import unittest
from unittest.mock import patch
from zipfile import ZipFile

import base_calculation_order as order
import check_workbook_commit
import cp4_gate
from cutover import dispositions, market_controls
from cutover.generator_headers import resolve_header, resolve_market_header
import cutover_record
import engine_candidate
import engine_market_layout as layout
import engine_parity as parity
import engine_state_mac
import example_values
import fresh_risk_fixture
import package_macro
from release_workbook import APPROVED_WORKBOOKS, EngineReleaseReceipt
from risk_engine import generator, market_batch
from risk_engine.market_layout import funding_paths, trial
from test_cutover_phase_3 import known_tests
import vba_lint
from vba_modules import ENGINE, HARNESS
import workbook_budget
from workbook_formulas import FormulaView, area, references
from xlsx_read import Workbook

ROOT = Path(__file__).resolve().parents[1]
HOME = 'Engine_State'
# The trial model: the nine sheets this unit removes from the workbook.
REMOVED = ('Market_Paths', 'Random_Numbers', 'Trial_Inputs', 'Trial_Cash_Flow', 'Trial_Projection', 'Trial_Roth_Access',
           'Trial_Healthcare', 'Trial_Checks', 'Trial_Funding_Calc')
# This unit left 28 sheets. Unit K9-5 removed one of them, Targeting_Calc, and the tab cleanup of v1.8.0 another,
# Funding_Paths. The fund list added one: 27 (test_cutover_phase_5 holds it).
SHEETS = ('Start Here', 'Summary', 'Plan Inputs', 'Inputs', 'Appendix', 'Planning Metrics', 'Asset_Allocation',
          'Fund_List', 'Income_Targeting',
          'Risk_Settings', 'Tax_Tables', 'Annual Detail', 'Risk Results', 'Cash_Flow', 'Projection',
          'Roth_Access', 'Healthcare', 'Checks', 'Conversion Detail', 'Report_Data', 'Risk_Data',
          'Funding_Path_Data', 'Risk_Trials', 'Year_Policy', 'Funding_Detail', 'Engine_State',
          'Path_Ledger')
# The 14 source files deleted whole.
DELETED = ('tools/vba/RunMarketRisk.bas', 'tools/vba/RunnerFilingPreflight.fragment',
           'tools/vba/RunnerMultiStatePreflight.fragment', 'tools/vba/RunnerStatePreflight.fragment',
           'tools/vba/tests/RunnerChecks.fragment', 'tools/vba/tests/RunnerStageProfile.fragment',
           'tools/native_bootstrap.py', 'tools/state_policy_runner.py', 'tools/filing_native_candidate.py',
           'tools/filing_policy_runner.py', 'tools/native_random.py', 'tools/native_balance_checks.py',
           'tools/ordered_input_runner.py', 'tools/native_capture_layout.py')
# The draft's staging sheet for the market identity block, and the product files that still name it:
# the build that moves the block and drops the sheet, the three authors of the block, the reader's
# fallback for the published v1.7.0 layout, and the audit that refuses the nine sheets by name.
STAGING = 'Market_Paths'
# The engine's stored results, where the engine writes them.
NAMES = {'Engine_Out_MarketIDs': 'Risk_Trials!$A$8:$A$2040', 'Engine_Out_MarketTrials': 'Risk_Trials!$B$8:$JZ$2040',
         'Engine_Out_MarketPathIDs': 'Funding_Path_Data!$A$8:$A$10',
         'Engine_Out_MarketPaths': 'Funding_Path_Data!$B$8:$GBH$10',
         'Engine_LiveMarketContext': 'Engine_State!$BB$3', 'Engine_MarketReady': 'Engine_State!$AL$3',
         'Engine_MarketContext': 'Risk_Data!$Z$8', 'Engine_MarketStatus': 'Risk_Data!$Z$1'}
LOCAL_NAMES = {'RiskTrialResults': "'Risk_Trials'!$B$8:$JZ$2040", 'RiskTrialIDs': "'Risk_Trials'!$A$8:$A$2040",
               'RiskPathResults': "'Funding_Path_Data'!$B$8:$GBH$10", 'RiskPathTrials': "'Funding_Path_Data'!$A$8:$A$10"}
CAPTION = 'Saved trials start in row 8. Use View path on Summary to see one path year by year.'
# The stress end age no longer reads the removed path code; at the code's only value, 0, it gave this.
END_AGE = 'MAX(Inputs!B53,0)'
# Texts of the stored layout, each as (cells, SHA-256 of its lines), taken from the build of before this unit.
HEADERS = {'Risk_Trials': (288, 'd19c280e6dadb9032fbfba6aed0b865b88f71470ed16c9340bcbf4e00279fc95'),
           'Funding_Path_Data': (4792, '5251084a81406c9d83cc12d2517900ae3b5f80ef9304d154b9c801c2d661f740')}
RANKS = (2000, 'f63fc0f3dea6fd6c5fd5ff8ea5c1ffda0a12666511e899cb4b9e143266017aea')
STATUS = (37, '5527475790af8da1a529bc4411d7a0f954ae3fa71ee58bab62c6f6337f12169c')
# The block names visible cells of Plan Inputs, so its digest follows the layout of cp4-l1a1 (it was 770935aa...). Since
# cp5-h5b its two checks of the past returns, AL5 and AL6, ask in both healthcare modes (it was 2751fb51...). cp6-u2
# changed one text of the market check, in BF57 (it was 06123b45...).
# The tab cleanup took 45 law figures out of the market list, so 45 rows of three cells and 3 chunks left the block: 2,307 became 2,169.
# test_tab_cleanup holds every other row in its order.
# The market list then took the 11 entry rows and 98 law figures of v1.8.0: 109 rows of three cells and 7 chunks (it was fa304b33...).
# The entries and figures of the funds then took the place of those of the five asset classes: 337 rows more, 21 chunks and a wider grid of
# correlations (it was 2503, cc8facc5...). test_cp6_scope holds every other row in its order.
# The Treasury answers then added 40 rows of three cells and 2 chunks (it was 3610, c7543596...).
# VXF, BNDX and VGIT then added 15 rows, and the 32 texts of the listed figures became 5: 12 rows and a chunk fewer (it was 3732, 896f6de7...).
BLOCK = (3695, '373d610222ccfbe3de34faa421423ad5c8a66c7be956aebcb0f15ff42cedabce')
# The engine modules: how many, and the SHA-256 of their names and digests. This unit changed none (the digest was
# a5bdaed4...). Unit K9-5 deleted one line of EngineSheetRead, the refresh of Targeting_Calc, which gives this
# digest; test_cutover_phase_5 holds that the edit is that one line and that the other 30 modules are unchanged.
# The CP3 record of the CP4 gate holds the same 31 modules part by part, and the test proves it by this digest. So
# the modules of the tree are held to that record, but for the parts a task of milestone L05 declares.
MODULES = (31, '771509e3794c52776e22db0cce503680b606a9bea3aa28b6bfbcb0a56812420f')
# The fewest Python files the import census must read under tools/ and tests/ (716 after this unit, 697 after
# unit K9-5 deleted the formula model's files).
SCANNED = 680


def digest(lines: Iterable[str]) -> str:
    """The SHA-256 of some lines of text, in the order given."""
    return sha256('\n'.join(lines).encode('utf-8')).hexdigest()


def texts(view: FormulaView, sheet: str, part: str, *, skip: tuple[str, ...] = ()) -> tuple[int, str]:
    """The filled cells of a range, as how many and the SHA-256 of each address with its formula or entry."""
    cells = view.sheet(sheet)
    lines = []
    for address in area(part, sheet).cells():
        cell = cells.get(address)
        if address in skip or cell is None or (cell.formula is None and cell.value in (None, '')):
            continue
        # A formula is read whole: unit K9-6 moved arguments of the long ones to helper cells (formula_split).
        lines.append(f'{address}\t={engine_candidate.whole_formula(view, sheet, address)}' if cell.is_formula
                     else f'{address}\t{cell.value!r}')
    return len(lines), digest(lines)


def block(view: FormulaView) -> tuple[int, str]:
    """The market identity block on its home but for the stress end age, as one count and one digest."""
    found = [texts(view, HOME, part, skip=('F3',)) for part in layout.BLOCK]
    return sum(count for count, _ in found), digest(text for _, text in found)


def imports(path: Path) -> set[str]:
    """The top-level modules a Python file imports, wherever in the file the import is written."""
    found: set[str] = set()
    for node in ast.walk(ast.parse(path.read_text(encoding='utf-8'))):
        if isinstance(node, ast.Import):
            found.update(alias.name.split('.')[0] for alias in node.names)
        elif isinstance(node, ast.ImportFrom) and node.module and not node.level:
            found.add(node.module.split('.')[0])
    return found


def python_files() -> list[Path]:
    """Every Python file under tools/ and tests/."""
    return sorted(path for folder in ('tools', 'tests') for path in (ROOT / folder).rglob('*.py')
                  if '__pycache__' not in path.parts)


class Sources(unittest.TestCase):
    """T5, T6 and T7 in the sources: what is deleted, what is left, and what became of each test."""

    def test_deleted_files_are_gone(self) -> None:
        """The 14 files are deleted, the lint excludes no module, and a fixture is packaged from the engine alone."""
        self.assertEqual(len(DELETED), 14)
        self.assertEqual([name for name in DELETED if (ROOT / name).exists()], [])
        self.assertFalse((ROOT / 'tools' / 'vba' / 'tests').exists())
        self.assertEqual(vba_lint.EXCLUDED, ())
        self.assertEqual(sorted(engine_state_mac.module_hashes()), sorted(module.name for module in (*ENGINE, *HARNESS)))
        for name in ('SOURCE', 'MODULE', 'package_macro', 'verify_project', 'verify_released_project'):
            self.assertFalse(hasattr(package_macro, name), name)

    def test_nothing_imports_a_deleted_module(self) -> None:
        """No Python file under tools/ or tests/ imports a deleted module or a retired test helper."""
        dead = {Path(name).stem for name in DELETED if name.endswith('.py')} | set(dispositions.RETIRED_HELPERS)
        self.assertEqual(len(dead), 8 + len(dispositions.RETIRED_HELPERS))
        files = python_files()
        self.assertEqual({path.relative_to(ROOT).as_posix(): sorted(imports(path) & dead) for path in files
                          if imports(path) & dead}, {})
        self.assertEqual([path.stem for path in files if path.stem in dead], [])
        print(f'import census: {len(files)} Python files')
        self.assertGreater(len(files), SCANNED)
        self.assertLessEqual({'tools/engine_candidate.py', 'tests/cutover/dispositions.py', 'tests/test_cutover_phase_4.py'},
                             {path.relative_to(ROOT).as_posix() for path in files})

    def test_one_build_route(self) -> None:
        """The build script takes a template and a destination and no option, and names no deleted tool."""
        source = (ROOT / 'tools' / 'build_model.sh').read_text(encoding='utf-8')
        self.assertEqual(dispositions.build_modes(source), [])
        self.assertEqual([word for word in ('native_bootstrap', 'candidate', 'package_macro.py', '--test-', '--release')
                          if word in source], [])
        self.assertEqual(source.count('example_values.py'), 1)
        self.assertNotIn('--ordered-inputs-candidate', (ROOT / 'tests' / 'fresh_risk_fixture.py').read_text('utf-8'))

    def test_engine_modules_untouched(self) -> None:
        """No engine module changed with this unit or names a removed sheet, and its 31 Python headers still resolve."""
        lines = cp4_gate.recorded_engine()
        self.assertEqual((len(lines), digest(lines)), MODULES)
        sources = {module.name: module.path.read_text('ascii') for module in ENGINE}
        self.assertEqual([(name, sheet) for name, text in sources.items() for sheet in REMOVED if sheet in text], [])
        headers = Counter(reference.split(':')[0] for text in sources.values()
                          for reference in re.findall(r"^' Python: (native_\w+:\w+)$", text, re.M))
        self.assertEqual(headers, {'native_bootstrap': 26, 'native_random': 5})
        for text in sources.values():
            for reference in re.findall(r"^' Python: (native_\w+:\w+)$", text, re.M):
                module, _, name = reference.partition(':')
                if module == 'native_bootstrap':
                    self.assertIs(resolve_market_header(reference), getattr(market_batch, name))
                else:
                    self.assertIs(resolve_header(reference), getattr(generator, name))

    def test_what_still_names_a_removed_sheet(self) -> None:
        """Each product file that names a removed sheet is listed with how often, and why it may."""
        found: dict[str, dict[str, int]] = {}
        for path in sorted((ROOT / 'tools').rglob('*')):
            if path.suffix in ('.py', '.bas', '.fragment', '.sh') and '__pycache__' not in path.parts:
                text = path.read_text(encoding='utf-8')
                if counts := {sheet: text.count(sheet) for sheet in REMOVED if sheet in text}:
                    found[path.relative_to(ROOT).as_posix()] = counts
        self.assertEqual(found, dispositions.REMOVED_SHEET_NAMES)
        self.assertEqual(sorted(file for file, counts in found.items() if set(counts) != {STAGING}),
                         sorted(dispositions.FORMULA_READERS))
        self.assertEqual(engine_candidate.DROPPED, (STAGING,))  # unit K9-5: the draft has no Funding_Calc to drop

    def test_retired_tests_are_recorded(self) -> None:
        """Every test that retired with the model is recorded once, with its reason and the tests that hold what is left."""
        current = known_tests()
        retired = {test: row for row in dispositions.TRIAL_MODEL_TESTS for test in row.tests}
        self.assertEqual(sum(len(row.tests) for row in dispositions.TRIAL_MODEL_TESTS), len(retired))
        self.assertEqual(sorted(set(retired) & current), [])
        for row in dispositions.TRIAL_MODEL_TESTS:
            self.assertTrue(row.tests and row.reason.strip())
            self.assertEqual(sorted(set(row.held_by) - current), [], row.reason)
        kept = {'test_cutover_phase_4.Sources.test_retired_tests_are_recorded'}
        mapping = dispositions.transition(set(retired) | kept, current)['mapping']
        self.assertEqual(Counter(row['status'] for row in mapping.values()), {'retired': len(retired), 'kept': 1})
        with self.assertRaisesRegex(ValueError, 'No replacement for test_gone.Gone.test_gone'):
            dispositions.transition({'test_gone.Gone.test_gone'}, current)
        gone = {test.split('.')[0] for test in retired} - {test.split('.')[0] for test in current}
        self.assertEqual([module for module in sorted(gone) if (ROOT / 'tests' / f'{module}.py').exists()], [])
        # A module this unit left with tests, which unit K9-5 then deleted, is not one of this unit's.
        gone -= {test.split('.')[0] for row in dispositions.FORMULA_MODEL_TESTS for test in row.tests}
        counts = dispositions.TRIAL_MODEL_COUNTS
        self.assertEqual({'tests': len(retired), 'modules': len(gone), 'digest': digest(sorted(retired)),
                          'not_held': sum(len(row.tests) for row in dispositions.TRIAL_MODEL_TESTS if not row.held_by)},
                         {name: counts[name] for name in ('tests', 'modules', 'digest', 'not_held')})
        for name, did in dispositions.RETIRED_HELPERS.items():
            self.assertTrue(not (ROOT / 'tests' / f'{name}.py').exists() and len(did.split()) >= 8, name)
        for name, lost in dispositions.TRIAL_MODEL_CHECKS.items():
            self.assertTrue((ROOT / name).is_file() and lost.strip(), name)


    def test_no_other_test_is_gone(self) -> None:
        """The tests of before, less the retired ones, plus the added ones, are the tests of now."""
        current = known_tests()
        counts = dispositions.TRIAL_MODEL_COUNTS
        retired = {test for row in dispositions.TRIAL_MODEL_TESTS for test in row.tests}
        moved = {old: new for old, new, _ in dispositions.TRIAL_MODEL_MOVES}
        self.assertEqual((len(moved), len(set(moved.values()))), (12, 12))
        self.assertEqual(sorted((set(moved) | retired) & current), [])
        # One moved test retired with the formula model in unit K9-5, which has its row; the other eleven exist.
        later = {test for row in dispositions.FORMULA_MODEL_TESTS for test in row.tests}
        self.assertEqual(sorted(set(moved.values()) - current),
                         ['test_risk_state_quote_contract.LocalSourceTests.test_later_years_share_only_the_opening_links'])
        self.assertEqual(sorted(set(moved.values()) - current - later), [])
        self.assertEqual(sorted(set(moved) & retired), [])
        own = {test for test in current if test.startswith('test_cutover_phase_4.')}
        added = set(dispositions.TRIAL_MODEL_ADDED) | own
        self.assertEqual(sorted(added - current), [])
        self.assertEqual(sorted(added & set(moved.values())), [])
        self.assertEqual(len(added), counts['added'])
        # A moved test is one ID gone and one ID new, so it leaves the count as it was.
        # Unit K9-5 then retired and added tests of its own, which its record counts the same way.
        # Units K9-6 and K9-7 added tests after that and retired none, and the closeout retired and added some.
        after, later_still, last = dispositions.FORMULA_MODEL_COUNTS, dispositions.LONG_FORMULA_COUNTS, dispositions.IFERROR_COUNTS
        closeout = dispositions.CLOSEOUT_COUNTS
        self.assertEqual(after['before'], counts['before'] - len(retired) + len(added))
        self.assertEqual(later_still['before'], after['before'] - after['tests'] + after['added'])
        self.assertEqual(last['before'], later_still['before'] - later_still['tests'] + later_still['added'])
        self.assertEqual(closeout['before'], last['before'] - last['tests'] + last['added'])
        # The records after the closeout carry the count to now (dispositions.tests_now).
        self.assertEqual(len(current), dispositions.tests_now())


class Built(unittest.TestCase):
    """T1 to T5 on the fresh build, read without recalculating it."""

    book: Path
    view: FormulaView

    @classmethod
    def setUpClass(cls) -> None:
        """Open the fresh build."""
        cls.book = fresh_risk_fixture.fresh_risk_workbook()
        cls.view = FormulaView(cls.book)
        cls.addClassCleanup(cls.view.close)

    def test_sheet_set(self) -> None:
        """The build holds its sheets, and no part of it names a removed sheet or holds a broken reference."""
        self.assertEqual(tuple(self.view.sheetnames), SHEETS)
        self.assertEqual(len(SHEETS), 37 - len(REMOVED) - 2 + 1)
        words = [sheet.encode() for sheet in REMOVED] + [b'#REF!']
        with ZipFile(self.book) as archive:
            parts = [name for name in archive.namelist() if name != 'xl/vbaProject.bin']
            self.assertIn('docProps/app.xml', parts)
            found = [(name, word.decode()) for name in parts for word in words if word in archive.read(name)]
        self.assertEqual(found, [])
        self.assertEqual([name for name, text in self.view.names.items() if any(sheet in text for sheet in REMOVED)], [])
        package_macro.verify_engine_candidate(self.book)
        self.assertEqual(sorted(item for item in check_workbook_commit.engine_parts(self.book) if item.startswith('module ')),
                         sorted(f'module {module.name}' for module in ENGINE))
        self.assertEqual(check_workbook_commit.audit_engine_candidate(self.book, shipped=True), 0)
        self.assertLessEqual(set(REMOVED), set(check_workbook_commit.RETIRED_IN_CANDIDATE))
        # The fresh build is what a release commit holds: approved with an engine receipt it passes the commit check.
        approved = {sha256(self.book.read_bytes()).hexdigest(): EngineReleaseReceipt('v1.8.0')}
        with patch.dict(APPROVED_WORKBOOKS, approved):
            check_workbook_commit.check_sample_workbook(self.book)
        with self.assertRaisesRegex(ValueError, 'approved synthetic artifact'):
            check_workbook_commit.check_sample_workbook(self.book)

    def test_stored_layout(self) -> None:
        """The stored results keep their names, headers, rank helpers and status column; row 7 and the selector are gone."""
        self.assertEqual({name: self.view.names.get(name, '').replace("'", '') for name in NAMES}, NAMES)
        self.assertEqual({name: text for (sheet, name), text in self.view.local_names.items() if sheet == trial.SHEET},
                         LOCAL_NAMES)
        self.assertEqual({sheet: texts(self.view, sheet, f'A6:{last}6')
                          for sheet, last in ((trial.SHEET, 'KB'), (funding_paths.DATA_SHEET, funding_paths.SIGNATURE))},
                         HEADERS)
        self.assertEqual(texts(self.view, trial.SHEET, 'KA8:KB1007'), RANKS)
        self.assertEqual(texts(self.view, 'Risk_Data', 'Z1:Z47'), STATUS)
        for sheet in (trial.SHEET, funding_paths.DATA_SHEET):
            cells = self.view.sheet(sheet)
            self.assertEqual([address for address, cell in cells.items() if re.fullmatch('[A-Z]+7', address)
                              and (cell.is_formula or cell.value not in (None, ''))], [], sheet)
            # Task cp6-freshness: A3 says whether the stored run is out of date. No other cell outside the rank helpers is a formula.
            self.assertEqual({address: cell.formula for address, cell in cells.items() if cell.is_formula
                              and not re.fullmatch('K[AB][0-9]+', address)}, {'A3': "'Risk Results'!$B$3"}, sheet)
        captions = {address: self.view.cell(trial.SHEET, address).value for address in ('A1', 'A2', 'B3')}
        self.assertEqual(captions, {'A1': 'Market trial results', 'A2': CAPTION, 'B3': None})

    def test_identity_survives(self) -> None:
        """The identity block is on Engine_State with its text of before, closed over the input sheets."""
        self.assertEqual(block(self.view), BLOCK)
        self.assertEqual(self.view.cell(HOME, 'F3').formula, END_AGE)
        formulas = [address for part in layout.BLOCK for address in area(part, HOME).cells()
                    if self.view.cell(HOME, address).is_formula]
        # Less a segment and a check of each of the 45 figures the tab cleanup took out, and 3 chunks. The 109 entry rows
        # and law figures of v1.8.0 added two each, and 7 chunks. The funds added 735 in place of the five asset classes,
        # and the Treasury answers 82. VXF, BNDX and VGIT took out 25: 15 segments more, 27 texts of listed figures fewer, and a chunk.
        self.assertEqual(len(formulas), 1559 - 93 + 225 + 735 + 82 - 25)
        controls = order.market_controls(self.view)
        # The helper cells of the long formulas (unit K9-6) are counted apart: the cells of before are unchanged.
        helpers = {(sheet, reference.replace('$', '')) for sheet in order.SHEETS
                   for reference in engine_candidate.formula_parts(self.view, sheet)}
        # Task cp5-c1 added two of Inputs: the checks of the HSA's owner and its share of long-term care.
        # Task cp5-h1-4 added one of Inputs: the check of a birth month reads the survivor's share of the benefit, B55.
        self.assertEqual(Counter(sheet for sheet, _ in set(controls) - helpers),
                         # VXF, BNDX and VGIT: 51 cells of their rows and the 5 joined texts here, and 25 cells fewer on the state sheet.
                         {HOME: 2396 + 82 - 25, 'Fund_List': 608 + 80 + 51 + 5, 'Asset_Allocation': 553, 'Inputs': 477 + 1, 'Tax_Tables': 46 - 6})
        self.assertEqual(Counter(sheet for sheet, _ in set(controls) & helpers),
                         {HOME: 36, 'Inputs': 63, 'Asset_Allocation': 38})
        direct = {item.sheet for address in formulas
                  for item in references(engine_candidate.whole_formula(self.view, HOME, address), HOME, self.view)}
        self.assertEqual(direct, {HOME, 'Inputs', 'Plan Inputs', 'Tax_Tables', 'Fund_List', 'Asset_Allocation', 'Risk_Settings'})
        inventory = market_controls.inventory(self.view, cutover_record.control)
        self.assertEqual((len(inventory['sources']), len(inventory['chunks']), len(inventory['settings'])),
                         (721 - 45 + 109 + 337 + 40 + 15 - 27, 46 - 3 + 7 + 21 + 2 - 1, 26))
        self.assertEqual(self.view.cell('Risk_Data', 'AB2').formula, 'Engine_State!AL3')
        self.assertEqual(self.view.cell('Risk_Data', 'BB20').formula, 'IF($Z$1="current",Engine_State!$BB$3,"")')
        with Workbook(self.book) as book:
            home, data = book[HOME], book['Risk_Data']
            record = home['BB3'].value
            self.assertTrue(isinstance(record, str) and record.startswith('native-risk-v6|'))
            # The lines of the 35 listed funds and the 5 starter mixes hold 305 marks of their own (test_cutover_phase_3m).
            self.assertEqual((record.count('|'), len(record) < 32767), (722 - 45 + 109 + 337 + 40 + 15 - 27 + 305, True))
            self.assertEqual([home[address].value for address in ('AL3', 'AL4', 'AL5', 'AL6')], ['OK'] * 4)
            self.assertEqual((data['Z1'].value, data['Z5'].value, data['AB2'].value), ('none', 'incomplete', 'OK'))
            self.assertIn(data['Z8'].value, (None, ''))

    def test_budget(self) -> None:
        """The build is within its budget, with its sheets, and the removal is in the figures."""
        measured = workbook_budget.measure(self.book)
        budget = workbook_budget.load_budget(ROOT / 'tests' / 'workbook_budget.json', 'build')
        print('build: ' + ', '.join(f'{name} {value}' for name, value in measured.totals.items()))
        self.assertEqual(workbook_budget.findings(measured, budget, exempt=('file_bytes',)), [])
        self.assertEqual((measured.totals['sheets'], budget['sheets']), (len(SHEETS), len(SHEETS)))
        self.assertEqual(measured.totals['formula_cells'], budget['formula_cells'])
        self.assertLess(measured.totals['formula_cells'], 997030 - 700247)


class CompletedRun(unittest.TestCase):
    """T3 and T4 on a completed 1,000-pair run of the build, and what recalculating it costs."""

    completed: Path

    @classmethod
    def setUpClass(cls) -> None:
        """Take the completed run of the fresh build."""
        if not parity.calc_required():
            raise unittest.SkipTest('The completed run requires ENGINE_PARITY_REQUIRE_CALC=1')
        cls.completed = fresh_risk_fixture.fresh_risk_run()

    def test_run_is_current_and_figures_hold(self) -> None:
        """The run is current with the counts and paths of before, and every stored copy of the record is the live one.

        The three selected paths are those of the Python run of the example. The recorded plan of v1.7.0 has others
        (``market_thousand.RANKS``). The report's own
        figures for this run are held by the ``release_workbook`` step "Verify the public PDF matches the release
        plan and a run of the release" (``tests/example_pdf_acceptance.py``), which reads this same run.
        """
        with Workbook(self.completed) as book:
            self.assertEqual(tuple(sheet for sheet in SHEETS if sheet not in book.parts), ())
            self.assertEqual([sheet for sheet in REMOVED if sheet in book.parts], [])
            data, home = book['Risk_Data'], book[HOME]
            record = home['BB3'].value
            self.assertTrue(isinstance(record, str) and record.startswith('native-risk-v6|'))
            self.assertEqual((data['Z1'].value, data['Z5'].value, data['Z6'].value), ('current', 'current', 'complete'))
            self.assertEqual((data['Z44'].value, data['AB2'].value, home['AL3'].value), (True, 'OK', 'OK'))
            self.assertIsNone(data['Z8'].formula)
            self.assertEqual((data['Z8'].value, data['BB20'].value), (record, record))
            self.assertEqual([data[f'Z{row}'].value for row in (10, 11)], [1000, 2026])
            rows = 2 * data['Z10'].value + 33
            trials, paths = book[trial.SHEET], book[funding_paths.DATA_SHEET]
            ids = [trials[f'A{row}'].value for row in range(trial.FIRST, trial.LAST + 1)]
            self.assertEqual((rows, sum(value not in (None, '') for value in ids)), (2033, 2033))
            path_ids = [paths[f'A{row}'].value for row in range(funding_paths.FIRST_ROW, funding_paths.LAST_ROW + 1)]
            self.assertEqual(path_ids, [data[f'Z{row}'].value for row in (12, 13, 14)])
            self.assertEqual(tuple(path_ids), fresh_risk_fixture.EXAMPLE_RANKS)
            self.assertEqual(len(set(path_ids) & set(ids)), 3)
            copies = [trials[f'{column}{row}'].value for column in ('B', trial.SIGNATURE)
                      for row in range(trial.FIRST, trial.FIRST + rows)]
            copies += [paths[f'{column}{row}'].value for column in ('B', funding_paths.SIGNATURE)
                       for row in range(funding_paths.FIRST_ROW, funding_paths.LAST_ROW + 1)]
            self.assertEqual((len(copies), set(copies)), (4072, {record}))
            self.assertEqual([address for sheet in (trials, paths) for address in ('A7', 'B7', 'C7')
                              if sheet[address].value not in (None, '')], [])
            status = book['Risk_Settings']['A44'].value
            self.assertEqual((status, data['Z9'].value), ('Updated 1,000 paired paths and 33 stress cases.',) * 2)

    def test_recalculation_time(self) -> None:
        """Recalculating the completed run fits the fixture's limit, and the seconds it took are printed."""
        # The guide's rule for a Calc limit: the measured seconds times 2.55, rounded up to ten, never under 60.
        measured, limit = fresh_risk_fixture.MEASURED_RUN_SECONDS, fresh_risk_fixture.RUN_TIMEOUT
        self.assertEqual(limit, max(60, -(-(measured * 255) // 1000) * 10))
        with TemporaryDirectory(prefix='phase-4-') as folder:
            started = time.monotonic()
            example_values.recalculate(self.completed, Path(folder) / 'recalculated.xlsx', soffice=parity.SOFFICE or 'soffice',
                                       timeout=fresh_risk_fixture.RUN_TIMEOUT, market_status='current')
            seconds = time.monotonic() - started
        print(f'completed-run recalculation: {seconds:.0f} s (fixture limit {fresh_risk_fixture.RUN_TIMEOUT} s)')
        self.assertLess(seconds, fresh_risk_fixture.RUN_TIMEOUT)


if __name__ == '__main__':
    unittest.main()
