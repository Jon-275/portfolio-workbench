"""Check that partial or mismatched runs cannot qualify the six-state release."""

from collections.abc import Iterator
from contextlib import contextmanager
from json import dumps
from pathlib import Path
from sys import executable
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest import TestCase
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import Workbook as DraftWorkbook

from package_macro import package_engine_candidate
from prepare_report_print import report_tax_scope
import six_state_release_matrix as matrix
from six_state_release_matrix import (
    CASES, CHART_SOURCES, EDITOR_SHEETS, SHARED_FIXTURE_MODE, _ordinary_controls, case_route, chart_gaps, checked_matrix,
    digest, equal_package, independent_result, observations, ordinary_spec, run_comparison, validate_spec, verify_batch,
    verify_workbook_contents, worksheet_formulas, write_json,
)
from xlsx_read import MAIN, Cell, scan_errors
from xlsx_values import write_values
from fresh_risk_fixture import fresh_risk_run


RELEASE = Path(__file__).resolve().parents[1] / 'workbook' / 'portfolioworkbench-model.xlsm'


REPORT = dumps({'outcomes': 2033, 'ranked_histories': 3, 'compared_fields': 595823, 'base_years': 43,
                'base_compared_fields': 5000, 'return_tape_sha256': 'a' * 64, 'inflation_tape_sha256': 'b' * 64},
               separators=(',', ':'))


def specification() -> dict:
    """Return a complete synthetic input map without running desktop Excel."""
    return {'candidate_sha256': 'a' * 64, 'seed': 2026, 'fixture_mode': SHARED_FIXTURE_MODE,
            'cases': {name: {'slot': 1, 'verify': ['verified-comparator.py', '{saved}']}
                      for name in CASES}}


class FictionalBook:
    """Give sheets by name and, in a loop, one by one, as the workbook reader does."""

    def __init__(self, cells: dict[tuple[str, str], Cell]) -> None:
        """Sort the cells by sheet."""
        self.sheets: dict[str, dict[str, Cell]] = {}
        for (sheet, address), cell in cells.items():
            self.sheets.setdefault(sheet, {})[address] = cell

    def __getitem__(self, name: str) -> dict[str, Cell]:
        """Return the cells of one sheet by address."""
        return self.sheets[name]

    def __iter__(self) -> Iterator[SimpleNamespace]:
        """Loop over the sheets."""
        for name, cells in self.sheets.items():
            yield SimpleNamespace(title=name, iter_rows=lambda cells=cells: [list(cells.values())])


class WithheldChartTests(TestCase):
    """A save made while the plan is out of date holds #N/A in each chart source, and no other error."""

    def setUp(self) -> None:
        """Make a fictional stale save: every chart source withheld, and one ordinary cell on another sheet."""
        formula = 'IF(Engine_BaseStatus="current",IF(1<=$Q$2,Report_Data!P5,""),NA())'
        self.cells = {('Report_Data', address): Cell(address, '#N/A', 'e', formula) for address in CHART_SOURCES}
        self.cells['Summary', 'B4'] = Cell('B4', 'Out of date', 'str', 'Engine_Banner')
        self.cells['Engine_State', 'B2'] = Cell('B2', 'stale', 'str', 'status')
        self.cells['Engine_State', 'B3'] = Cell('B3', 1, 'n', 'count')
        state = matrix.engine_context
        self.cells['Engine_State', state.CELLS['Engine_ChunkCount']] = Cell('', 1, 'n', 'count')
        self.cells['Engine_State', f'B{state.LIVE_ROW}'] = Cell('', 'edited', 'str', 'live')
        self.cells['Engine_State', f'B{state.STORED_ROW}'] = Cell('', 'before', 's', None)

    def check(self) -> None:
        """Scan the save as the stale transition does."""
        book = FictionalBook(self.cells)
        scan_errors(book, chart_gaps(book))

    def test_exactly_the_withheld_chart_sources_are_accepted(self) -> None:
        """Five columns of 126 rows. The strict scan of every other save refuses them."""
        self.assertEqual((len(CHART_SOURCES), CHART_SOURCES[0], CHART_SOURCES[-1]), (630, 'A2', 'AH127'))
        self.check()
        with self.assertRaisesRegex(AssertionError, 'Found 630'):
            scan_errors(FictionalBook(self.cells))

    def test_every_other_error_is_refused(self) -> None:
        """#N/A in another place, another error or a figure in a chart source, another formula there, a current plan."""
        gate = self.cells['Report_Data', 'AF9'].formula
        for sheet, address, cell, message in (
                ('Report_Data', 'B9', Cell('B9', '#N/A', 'e', gate), 'Found 1 .*Report_Data!B9'),
                ('Report_Data', 'A128', Cell('A128', '#N/A', 'e', gate), 'Found 1 .*Report_Data!A128'),
                ('Summary', 'A2', Cell('A2', '#N/A', 'e', gate), 'Found 1 .*Summary!A2'),
                ('Report_Data', 'AF9', Cell('AF9', '#REF!', 'e', gate), 'AF9 does not withhold'),
                ('Report_Data', 'AF9', Cell('AF9', '#N/A', 'str', gate), 'AF9 does not withhold'),
                ('Report_Data', 'AF9', Cell('AF9', 41_000.5, 'n', gate), 'AF9 does not withhold'),
                ('Report_Data', 'AF9', Cell('AF9', '#N/A', 'e', 'Report_Data!P5'), 'AF9 does not withhold'),
                ('Report_Data', 'AF9', Cell('AF9', '#N/A', 'e', None), 'AF9 does not withhold'),
                ('Engine_State', 'B2', Cell('B2', 'current', 'str', 'status'), 'Expected stale')):
            with self.subTest(sheet=sheet, cell=cell), patch.dict(self.cells, {(sheet, address): cell}):
                with self.assertRaisesRegex((AssertionError, ValueError), message):
                    self.check()

    def test_only_the_stale_save_may_hold_them(self) -> None:
        """The edited save before it is scanned as strictly as every other."""
        self.cells['Risk_Data', 'Z2'] = Cell('Z2', 'schema', 's', None)
        cells = FictionalBook(self.cells)

        @contextmanager
        def opened(path: Path) -> Iterator[FictionalBook]:
            """Give each of the four saves the same fictional cells."""
            yield cells

        quiet = ('_completed_batch', 'check_transition', 'check_hidden_risk_results', 'compare_retained', 'write_values',
                 'verify_workbook_contents')
        scanned = []

        def scan(book: FictionalBook, allowed: frozenset[str] = frozenset()) -> None:
            """Record what each scan is told to accept."""
            scanned.append(len(allowed))

        for name in quiet:
            self.enterContext(patch.object(matrix, name))
        with (patch.object(matrix, 'Workbook', opened), patch.object(matrix, 'vba_identity', return_value='same'),
              patch.object(matrix, 'stale_edit', return_value=('F32', 54_000)), patch.object(matrix, 'scan_errors', scan)):
            matrix.verify_stale_transition(Path('input'), 3, Path('first'), Path('stale'), Path('saved'))
        self.assertEqual(scanned, [0, 630])


class SixStateMatrixEvidenceTests(TestCase):
    def test_ordinary_spec_checks_each_case_with_the_shared_verifier(self) -> None:
        """Pin the candidate, the ordinary household of each profile and the verifier's case."""
        with TemporaryDirectory() as temporary:
            candidate = Path(temporary) / 'candidate.xlsm'
            candidate.write_bytes(b'reviewed release')
            spec = ordinary_spec(candidate)
            self.assertEqual((spec['candidate_sha256'], spec['seed'], spec['fixture_mode']),
                             (digest(candidate), 2026, SHARED_FIXTURE_MODE))
        for name, case in spec['cases'].items():
            state, profile = case_route(name)
            self.assertEqual(case['overrides'], _ordinary_controls(profile, 'F'))
            self.assertEqual(Path(case['verify'][2]).name, 'shared_state_verify.py')
            self.assertEqual(case['verify'][3:], ['{input}', '{saved}', state, profile])

    def test_ordinary_spec_pins_the_requested_seed(self) -> None:
        """Another seed is written to both the spec and every case's market setting."""
        with TemporaryDirectory() as temporary:
            candidate = Path(temporary) / 'candidate.xlsm'
            candidate.write_bytes(b'reviewed release')
            spec = ordinary_spec(candidate, seed=7)
        self.assertEqual(spec['seed'], 7)
        self.assertEqual({case['overrides']['Risk_Settings']['B30'] for case in spec['cases'].values()}, {7})

    def test_batch_check_reads_the_release_workbook(self) -> None:
        """The check after each Excel save reads only sheets the release has (a run of its Texas Single example)."""
        with TemporaryDirectory() as temporary:
            # Excel saves each Mac case as an .xlsm, which the runner's identity check reads.
            release = Path(temporary) / 'release-run.xlsm'
            package_engine_candidate(fresh_risk_run(), release)
            source = Path(temporary) / 'input.xlsm'
            write_values(release, source, {'Risk_Data': {'Z7': 1.0}})
            self.assertEqual(len(verify_batch(source, release, 'TX', 'Single', 1, 2026)), 3)

    def test_requires_all_twelve_and_literal_slots(self) -> None:
        """Reject a missing profile or a Boolean masquerading as a scenario."""
        spec = specification()
        validate_spec(spec)
        archived = {key: value for key, value in spec.items() if key != 'fixture_mode'}
        with self.assertRaisesRegex(ValueError, 'fixture mode'):
            validate_spec(archived)
        spec['cases']['ks-single']['slot'] = True
        with self.assertRaisesRegex(ValueError, 'ks-single'):
            validate_spec(spec)
        del spec['cases']['or-joint']
        with self.assertRaisesRegex(ValueError, '12'):
            validate_spec(spec)

    def test_case_copy_ignores_zip_container_but_detects_formula_part_changes(self) -> None:
        """Accept a container rewrite only when every original package member matches."""
        with TemporaryDirectory() as directory:
            original = Path(directory) / 'original.xlsm'
            rerun = Path(directory) / 'rerun.xlsm'
            changed = Path(directory) / 'changed.xlsm'
            for path, calculation in ((original, 'same'), (rerun, 'same'), (changed, 'changed')):
                with ZipFile(path, 'x') as package:
                    package.writestr('xl/vbaProject.bin', 'macros')
                    package.writestr('xl/worksheets/sheet1.xml', calculation)
            self.assertTrue(equal_package(original, rerun))
            self.assertFalse(equal_package(original, changed))

    def test_reopen_records_a_current_capture_for_the_same_slot(self) -> None:
        """Reject stale or shortened reports and physical reopen differences."""
        fields = ['1', 'MO', 'Joint', '1000', '2026', 'current',
                  'complete', '2033', '10', '50', '90']
        line = '\n'.join(fields) + '\n'
        observations(line, line, 'mo-joint', 1, 2026, (10, 50, 90))
        with self.assertRaisesRegex(ValueError, 'reopen'):
            observations(line, line.replace('complete', 'stale'), 'mo-joint', 1, 2026, (10, 50, 90))
        with self.assertRaisesRegex(ValueError, 'requested'):
            observations(line, line, 'mo-single', 1, 2026, (10, 50, 90))

    def test_reopen_requires_unchanged_inputs_and_calculations(self) -> None:
        """Permit native serialization and status changes while refusing edits outside the overrides."""
        draft = DraftWorkbook()
        draft.remove(draft.active)
        for name in (*EDITOR_SHEETS, 'Risk_Trials', 'Projection'):
            draft.create_sheet(name)
        draft['Plan Inputs']['D25'] = 50
        draft['Projection']['B7'] = "='Tax_Tables'!B7+1e-8+0.028000000000000001+0.074999999999999997"
        with TemporaryDirectory() as directory:
            staged, reopened = (Path(directory) / f'{name}.xlsx' for name in ('staged', 'reopened'))
            draft.save(staged)
            draft['Projection']['B7'] = '=Tax_Tables!B7+0.00000001+0.028+0.0749999999999999'
            draft['Risk_Settings']['A44'] = 'Updated market paths'
            draft.save(reopened)
            verify_workbook_contents(staged, reopened)
            draft['Plan Inputs']['D25'] = 51
            draft.save(reopened)
            with self.assertRaisesRegex(ValueError, 'Plan Inputs!D25'):
                verify_workbook_contents(staged, reopened)
            draft['Plan Inputs']['D25'] = 50
            draft['Projection']['B7'] = '=Tax_Tables!B7-0.00000001+0.028+0.0749999999999999'
            draft.save(reopened)
            with self.assertRaisesRegex(ValueError, 'Projection!B7'):
                verify_workbook_contents(staged, reopened)

    def test_shared_formula_group_and_cached_values(self) -> None:
        """A Mac save may group equivalent formulas and write their results."""
        with TemporaryDirectory() as directory:
            path = Path(directory) / 'shared.xlsx'
            sheet = f'<worksheet xmlns="{MAIN}"><sheetData><row r="1">' + (
                '<c r="A1"><f t="shared" si="2" ref="A1:B1">A2+1</f><v>8</v></c>'
                '<c r="B1"><f t="shared" si="2"/><v>9</v></c></row></sheetData></worksheet>'
            )
            with ZipFile(path, 'x') as archive:
                archive.writestr('sheet.xml', sheet)
            with ZipFile(path) as archive:
                self.assertEqual(worksheet_formulas(archive, 'sheet.xml'),
                                 {'A1': ('normal', None, 'A2+1'), 'B1': ('normal', None, 'B2+1')})

    def test_six_state_tax_scope_is_shared_by_the_print_and_pdf(self) -> None:
        """Use the qualified jurisdiction and filing status in both footer paths."""
        for scope in ('Joint filers · US federal and Kansas taxes', 'Single filer · US federal taxes · Texas resident'):
            self.assertEqual(report_tax_scope(scope, florida_candidate=False, state_filing_candidate=False), scope)
        self.assertEqual(report_tax_scope(None, florida_candidate=False, state_filing_candidate=False),
                         'US federal and California taxes')

    def test_financial_comparison_must_cover_the_complete_batch(self) -> None:
        """Require all trial positions, all ranked history positions, metadata and three rank IDs."""
        full = REPORT
        self.assertEqual(independent_result(full)['compared_fields'], 595823)
        for incomplete in (full.replace('595823', '595820'), full.replace('595823', '595824'),
                           full.replace('2033', '2032'), full.replace(':3,', ':2,'), full.replace(':43,', ':42,'),
                           full.replace('"' + 'b' * 64, '"' + 'b' * 63), 'Passed'):
            with self.assertRaisesRegex(ValueError, 'Independent'):
                independent_result(incomplete)

    def test_report_gate_refuses_a_bundle_without_native_receipts(self) -> None:
        """An exact candidate and all staged fixtures still require native evidence."""
        with TemporaryDirectory() as directory:
            bundle = Path(directory)
            candidate = bundle / 'candidate.xlsm'
            candidate.write_bytes(b'staged source')
            spec = specification()
            spec['candidate_sha256'] = digest(candidate)
            write_json(bundle / 'spec.json', spec)
            with (patch('six_state_release_matrix.verify_shared_editor') as editor,
                  patch('six_state_release_matrix.verify_shared_households') as households,
                  self.assertRaisesRegex(ValueError, 'Missing audited case ca-single')):
                checked_matrix(bundle)
            editor.assert_called_once()
            households.assert_called_once()

    def test_comparison_failure_keeps_diagnostic_and_allows_retry(self) -> None:
        """A failed independent command cannot install the successful audit transcript."""
        with TemporaryDirectory() as folder:
            directory = Path(folder)
            log = directory / 'financial-audit.txt'
            failure = [executable, '-c', 'import sys; print("Difference"); sys.exit(1)']
            with self.assertRaisesRegex(ValueError, 'comparison failed'):
                run_comparison(directory, directory, failure, log)
            self.assertFalse(log.exists())
            self.assertEqual(len(tuple(directory.glob('financial-attempt-*.txt'))), 1)
            recipe = [executable, '-c', f'print({REPORT!r})']
            self.assertEqual(run_comparison(directory, directory, recipe, log)['compared_fields'], 595823)
            self.assertEqual(log.read_text().strip(), REPORT)
