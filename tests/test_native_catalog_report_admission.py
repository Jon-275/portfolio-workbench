"""Keep the Texas report proof separate from all existing release formats."""

from collections import Counter
from contextlib import ExitStack
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import patch
from zipfile import ZipFile

import input_order
import prepare_report_print as report
from native_excel_acceptance import Compared
from prepare_report_print import TEXAS_REPORT_TAX_SCOPE, verify_catalog_report, verify_report_source
from filing_profile import PROFILE_ROW
from state_policy import TEXAS_POLICY


class CatalogReportAdmissionTests(unittest.TestCase):
    def catalog_report(self, *, runners: tuple[str, str] = ('texas', 'texas'),
                       pairs: int = 1000, seed: int = 2026, ordered: bool = False, engine: bool = False,
                       run_part: str = 'xl/workbook.xml', audit: int = 0, release: str | None = 'release.xlsm') -> str:
        """Isolate file I/O while exercising the real report and batch admission."""
        inputs = {address: SimpleNamespace(value=value, formula=None)
                  for address, value in {'B4': 1, 'B136': 'TX', 'B137': 'Single',
                                         'D136': 'TX', 'D137': 'Single'}.items()}
        inputs.update({f'{column}{row}': SimpleNamespace(value=None, formula=None)
                       for column in 'DEF' for row in range(138, 142)})
        sheets = {'Inputs': inputs}
        if ordered:
            entries = {address: cell for address, cell in inputs.items() if address in input_order.ENTRIES}
            sheets[input_order.SHEET] = input_order.fixture_entries(entries)
            for address, cell in entries.items():
                inputs[address] = SimpleNamespace(value=cell.value, formula=input_order.relay(address)[1:])
            inputs[input_order.MARKER] = SimpleNamespace(value=input_order.NATIVE_VERSION, formula=None)
        scenario = SimpleNamespace(state_policy=TEXAS_POLICY, selected=1, inputs={PROFILE_ROW: 'Single'})
        batch = SimpleNamespace(count=pairs, seed=seed)
        with TemporaryDirectory() as directory, ExitStack() as mocks:
            source, desktop = (Path(directory) / name for name in ('reference.xlsm', 'desktop.xlsm'))
            source.touch()
            desktop.touch()
            book = mocks.enter_context(patch('prepare_report_print.Workbook'))
            opened = book.return_value.__enter__.return_value
            opened.parts = sheets
            opened.__getitem__.side_effect = sheets.__getitem__
            mocks.enter_context(patch('desktop_evidence.vba_identity', side_effect=runners))
            mocks.enter_context(patch('prepare_report_print.engine_parts', return_value=['Engine_State'] * engine))
            if engine:
                with ZipFile(desktop, 'w') as run:
                    run.writestr(run_part, 'fictional')
                mocks.enter_context(patch('prepare_report_print.without_excel_metadata', side_effect=lambda _, copy: copy))
                mocks.enter_context(patch('prepare_report_print.audit_engine_candidate', return_value=audit))
                self.contents = mocks.enter_context(patch('six_state_release_matrix.verify_workbook_contents'))
                self.modules = mocks.enter_context(patch('prepare_report_print.verify_engine_candidate'))
            for dependency in ('check_workbook_commit.check_native_package', 'model_acceptance.check_release_package',
                               'workbook_privacy.audit_package', 'workbook_privacy.audit_fixture'):
                mocks.enter_context(patch(dependency))
            batches = mocks.enter_context(patch('multi_state_native_acceptance._completed_batch', return_value=batch))
            for dependency, result in (
                ('load_state_runtime_scenario', scenario),
                ('reconcile', {'years': 1, 'values_compared': 1}),
                ('compared_fields', Compared(1, Counter(trial=1))),
            ):
                mocks.enter_context(patch(f'multi_state_native_acceptance.{dependency}', return_value=result))
            model = mocks.enter_context(patch('multi_state_native_acceptance.NativeAnnualModel'))
            model.return_value.baseline_returns = ()
            scope = verify_catalog_report(source, desktop, Path(release) if engine and release else None)
            self.reconciled = [call.args[0].name for call in batches.call_args_list]
            return scope

    def test_catalog_report_admits_the_matched_texas_proof(self) -> None:
        """Accept the matched runner, release-size batch and fixture seed."""
        self.assertEqual(self.catalog_report(), TEXAS_REPORT_TAX_SCOPE)

    def test_catalog_report_reads_the_actual_ordered_inputs(self) -> None:
        """Accept cached control formulas only when the editor holds the known literals."""
        self.assertEqual(self.catalog_report(ordered=True), TEXAS_REPORT_TAX_SCOPE)

    def test_an_engine_report_is_the_mac_save_held_to_the_independent_run(self) -> None:
        """The printed file has the Excel modules. The run without macros is the reference."""
        self.assertEqual(self.catalog_report(engine=True, runners=('unused', 'unread')), TEXAS_REPORT_TAX_SCOPE)
        self.assertEqual(self.reconciled, ['desktop.xlsm', 'reference.xlsm'])
        self.assertEqual(self.modules.call_args.kwargs, {'excel_saved': True})
        self.assertEqual([path.name for path in self.contents.call_args.args], ['release.xlsm', 'reference.xlsm'])

    def test_an_engine_report_refuses_a_second_save_a_failed_audit_and_a_short_batch(self) -> None:
        """Another Excel save proves nothing, and the save itself must be the audited release."""
        with self.assertRaisesRegex(ValueError, 'not another Excel save'):
            self.catalog_report(engine=True, run_part='xl/vbaProject.bin')
        with self.assertRaisesRegex(ValueError, 'failed its audit'):
            self.catalog_report(engine=True, audit=1)
        with self.assertRaisesRegex(ValueError, 'Name the release workbook'):
            self.catalog_report(engine=True, release=None)
        with self.assertRaisesRegex(AssertionError, 'different pair count'):
            self.catalog_report(engine=True, pairs=100)

    def test_the_print_copy_drops_what_excel_adds_about_its_user(self) -> None:
        """The account name, the folder and the calculation history go. Everything else stays."""
        main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
        parts = {
            'xl/workbook.xml': f'<workbook xmlns="{main}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility'
                               '/2006" xmlns:x="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"><mc:Alternate'
                               'Content><mc:Choice Requires="x"><x:absPath url="/Users/someone/plans/"/></mc:Choice>'
                               '</mc:AlternateContent><sheets/></workbook>',
            'docProps/app.xml': '<Properties/>', 'docProps/core.xml': '<core><by>someone@example.com</by></core>',
            '[Content_Types].xml': '<Types/>', '_rels/.rels': '<Relationships/>', 'xl/calcChain.xml': '<calcChain/>',
            'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Target="calcChain.xml"/></Relationships>',
            'xl/worksheets/sheet1.xml': '<worksheet/>'}
        with TemporaryDirectory() as folder:
            source = Path(folder) / 'save.xlsm'
            with ZipFile(source, 'w') as saved:
                for name, text in parts.items():
                    saved.writestr(name, text)
            with ZipFile(report.without_excel_metadata(source, Path(folder) / 'copy.xlsm')) as copy:
                found = {name: copy.read(name).decode() for name in copy.namelist()}
        self.assertEqual(found.keys(), parts.keys() - {'xl/calcChain.xml'})
        self.assertEqual(found['xl/worksheets/sheet1.xml'], '<worksheet/>')
        self.assertIn('<sheets/>', found['xl/workbook.xml'])
        for text in ('/Users/', '@', 'calcChain'):
            self.assertNotIn(text, ''.join(found.values()))

    def test_catalog_report_rejects_mismatched_runner(self) -> None:
        """A report requires the same VBA source and libraries as the desktop capture."""
        with self.assertRaisesRegex(ValueError, 'same Texas runner'):
            self.catalog_report(runners=('references', 'different'))

    def test_catalog_report_rejects_a_short_batch(self) -> None:
        """Treat a reconciled small batch as insufficient for the report."""
        with self.assertRaisesRegex(AssertionError, 'different pair count'):
            self.catalog_report(pairs=100)

    def test_catalog_report_rejects_a_different_seed(self) -> None:
        """Require the fictional market seed even when both captures agree."""
        with self.assertRaisesRegex(ValueError, 'matched fictional Texas market seed'):
            self.catalog_report(seed=2025)

    def test_catalog_proof_uses_the_supplied_desktop_capture(self) -> None:
        """Use the dedicated report preflight for the matched Texas proof."""
        workbook = Path('candidate.xlsm')
        desktop = Path('desktop.xlsm')
        with patch('prepare_report_print.verify_catalog_report', return_value='Texas scope') as verify:
            self.assertEqual(verify_report_source(workbook, state_catalog_desktop=desktop), 'Texas scope')
        verify.assert_called_once_with(workbook, desktop, None)

    def test_catalog_proof_cannot_use_an_earlier_report_mode(self) -> None:
        """Reject mixed release selectors before opening workbook files."""
        for other in ({'california_candidate': True}, {'florida_candidate': True},
                      {'state_filing_candidate': True}, {'single_reference': Path('reference.json')}):
            with self.subTest(other=other), self.assertRaisesRegex(ValueError, 'one report candidate'):
                verify_report_source(Path('candidate.xlsm'), state_catalog_desktop=Path('desktop.xlsm'), **other)
