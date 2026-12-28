"""Base transaction invariants shared by normal, review and interrupted runs."""

from pathlib import Path
import re
import unittest

import engine_candidate
import engine_context

ENGINE = Path(__file__).resolve().parents[1] / 'tools/vba/engine'


class BaseTransaction(unittest.TestCase):
    def setUp(self) -> None:
        self.runner = (ENGINE / 'EngineRunner.bas').read_text(encoding='ascii')
        self.writer = (ENGINE / 'EngineWriter.bas').read_text(encoding='ascii')

    def ordered(self, source: str, *steps: str) -> None:
        for step in steps:
            self.assertIn(step, source, step)
            source = source.split(step, 1)[1]

    def test_product_never_uses_the_fixture_market_or_synthetic_ledger(self) -> None:
        self.ordered(self.runner, 'Private Sub RunEngine(', 'EngineSheetRead_IsFixture()', 'If product Then',
                     'If mRequest <> ENGINE_RUN_BASE Then Refuse', 'DoEvents', 'CheckCancelled',
                     'EngineSheetRead_PrepareBase()', 'EngineWriter_Open mRequest, product',
                     'EngineKernel_Project(years, False, rates)', 'EngineWriter_BaseBlocks(ledgers)',
                     'EngineSheetRead_Matches(EngineSheetRead_LiveContext(), context)',
                     'EngineWriter_Commit(', 'ENGINE_OUTCOME_REVIEW')
        self.ordered(self.writer, 'Public Sub EngineWriter_Open', 'mLast = ENGINE_BASE_LAST',
                     'If Not mProduct Then mLast = ENGINE_FIXTURE_LAST')

    def test_no_global_calculation_or_mode_change_in_a_shared_session(self) -> None:
        """All outcome paths must recheck the current workbook set, including after a yield."""
        reader = (ENGINE / 'EngineSheetRead.bas').read_text(encoding='ascii')
        self.assertNotIn('Application.Calculate', self.runner + self.writer)
        self.assertEqual(reader.count('Application.Calculate'), 1)
        self.ordered(reader, 'Public Function EngineSheetRead_Alone()', 'For Each memberBook In Workbooks',
                     'memberBook.FullName', 'ThisWorkbook.FullName', 'Exit Function', 'seenBooks = 1')
        self.ordered(reader, 'Public Sub EngineSheetRead_Refresh(', 'If EngineSheetRead_Alone() Then',
                     'RefreshSheet "Inputs", False', 'RefreshSheet "Asset_Allocation", False',
                     'RefreshSheet "Tax_Tables", False', 'RefreshReports False',
                     'RefreshSheet "Engine_State", False', 'Application.Calculate', 'Exit Sub', 'End If',
                     'If Not product Then',
                     'RefreshSheet "Engine_Inputs"', 'RefreshSheet "Engine_State"', 'Exit Sub',
                     'RefreshSheet "Inputs"', 'RefreshSheet "Asset_Allocation"', 'RefreshSheet "Tax_Tables"',
                     'RefreshSheet "Inputs"', 'RefreshSheet "Engine_State"', 'RefreshReports')
        self.assertNotIn('ActiveWorkbook', reader)
        self.ordered(reader, 'Private Sub RefreshSheet(', 'ThisWorkbook.Worksheets(', '.EnableCalculation',
                     'Refuse', '.Calculate')
        self.assertEqual(self.runner.count('Application.Calculation = xlCalculationManual'), 1)
        self.ordered(self.runner, 'Private Sub HoldCalculation()', 'If EngineSheetRead_Alone()',
                     'mModeChanged = True', 'Application.Calculation = xlCalculationManual', 'End If')
        self.ordered(self.runner, 'Private Sub RunEngine(', 'DoEvents', 'CheckCancelled', 'HoldCalculation',
                     'EngineSheetRead_Refresh product, False', 'EngineSheetRead_PrepareBase()',
                     'EngineSheetRead_Refresh product, False', 'EngineSheetRead_Matches(',
                     'EngineWriter_Commit(', 'CleanExit:', 'EngineSheetRead_Refresh product, True')
        self.assertIn('If mModeChanged Then Application.Calculation = mCalculation', self.runner)
        self.assertEqual(self.writer.count('EngineSheetRead_Refresh mProduct, True'), 3)

    def test_the_sheets_that_repeat_the_risk_message_are_calculated_after_it(self) -> None:
        """With another workbook open in manual calculation, line A3 of the two stored sheets must not lag behind Risk Results."""
        reader = (ENGINE / 'EngineSheetRead.bas').read_text(encoding='ascii')
        reports = reader.split('Private Sub RefreshReports(', 1)[1].split('End Sub', 1)[0]
        visits = re.findall(r'^    RefreshSheet "([^"]+)", refresh$', reports, re.M)
        message = visits.index('Risk Results')
        self.assertLess(visits.index('Risk_Trials'), message)
        for sheet in ('Risk_Trials', 'Funding_Path_Data'):
            with self.subTest(sheet=sheet):
                self.assertIn(sheet, visits[message + 1:visits.index('Income_Targeting')])
        # The first pass over the sheets still refuses a stored sheet that cannot calculate.
        self.assertIn('RefreshSheet "Funding_Path_Data", False', reports)

    def test_all_metadata_names_match_the_worksheet(self) -> None:
        for row, name in enumerate(engine_context.STORED, 6):
            self.assertEqual(engine_context.CELLS[name], f'B{row}')
            self.assertIn(f'RequireStateCell "{name}", {row}', self.writer)
        self.assertIn('Range("B6:B10")', self.writer)
        self.ordered(self.writer, 'Private Function ReportMetadata(', 'EngineKernel_Posted() + 1',
                     'FUNDING_DETAIL_YEAR', 'FUNDING_DETAIL_REVIEW_RULE',
                     'PROJECTION_PRIMARY_AGE', 'PROJECTION_PRIMARY_AGE')

    def test_a_message_names_the_sheet_and_the_button_as_the_workbook_shows_them(self) -> None:
        """A person looks for the words of the message on the sheet tabs and the buttons."""
        labels = {macro: label for _, label, macro, _ in engine_candidate.ACTIONS}
        messages = [text for source in (self.runner, self.writer) for line in source.splitlines()
                    if not line.lstrip().startswith("'") for text in re.findall(r'"([^"]*)"', line) if ' ' in text]
        self.assertEqual([text for text in messages if 'Funding Detail' in text], [])
        self.assertEqual([text for text in messages for macro in labels if re.search(rf'\b{macro}\b', text)], [])
        self.assertEqual(sum('See Funding_Detail for the first affected year.' in text for text in messages), 1)
        self.assertEqual(sum(f"Run {labels['ViewPath']} again." in text for text in messages), 2)

    def test_commit_and_recovery_read_back_state(self) -> None:
        self.ordered(self.writer, 'Public Function EngineWriter_Commit(', 'ClearContext',
                     'LedgerArea(k).ClearContents', 'LedgerArea(k).Value2 = ledgers(k)',
                     'StateArea().Value2 = metadata', 'RequireBlock StateArea(), metadata',
                     'ContextArea().Value2 = context', 'EngineSheetRead_Refresh mProduct, True',
                     'EngineSheetRead_Matches(EngineSheetRead_LiveContext(), context)',
                     'EngineSheetRead_Status(mRunKind) <> expected', 'RestorePrior(faultStage)')
        self.ordered(self.writer, 'Private Function RestorePrior(', 'StateArea().Value2 = mPriorState',
                     'ContextArea().Value2 = mPriorContext', 'RequireBlock StateArea(), mPriorState',
                     'EngineSheetRead_Matches(ContextArea().Value2, mPriorContext)')

    def test_names_are_bound_once_and_checked_at_publication(self) -> None:
        self.ordered(self.writer, 'Public Sub EngineWriter_Open(', 'Set mAreas(k) =',
                     'held = ReportSnapshot(LedgerArea(k))', 'Set mStored =', 'mPriorContext = ContextArea().Value2')
        self.ordered(self.writer, 'Private Function LedgerArea(', 'Set LedgerArea = mAreas(ledgerIndex)',
                     'Private Function ContextArea()', 'Set ContextArea = mStored')
        self.ordered(self.writer, 'Public Function EngineWriter_Commit(', 'RequireDestinations',
                     'ContextArea().Value2 = context', 'EngineSheetRead_Refresh mProduct, True', 'RequireDestinations')
        self.ordered(self.writer, 'Private Function RestorePrior(', 'ClearContext', 'LedgerArea(k).ClearContents',
                     'RequireDestinations', 'ContextArea().Value2 = mPriorContext')
        self.ordered(self.writer, 'Public Function EngineWriter_Commit(', 'written + 2 = faultCount',
                     'If faultStage = ENGINE_FAULT_ABANDON Then ClearContext', 'Refuse "Injected fault:')

    def test_rejects_moving_context_and_checks_failed_restore_status(self) -> None:
        self.ordered(self.writer, 'Private Function NamedContext()', 'If mProduct Then RequireDirectContext',
                     'Set NamedContext = EngineSheetRead_Area("Engine_BaseContext")')
        self.ordered(self.writer, 'Private Sub RequireDirectContext(', '.RefersTo', 'vbBinaryCompare', 'Refuse')
        self.ordered(self.writer, 'Cleared:', 'ClearContext', 'EngineSheetRead_Refresh mProduct, True',
                     'EngineSheetRead_Status(mRunKind)', 'RestorePrior = PRIOR_LEFT')

    def test_every_normalized_zero_is_named(self) -> None:
        self.ordered(self.writer, 'Private Function ReportNumber(', 'zeros = zeros + 1',
                     'zeroPlaces = zeroPlaces & place', 'ReportNumber = 0#')
        self.assertIn('ZeroNotice(zeros, zeroPlaces)', self.writer)
        self.assertNotIn('firstZero', self.writer)

    def test_ci_runs_the_transaction_contract(self) -> None:
        workflow = (ENGINE.parents[2] / '.github/workflows/workbook-checks.yml').read_text()
        self.assertIn("\n          python -m unittest discover -s tests -p 'test_base_transaction.py' -k BaseTransaction\n", workflow)

    def test_no_private_helper_shadows_a_public_call_in_the_packaged_project(self) -> None:
        import re

        names = {'public': set(), 'private': set()}
        for module in ENGINE.glob('*.bas'):
            text = module.read_text(encoding='ascii').lower()
            for scope, name in re.findall(r'^(public|private) (?:sub|function) (\w+)\(', text, re.M):
                names[scope].add(name)
        self.assertIn('lookup', names['public'])
        self.assertFalse(names['public'] & names['private'], names['public'] & names['private'])

    def test_fixture_and_nightly_adapt_only_byte_copy(self) -> None:
        """Preserve the fixture's Value2 measurement of the known host rounding."""
        from unittest.mock import patch
        import engine_state_calc as calc
        with patch.object(calc.parity, 'install_profile') as install:
            calc.install(Path('mock-profile'))
            driver = install.call_args.args[1]['EngineStateDriver']
        self.assertIn('stream.writeDouble(value)', driver)
        self.assertNotIn('WriteRectangle', driver)
        self.assertNotIn('ReportSnapshot', driver)

    def test_only_the_declared_host_operations_change_on_the_disposable_calc_copy(self) -> None:
        import calc_binary

        self.assertEqual(self.writer.count('LSet '), 1)
        self.assertEqual(self.writer.count(calc_binary.NATIVE), 1)
        self.assertNotIn('CreateUnoService', self.writer)
        self.assertEqual(self.writer.count(calc_binary.VALUE2), 1)
        adapted = calc_binary.translated(self.writer)
        native = adapted.replace(calc_binary.UNO, calc_binary.VALUE2).replace(calc_binary.CALC, calc_binary.NATIVE)
        self.assertTrue(native.endswith('\n' + calc_binary.BULK))
        native = native.removesuffix('\n' + calc_binary.BULK)
        for before, after in calc_binary.WRITES:
            self.assertEqual(native.count(after), 1)
            native = native.replace(after, before)
            with self.assertRaises(ValueError):
                calc_binary.translated(self.writer.replace(before, ''))
        self.assertEqual(native, self.writer)
        with self.assertRaises(ValueError):
            calc_binary.translated(self.writer + calc_binary.VALUE2)
        for mutant in (self.writer.replace('LSet words', 'LSet other'), self.writer + calc_binary.NATIVE,
                       self.writer + '\n    LSet extra = value'):
            with self.assertRaises(ValueError):
                calc_binary.translated(mutant)


class LiveTransaction(unittest.TestCase):
    """Inspect every actual output through Calc before a save can change its precision."""

    def test_product_cells(self) -> None:
        from hashlib import sha256
        from tempfile import TemporaryDirectory
        import calc_binary
        import candidate_layout
        import engine_candidate_workbook
        from engine_fixture import decode_cell, encode_cell
        import engine_parity as parity
        import engine_state_calc as calc
        from risk_engine.annual import AnnualModel
        from risk_engine.facts import plan_facts
        from risk_engine.ledger_view import written_view
        from risk_engine.plan_inputs import load_plan_inputs

        if not parity.calc_required():
            self.skipTest('Full workbook lane requires ENGINE_PARITY_REQUIRE_CALC=1')
        book = engine_candidate_workbook.candidate()
        before = sha256(book.read_bytes()).digest()
        inputs = load_plan_inputs(book)
        model = AnnualModel.from_facts(inputs, plan_facts(inputs))
        view = written_view(model, model.run(model.baseline_returns, audit=True).years)
        headers = candidate_layout.headers()
        with TemporaryDirectory() as folder:
            root = Path(folder).resolve()
            profile, run = root / 'profile', root / 'captured'
            self.assertEqual(parity.create_profile(profile).status, 'done')
            calc_binary.install(profile)
            commands = ['run 0 0', 'reports Engine_State 6 10 2 2 shape.txt']
            commands.extend(f'reports {sheet} 5 130 1 {len(columns)} {sheet}.txt' for sheet, columns in headers.items())
            result = calc.run_commands(profile, book, run, commands, limit=360)
            self.assertEqual(result.outcome.status, 'done', result)
            self.assertTrue(result.results[0].startswith('run 0 0 -> done|'), result)
            self.assertEqual(sha256(book.read_bytes()).digest(), before)
            shape = [decode_cell(s) for s in (run / 'shape.txt').read_text().splitlines()]
            self.assertEqual(shape, [None, None, view.rows + 1, view.cells['Projection', 5, 'C'],
                                     view.cells['Projection', 5 + view.rows, 'C']])
            checked = {}
            for sheet, columns in headers.items():
                keys = [(sheet, row, col) for row in range(5, 131) for col, _ in columns]
                lines = (run / f'{sheet}.txt').read_text(encoding='ascii').splitlines()
                checked.update(zip(keys, lines, strict=True))
            self.assertEqual(len(checked), 58968)
            self.assertEqual(checked.keys(), view.cells.keys())
            differences = [(key, token, encode_cell(view.cells[key])) for key, token in checked.items()
                           if token != encode_cell(view.cells[key])]
            self.assertFalse(differences, (len(differences), differences[:8]))
            print(f'Calc byte adapter, {view.rows} annual postings, {len(checked)} report cells checked.')

    def test_shorter_replacement_and_recovery(self) -> None:
        """Exercise failures in the report group, metadata and publication, then commit a shorter plan."""
        from tempfile import TemporaryDirectory
        import calc_binary
        import candidate_layout
        import engine_candidate_workbook
        from engine_fixture import decode_cell, encode
        import engine_parity as parity
        import engine_state_calc as calc
        from engine_state_cases import WRITE, RESTORE, ABANDON, CANCEL
        import input_order
        from openpyxl.utils.cell import coordinate_to_tuple

        if not parity.calc_required():
            self.skipTest('Full workbook lane requires ENGINE_PARITY_REQUIRE_CALC=1')
        book = engine_candidate_workbook.candidate()
        row, col = coordinate_to_tuple(input_order.ENTRIES['D53'])
        commands = ['run 0 0']
        groups = {}
        headers = candidate_layout.headers()

        def snapshot(tag: str) -> None:
            groups[tag] = []
            commands.append(f'status {tag}')
            for sheet, r1, r2, c1, c2, name in [
                    ('Engine_State', 6, 10, 2, 2, 'shape'), ('Engine_State', 14, 14, 2, 7, 'context'),
                    *((s, 5, 130, 1, len(h), s) for s, h in headers.items())]:
                file = f'{tag}-{name}.txt'
                groups[tag].append(file)
                commands.append(f'reports {sheet} {r1} {r2} {c1} {c2} {file}')

        snapshot('original')
        commands.append(f'plan {col} {row} n {encode(93.)}')
        commands.append(f'run {CANCEL} 0')
        snapshot('cancel')
        for stop in (1, 7, 8, 9):
            commands.append(f'run {WRITE} {stop}')
            snapshot(f'fault{stop}')
        commands.append('run 0 0')
        snapshot('short')
        commands.extend((f'run {RESTORE} 3', 'status unrestored', 'reports Engine_State 14 14 2 7 unrestored.txt',
                         'run 0 0', f'run {ABANDON} 9', 'status interrupted', 'reports Engine_State 14 14 2 7 interrupted.txt'))
        with TemporaryDirectory() as folder:
            root = Path(folder).resolve()
            profile, run = root / 'profile', root / 'captured'
            self.assertEqual(parity.create_profile(profile).status, 'done')
            calc_binary.install(profile)
            result = calc.run_commands(profile, book, run, commands, limit=540)
            self.assertEqual(result.outcome.status, 'done', result)
            outcomes = [x.split(' -> ')[1].split('|')[0] for x in result.results if x.startswith('run ')]
            self.assertEqual(outcomes, ['done', 'cancelled', *(['failed'] * 4), 'done', 'failed', 'done', 'failed'], result)
            self.assertEqual(sum('prior results were restored' in x for x in result.results), 4, result)
            for tag in ('cancel', 'fault1', 'fault7', 'fault8', 'fault9'):
                self.assertIn(f'status {tag} stale', result.results)
                for original, recovered in zip(groups['original'], groups[tag], strict=True):
                    self.assertTrue((run / original).read_bytes() == (run / recovered).read_bytes(), recovered)
            for tag in ('original', 'short'):
                self.assertIn(f'status {tag} current', result.results)
            for tag in ('unrestored', 'interrupted'):
                self.assertIn(f'status {tag} none', result.results)
                self.assertEqual((run / (tag + '.txt')).read_text().splitlines(), ['b'] * 6)
            shape = [decode_cell(s) for s in (run / 'short-shape.txt').read_text().splitlines()]
            self.assertEqual(shape, [None, None, 59, 35, 93])
            for sheet, columns in headers.items():
                count = 58 if sheet in candidate_layout.ENGINE_SHEETS else 59
                cells = (run / f'short-{sheet}.txt').read_text().splitlines()
                self.assertNotEqual(cells[(count - 1) * len(columns)], 'b', sheet)
                self.assertEqual(set(cells[count * len(columns):]), {'b'}, sheet)


class CoupledCalculation(unittest.TestCase):
    def test_restore_coupled_mode_before_refresh(self) -> None:
        """Calc reports EnableCalculation=False for every sheet in manual mode. Never force the sheet on."""
        reader = (ENGINE / 'EngineSheetRead.bas').read_text()
        runner = (ENGINE / 'EngineRunner.bas').read_text()
        self.assertIn('EngineSheetRead_StateEnabled = ThisWorkbook.Worksheets("Engine_State").EnableCalculation', reader)
        self.assertNotIn('.EnableCalculation = True', reader)
        body = runner.split('Private Sub HoldCalculation()', 1)[1].split('End Sub', 1)[0]
        self.assertLess(body.index('If Not EngineSheetRead_StateEnabled()'), body.index('Application.Calculation = mCalculation'))
        self.assertLess(body.index('Application.Calculation = mCalculation'), body.index('mModeChanged = False'))
        self.assertIn('If Not .EnableCalculation Then Refuse', reader)
