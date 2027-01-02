"""Exercise selector isolation, stale view refusal and view-only atomic recovery."""
from __future__ import annotations

from dataclasses import replace
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import engine_candidate_workbook
import engine_fixture as fixture
import engine_market_export as export
import engine_parity as parity
import engine_year_opening as opening
import market_transaction as market
import view_transaction as view


class LiveViewTransaction(unittest.TestCase):
    def test_preflight_refuses_coupled_manual_and_missing_marker(self) -> None:
        """Calc couples sheet flags to document mode. Only native Excel can prove initially manual success."""
        if not parity.calc_required():
            self.skipTest('Full workbook lane requires ENGINE_PARITY_REQUIRE_CALC=1')
        import calc_binary
        import engine_state_calc as calc

        book = engine_candidate_workbook.candidate()
        with TemporaryDirectory() as tmp:
            root = Path(tmp).resolve()
            profile, run = root / 'profile', root / 'run'
            self.assertEqual(parity.create_profile(profile).status, 'done')
            source = calc.DRIVER.read_text(encoding='ascii')
            marker = '        Case "run"'
            self.assertEqual(source.count(marker), 1)
            driver = root / 'mode.bas'
            driver.write_text(source.replace(marker, """        Case "automatic"
            mDocument.enableAutomaticCalculation(CBool(CLng(words(1))))
        Case "missing"
            Dim displaySheet As Object
            Dim markerCell As Object
            displaySheet = mDocument.Sheets.getByName("Path_Ledger")
            markerCell = displaySheet.getCellRangeByName("H3").getCellByPosition(0, 0)
            If markerCell.getType() <> 3 Then Err.Raise 20820, "Marker", "Expected a formula before the edit."
            If Not displaySheet.isProtected() Then Err.Raise 20820, "Marker", "Display not protected."
            displaySheet.unprotect("")
            markerCell.setString("")
            displaySheet.protect("")
            mDocument.calculateAll()
            If markerCell.getType() <> 0 Then Err.Raise 20820, "Marker", "Could not remove the status formula."
            If Not displaySheet.isProtected() Then Err.Raise 20820, "Marker", "Protection lost."
        Case "mode"
            LogLine textLine & " " & CStr(mDocument.isAutomaticCalculationEnabled())
""" + marker), encoding='ascii')
            with patch.object(calc, 'DRIVER', driver):
                calc_binary.install(profile)
            capture = 'reports Engine_State 14 14 2 7 '
            commands = [capture + 'initial.txt', 'automatic 0', 'mode before', 'call CalculatePlan', 'mode refused',
                        capture + 'manual.txt', 'automatic 1', 'call CalculatePlan', 'mode recovered',
                        capture + 'current.txt', 'missing status', 'call CalculatePlan', 'mode missing',
                        capture + 'missing.txt']
            result = calc.run_commands(profile, book, run, commands, limit=420)
            self.assertEqual(result.outcome.status, 'done', result)
            self.assertEqual([line for line in result.results if line.startswith('mode ')],
                             ['mode before False', 'mode refused False', 'mode recovered True', 'mode missing True'])
            manual, recovered, missing = [line.split(' -> ')[1] for line in result.results if line.startswith('call ')]
            self.assertTrue(manual.startswith('failed|') and 'Calculation is disabled on Inputs.' in manual, result)
            self.assertTrue(recovered.startswith('done|'), result)
            self.assertTrue(missing.startswith('failed|') and 'Missing path status formula.' in missing, result)
            self.assertEqual((run / 'manual.txt').read_bytes(), (run / 'initial.txt').read_bytes())
            self.assertNotEqual((run / 'current.txt').read_bytes(), (run / 'initial.txt').read_bytes())
            self.assertEqual((run / 'missing.txt').read_bytes(), (run / 'current.txt').read_bytes())

    def test_selected_ledger_and_recovery(self) -> None:
        if not parity.calc_required():
            self.skipTest('Full workbook lane requires ENGINE_PARITY_REQUIRE_CALC=1')
        book = engine_candidate_workbook.candidate()
        if target := os.environ.get('VIEW_TRANSACTION_DIR'):
            root = Path(target).resolve()
            root.mkdir(parents=True, exist_ok=False)
            print(view.run(book, root))
        else:
            with TemporaryDirectory() as tmp:
                print(view.run(book, Path(tmp).resolve()))


class ViewControls(unittest.TestCase):
    def test_commands_and_exact_outcomes(self) -> None:
        commands = view.commands()
        for command in ('call CalculatePlan', 'run 203 1', 'run 201 0', 'run 204 1', 'run 202 1', 'run 205 0',
                        'run 209 0', 'run 205 3', 'run 205 1', 'run 205 2', 'run 206 1', 'run 207 1', 'run 208 2'):
            self.assertEqual(commands.count(command), 1)
        self.assertEqual(commands.count('call CalculateMarket'), 2)
        self.assertEqual(commands.count('call ViewPath'), 2)
        lines = [f'{step.action} -> {step.outcome}|' + ' '.join(step.required)
                 for step in view.STEPS if step.outcome]
        view.outcomes(lines)
        for old, new in [('the context was written.', 'the write stopped after 1 sheets.'),
                         ('prior display was restored.', 'nothing was put back.'),
                         ('Its key is blank.', 'No key.'), ('Selected trial changed', 'Generic error'),
                         ('done|', 'done|Could not refresh the workbook.'), ('cancelled|', 'failed|')]:
            with self.subTest(change=old), self.assertRaises(ValueError):
                view.outcomes([line.replace(old, new) for line in lines])
        with self.assertRaises(ValueError):
            view.outcomes(lines[:-1])

    def test_saved_copy_comparison_rejects_changes_outside_the_view(self) -> None:
        samples = {tag: {('Risk_Data', 'Z8'): ('batch', None), ('Risk_Trials', 'G8'): (10., None),
                         (view.SHEET, 'H3'): ('stale', 'formula')} for tag in view.SAVES}
        with patch.object(view.saved, 'read_protection', return_value={view.SHEET: {'sheet': '1'}}), patch.object(
                view.saved, 'read_cells', side_effect=lambda path: samples[path.stem]):
            self.assertEqual(view.verify_saved(Path('unused')), 15)
            for tag, key, value in [('fixed', ('Risk_Trials', 'G8'), (11., None)),
                                    ('rollback', (view.SHEET, 'D7'), (0., None)),
                                    ('lost', ('Risk_Data', 'Z8'), ('other', None)),
                                    ('stress', (view.SHEET, 'H3'), ('current', 'changed')),
                                    ('final', (view.SHEET, 'A8'), (0., None))]:
                with self.subTest(tag=tag), self.assertRaises(ValueError), patch.dict(samples[tag], {key: value}):
                    view.verify_saved(Path('unused'))

    def test_replay_and_failure_oracle_with_fictional_inputs(self) -> None:
        household = fixture.changed_plan(opening.opening_households()['tx-joint'], 'tx-joint',
                                         {8: 124, 9: 123, 10: 124, 53: 125, 54: 125, 122: 0, 138: 'MFJ', 140: 2025})
        inputs = export.run_inputs(household, pairs=1, seed=137, vary=False)
        context = {137: 'native-risk-v6|Original|', 138: 'native-risk-v6|Changed|'}
        stamps = {137: 46123.5, 138: 46123.625}
        observed = {('Engine_State', c + '13'): c + '|' for c in 'BCDEFGHI'}
        expected = view.simulate(inputs, market.base_cells(inputs, observed), context, stamps)
        self.assertEqual(len(expected), len(view.STEPS))
        protection = 'protected 1101'
        receipts = {tag: (protection, cells) for tag, cells in expected.items()}
        view.verify(inputs, receipts, 46123., 46124.)
        self.assertNotEqual(expected['fixed'][view.SHEET, 'D7'], expected['lost'][view.SHEET, 'D7'])
        self.assertEqual(expected['selected'][view.SHEET, 'H3'], 'current')
        self.assertEqual(expected['selected'][view.SHEET, 'E3'], 1.)
        self.assertEqual(expected['rollback'][view.SHEET, 'E3'], 1.)
        self.assertEqual(expected['rollback'][view.SHEET, 'B3'], 2001.)
        self.assertNotIn((view.SHEET, 'K3'), expected['lost'])
        self.assertEqual(expected['rebatch'][view.SHEET, 'H3'], 'stale')
        self.assertEqual(expected['final'][view.SHEET, 'E3'], 1001.)
        changed = replace(inputs, risk=replace(inputs.risk, seed=138))
        output = market.reference(changed, 138, context[138], stamps[138])
        for view_cell, trial_cell in [('C7', 'FD9'), ('D7', 'AI9'), ('E7', 'FE9')]:
            self.assertEqual(expected['final'][view.SHEET, view_cell], output['Risk_Trials', trial_cell])
        for tag, key, value in [
            ('rollback', (view.SHEET, 'K3'), 2001.), ('lost', (view.SHEET, 'H3'), 'current'),
            ('abandon', (view.SHEET, 'L3'), context[137]), ('rollback', ('Risk_Data', 'Z8'), context[138]),
            ('lost', ('Projection', 'B5'), -1.), ('rebatch', (view.SHEET, 'H3'), 'current'),
            ('fixed', (view.SHEET, 'A131'), 0.), ('fixed', (view.SHEET, 'H7'), -0.),
            ('badcode', (view.SHEET, 'B3'), '2'), ('rebatch', (view.SHEET, 'N3'), 138.),
            ('final', (view.SHEET, 'D7'), '0'), ('final', ('Risk_Data', 'Z10'), 2.),
        ]:
            with self.subTest(tag=tag, cell=key), self.assertRaises(ValueError):
                view.verify(inputs, receipts | {tag: (protection, expected[tag] | {key: value})}, 46123., 46124.)
        with self.assertRaises(ValueError):
            view.verify(inputs, receipts | {'rollback': ('protected 0101', expected['rollback'])}, 46123., 46124.)
        with self.assertRaises(ValueError):
            view.verify(inputs, receipts, 46123., 46123.55)
