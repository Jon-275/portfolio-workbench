"""The comparison follows a successful base but owns a separate commit and status."""
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import conversion_transaction as cv
import engine_candidate_workbook
import engine_fixture as fixture
import engine_parity as parity
from test_risk_conversion_grid import household


class ConversionControls(unittest.TestCase):
    def test_full_detail_including_empty_slots(self) -> None:
        model = household('tx-joint')
        full = cv.price(model, (0, 12345.67, 250000))
        self.assertEqual(full['A57'], 12345.67)
        self.assertEqual(full['H58'], 4.)
        self.assertIn('V55', full)
        self.assertIn('R59', full)
        self.assertNotIn('A56', full)
        rows = [fixture.encode_cell(full.get(f'{col}{row}'))
                for row in range(5, 60) for col in 'ABCDEFGHIJKLMNOPQRSTUV']
        self.assertEqual(len(rows), 1210)
        cv.check_detail('ok', full, rows)
        for key, changed in [('A5', -0.), ('A5', '0'), ('A56', 0.), ('A57', 12345.670000000002),
                             ('C57', 'Unexpected'), ('R59', None), ('V59', 0.)]:
            with self.subTest(key=key, changed=changed), self.assertRaises(ValueError):
                cv.check_detail('fault', full | {key: changed}, rows)
        for changed in (rows[:-1], [*rows, 'b']):
            with self.assertRaises(ValueError):
                cv.check_detail('wrong length', full, changed)

    def test_independent_leg_refusals_and_stale_banner(self) -> None:
        model = household('tx-joint')
        invalid = cv.price(model, (0, '100', .49))
        self.assertEqual(invalid['H58'], 2.)
        self.assertNotIn('A57', invalid)
        self.assertEqual(cv.summary(invalid)['C31'], 'Enter a nonnegative amount')
        self.assertNotIn('C24', cv.summary(invalid))
        self.assertIn('B24', cv.summary(invalid))
        self.assertEqual(cv.summary(invalid)['B38'] + cv.summary(invalid)['B39'], 2.)
        unselected = cv.price(model, (126, 0, 0))
        self.assertEqual(unselected, {'G58': 1., 'H58': 1.})
        self.assertEqual(cv.summary(unselected), {})
        base = {('Engine_State', c + '13'): f'chunk-{c}' for c in 'BCDEFGHI'}
        for label, expected in [('edit', 'Comparison out of date. Calculate.'),
                                ('refused', 'Check Income_Targeting!B21.'), ('lost', 'Calculate the plan.')]:
            step = next(step for step in cv.STEPS if step.tag == label)
            cells = cv.comparison(step, base, invalid)
            for sheet in ('Income_Targeting', 'Conversion Detail'):
                self.assertEqual(cells[sheet, 'A2'], expected)
            self.assertNotIn(('Income_Targeting', 'B24'), cells)
            self.assertEqual(('Engine_State', 'J105') in cells, label == 'edit')
            if label == 'edit':
                self.assertNotEqual(cells['Engine_State', 'J104'], cells['Engine_State', 'J105'])
                self.assertEqual(cells['Engine_State', 'B105'], 'chunk-B')

    def test_explicit_input_errors_and_independent_caps(self):
        steps = {s.tag: s for s in cv.STEPS}
        base = {('Engine_State', c + '13'): f'chunk-{c}' for c in 'BCDEFGHI'}
        for name, address in [('error-age', 'B5'), ('again', 'B21'), ('error-limit', 'B36')]:
            step = steps[name]
            self.assertEqual(step.phases, 'base=skipped;compare=refused')
            self.assertEqual(step.required, (f'Check Income_Targeting!{address}',))
            self.assertEqual(step.before[-1], cv.calc.command(('formula', cv.TARGET, address, '=NA()')))
            self.assertIsNotNone(step.stored)
            self.assertEqual(step.stored, step.physical)
            cells = cv.comparison(step, base, {})
            self.assertEqual(cells[cv.TARGET, 'A2'], f'Check Income_Targeting!{address}.')
        import input_order
        import python_baseline_model
        from shared_state_baseline import zero_returns

        entries = input_order.fixture_entries({'D8': 124, 'D10': 124, 'D53': 125, **zero_returns('D', joint=False, opening=2026)},
                                              input_order.V1_VERSION)
        inputs = python_baseline_model.entered({input_order.SHEET: entries})
        model = cv.AnnualModel.from_facts(inputs, cv.plan_facts(inputs))
        over = cv.price(model, steps['above'].live)
        self.assertEqual((over['G58'], over['H58']), (4., 3.))
        self.assertEqual(cv.summary(over)['C31'], 'B21 exceeds $1 trillion')
        self.assertTrue(all(f'B{r}' in cv.summary(over) for r in range(24, 30)))
        self.assertFalse(any(f'{c}{r}' in cv.summary(over) for r in range(24, 30) for c in 'CD'))
        custom = cv.price(model, steps['bad-limit'].live)
        self.assertEqual((custom['G58'], custom['H58']), (2., 4.))
        self.assertEqual(custom['A57'], 1235.)
        for cell in ('B35', 'B37', 'B38', 'B39', 'B40'):
            self.assertNotIn(cell, cv.summary(custom))
        self.assertIn('B34', cv.summary(custom))

    def test_precise_failure_sites_and_no_rebase(self) -> None:
        lines = []
        for step in cv.STEPS:
            if step.outcome:
                lines.append(f'{step.action} -> {step.outcome}|' + ' '.join(step.required))
            if step.phases:
                lines.append(f'phases {step.tag} {step.phases}')
            if step.rows is not None:
                lines.append(f'gridrows {step.tag} {step.rows}')
        cv.outcomes(lines)
        self.assertEqual(len(set(s.tag for s in cv.STEPS)), len(cv.STEPS))
        for action in ('run 301 0', 'run 302 0', 'run 303 1', 'run 303 0', 'run 305 1', 'run 305 2', 'run 306 1', 'run 308 2'):
            self.assertEqual(sum(step.action == action for step in cv.STEPS), 1)
        for old, new in [('base=skipped', 'base=done'), ('compare=refused', 'compare=done'),
                         ('run 305 2', 'run 305 1'), ('the context was written.', 'something failed'),
                         ('gridrows grid 1', 'gridrows grid 51'), ('cancelled|', 'failed|'), ('done|', 'done|Could not refresh the workbook.'),
                         ('Check Income_Targeting!B21', 'Check Income_Targeting!B36'),
                         ('1 negative zeros written', '2 negative zeros written'),
                         (cv.ZERO_PLACE, cv.ZERO_PLACE.replace('A5', 'A6'))]:
            self.assertTrue(any(old in line for line in lines), old)
            with self.subTest(old=old), self.assertRaises(ValueError):
                cv.outcomes([line.replace(old, new) for line in lines])
        for changed in (lines[:-1], [*lines, lines[-1]]):
            with self.assertRaises(ValueError):
                cv.outcomes(changed)

    def test_typed_settings_are_separate_from_the_priced_year(self) -> None:
        steps = {s.tag: s for s in cv.STEPS}
        base = {('Engine_State', c + '13'): f'chunk-{c}' for c in 'BCDEFGHI'}
        old = 'vn0.00000000000000E+00|vn1.23500000000000E+03|vn4.90000000000000E-01|'
        for tag, status in [('again', 'invalid'), ('undo', 'current'), ('explicit', 'stale')]:
            cells = cv.comparison(steps[tag], base, {'H58': 1.})
            self.assertEqual(cells['Engine_State', 'B101'], status)
            self.assertEqual(cells['Engine_State', 'J105'], old)
        self.assertTrue(cells['Engine_State', 'J104'].startswith('vn1.25000000000000E+02|'))
        typed = cv.comparison(steps['text'], base, {'H58': 2.})
        self.assertIn('|vt3:100|', typed['Engine_State', 'J105'])
        commands = cv.commands([])
        self.assertEqual(sum(s.startswith('detail ') for s in commands), len(cv.STEPS))
        self.assertEqual(sum(s.startswith('capture ') for s in commands), len(cv.STEPS))
        self.assertTrue(all('?Conversion_Detail!A2' in s for s in commands if s.startswith('capture ')))

    def test_disposable_driver_requires_single_anchors(self) -> None:
        driver = '    mProvider = mDocument.getScriptProvider()\n        Case "capture"\n            MarketCapture words'
        modified = cv.instrument(driver)
        self.assertIn('EngineRunner_LastPhases', modified)
        self.assertEqual(modified.count('EngineCompare_Block(kinds, values, ledgers)'), 1)
        self.assertIn('UBound(Split(writer, nativeBody)) <> 1', modified)
        for broken in ('', driver + driver, driver.replace('Case "capture"', 'Case "other"')):
            with self.assertRaises(ValueError):
                cv.instrument(broken)


class LiveConversionTransaction(unittest.TestCase):
    def test_two_phase_publication_and_recovery(self) -> None:
        if not parity.calc_required():
            self.skipTest('Full workbook lane requires ENGINE_PARITY_REQUIRE_CALC=1')
        candidate = engine_candidate_workbook.candidate()
        if target := os.environ.get('CONVERSION_TRANSACTION_DIR'):
            root = Path(target).resolve()
            root.mkdir(parents=True, exist_ok=False)
            print(cv.run(candidate, root))
        else:
            with TemporaryDirectory() as folder:
                print(cv.run(candidate, Path(folder)))
