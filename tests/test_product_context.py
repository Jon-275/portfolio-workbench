"""Adversarial controls for the live product context observer. No workbook host is needed."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from lxml import etree

import engine_parity as parity
import product_context as check


class ContextControls(unittest.TestCase):
    def test_observe_one_statement_and_keep_real_product_paths(self) -> None:
        with patch.object(parity, 'install_profile') as installer:
            check.install(Path('unused'))
        driver = installer.call_args.args[1]['EngineStateDriver']
        self.assertLess(driver.index('Native copy changed.'), driver.index('Unexpected Calculate site'))
        self.assertIn('mCountCalls = mCountCalls + 1', driver)
        self.assertIn('Application.Calculate', driver)
        self.assertEqual(check.commands()[0], 'probe imported')
        self.assertIn('entry.getType() <> 3 Or entry.getValue() <> 1', driver)
        self.assertIn('target.getType() <> 0 Then Err.Raise', driver)
        self.assertIn('getError()', driver)
        with self.assertRaises(ValueError):
            check.observe(driver)
        self.assertEqual(check.commands().count('call CalculatePlan'), len(check.CASES))
        self.assertEqual(len(set(check.CHECKS)), 9)

    def test_installed_space_probe_round_trips_one_unicode_no_break_space(self) -> None:
        """Exercise installation in VBA compatibility mode without starting a workbook host."""
        with TemporaryDirectory() as folder:
            profile = Path(folder)
            (profile / 'user').mkdir()
            check.install(profile)
            source = etree.parse(str(profile / 'user/basic/Standard/EngineStateDriver.xba')).getroot().text
        self.assertTrue(source.startswith('Option VBASupport 1'))
        edit, restore = source.split('Case "space"', 1)[1].split('Case "entry"', 1)[0].split('Case "joint"')
        self.assertIn('titleCell = plan.getCellRangeByName("D11")', source)
        self.assertIn('mTitle = titleCell.getString()', edit)
        self.assertIn('titleCell.setString(ChrW(160))', edit)
        self.assertIn('observed = titleCell.getString()', edit)
        self.assertIn('titleCell.getType() <> 2 Or Len(observed) <> 1', edit)
        self.assertIn('AscW(observed) <> 160', edit)
        self.assertIn('titleCell.setString(mTitle)', restore)
        self.assertIn('titleCell.getString() <> mTitle', restore)
        self.assertEqual(check.CASES[3], check.Step('space', 'invalid', 'invalid', ('Check the active plan inputs',)))

    def test_require_status_exact_error_source_and_count(self) -> None:
        lines = []
        for case in check.CASES:
            note = case.required[0] if case.required else ''
            if case.tag == 'entry':
                note = 'Plan Inputs!D22 via Inputs!B25'
            if case.tag == 'derived':
                note = 'Inputs!B55 formula'
            lines.extend((f'status {case.tag}-before {case.before}', f'call CalculatePlan -> {case.outcome}|{note}',
                          f'status {case.tag}-after {case.after}'))
        check.check_messages(lines)
        # The original driver stopped after result-after, before space-before.
        with self.assertRaisesRegex(ValueError, 'space:'):
            check.check_messages(lines[:9])
        for old, new in [('Inputs!B25', 'Inputs!B26'), ('Plan Inputs!D22', 'Plan Inputs!D220'),
                         ('B55 formula', 'B55'), ('Tax_Tables!B6', 'Tax_Tables!B60'), ('failed|', 'done|'),
                         ('status entry-before invalid', 'status entry-before stale'),
                         ('status space-before invalid', 'status space-before current'),
                         ('status space-after invalid', 'status space-after stale'),
                         ('Check the active plan inputs', 'Missing space')]:
            changed = [line.replace(old, new) for line in lines]
            with self.subTest(old=old), self.assertRaises(ValueError):
                check.check_messages(changed)
        with self.assertRaises(ValueError):
            check.check_messages(lines[:-1])

    def test_signed_zero_derived_digits_and_expense_total_are_independent(self) -> None:
        plan = [[None] for _ in range(141)]
        plan[37][0], plan[54][0], plan[11][0] = 0., 40000.03 * .57, 1e12
        blocks = {'Plan': plan, 'OneOffs': [[2027., 8e12]]}
        check.check_inputs(blocks)
        for at, value in [(37, -0.), (54, 22800.0171), (11, 1e12 - 1)]:
            changed = plan.copy()
            changed[at] = [value]
            with self.assertRaises(ValueError):
                check.check_inputs({**blocks, 'Plan': changed})
        with self.assertRaises(ValueError):
            check.check_inputs({**blocks, 'OneOffs': [[2027., 7e12]]})

    def test_negative_zero_source_kind_and_application_calls(self) -> None:
        valid = ['8', '1 0 0 0', 'vn-0.00000000000000E+00|', 'vl1|', 'vt5:Joint|',
                 check.fixture.encode(40000.03 * .57)]
        check.check_witness(valid)
        for at, value in enumerate(['7', '0 0 0 0', 'vn0.00000000000000E+00|', 'vt4:TRUE|', 'ft5:Joint|',
                                    check.fixture.encode(22800.0171)]):
            changed = valid.copy()
            changed[at] = value
            with self.assertRaises(ValueError):
                check.check_witness(changed)
