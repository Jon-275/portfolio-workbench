"""K8a. A conversion comparison prices each request from the same complete base opening.

The VBA kernel receives typed requests, never a sheet. The test compares every populated
field and the absence of every blank with P-6. No Excel publication is exercised.
"""
from __future__ import annotations

from dataclasses import fields
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import engine_parity as parity
from risk_engine.money_cap import MONEY_CAP
from vba_modules import ENGINE, HARNESS


class Offline(unittest.TestCase):
    def test_conversion_fields_match_the_oracle_and_vba_manifest(self) -> None:
        """Pin all 52 positions, including the deliberate status/modeled swap and the six summary labels."""
        import engine_conversion_fixture as fixture
        import parity_fields as registry
        from risk_engine import conversion

        held = registry.mode_fields('conversion')
        self.assertEqual(len(held), 52)
        self.assertIs(held, registry.CONVERSION_FIELDS)
        self.assertIs(held, fixture.FIELDS)
        self.assertEqual(fixture.NAMES, held[:22])
        row = tuple(field.name for field in fields(conversion.Row))
        self.assertEqual(row[:3], ('requested', 'status', 'modeled'))
        self.assertEqual(held[:22], (row[0], row[2], row[1], *row[3:22]))
        self.assertEqual(held[46:], conversion.SUMMARY_LABELS)
        digest = 'b709f11a591068a3d1ceb67354df8b429660c0803d0224318f34e5a303e44e9d'
        self.assertEqual(registry.fields_digest(held), digest)
        self.assertEqual(fixture.DIGEST, digest)
        lines = parity.loader_sources()['ParityConversion'].splitlines()
        self.assertEqual([line for line in lines if line.startswith('Private Const CV_SCHEMA ')],
                         [f'Private Const CV_SCHEMA As String = "{digest}"'])
        self.assertTrue(any(line.strip().startswith('If lines(2) <> CV_SCHEMA Or ') for line in lines))

    def test_conversion_kernel_and_mode_exist(self) -> None:
        """A missing implementation is red even on a machine without a spreadsheet host."""
        self.assertIn('EngineConversion', {m.name for m in ENGINE if m.kind == 'kernel'})
        self.assertIn('ParityConversion', {m.name for m in HARNESS if m.needs_engine})
        sources = parity.loader_sources()
        for word in ('Public Sub EngineConversion_Run(', 'EngineFunding_Solve(True,',
                     'EngineQuote_Pure()', 'EngineKernel_ConversionOpening', f'{MONEY_CAP:.0f}#'):
            self.assertIn(word, sources['EngineConversion'])
        self.assertNotRegex(sources['EngineConversion'], r'(?i)\b(IsNumeric|Round|CLng|Int|Fix|Mod)\s*\(')

    def test_both_engines_get_one_plan(self) -> None:
        """A household recorded with a start age of 75 reaches VBA with that entry, as its Python model has it."""
        import conversion_challenge
        import conversion_isolation
        import conversion_matrix
        import engine_conversion_fixture as fixture
        from risk_engine import conversion

        name = 'audit-cohort-default75'
        model = fixture.controls.household(name)
        self.assertEqual(model.plan_inputs.values[67], 75)
        with patch.object(fixture.opening, 'run_household') as run:
            fixture.supplied(name)
        run.assert_called_once_with(name, model.plan_inputs)
        # One plan was recorded with a claim age of 45, which both engines refuse. It is compared with a claim at 62 (cp5-h1-1).
        self.assertEqual({name: fixture.compared(name).plan_inputs.values[45] for name in fixture.controls.names()
                          if fixture.controls.household(name).plan_inputs.values[45] < 62}, {'audit-claim-claim45': 62})
        # Python prices the very facts the plan sent to VBA opens the year with: no rule of v1.7.0 is put back.
        for name in fixture.controls.names():
            base = conversion.opening_of(fixture.compared(name))
            sent = next(year for year in fixture.supplied(name).opened if year.calendar_year == base.year)
            self.assertEqual([float(value).hex() for value in fixture.snapshot(base)[1]],
                             [float(value).hex() for value in sent.year.vector], name)
        # Every comparison takes its plan there, not from the population that reads a recorded 75 as blank.
        for module in (fixture, conversion_challenge, conversion_isolation, conversion_matrix):
            self.assertNotIn('opening_households', Path(module.__file__).read_text(encoding='utf-8'), module.__name__)

    def test_reference_cases(self) -> None:
        """Pin the expected presence rules independently of the spreadsheet host."""
        import engine_conversion_fixture as cv

        cv.verify_controls(self)

    def test_challenge_receipt_and_injected_seam(self) -> None:
        """Verify the independent review and recovery answers and that the hook stays test-only."""
        import conversion_challenge
        import engine_conversion_fixture as fixture
        import review_seam

        sources = parity.loader_sources()
        review_seam.assert_unarmed(sources)
        self.assertIn(fixture.DIGEST, sources['ParityConversion'])
        self.assertIn('EngineWalk_TestReview 9999', conversion_challenge.sources()['ParityConversion'])
        self.assertEqual(len(conversion_challenge.expected(self)), 963)
        self.assertIn('If EngineYear_Layers() <> 4 Then', sources['EngineKernel'])
        self.assertIn('question(QF_OWNED) <> 0 Or question(QF_MISSOURI_AT_PAR) <> 0', sources['EngineConversion'])

    def test_capture_is_gated_and_invalidation_is_wired(self) -> None:
        """A supplied path, a review or changed raw inputs must retire any previous opening."""
        sources = parity.loader_sources()
        kernel = sources['EngineKernel']
        self.assertIn('If Not supplied And EngineFacts_BasePrices() Then SaveOpening k, years', kernel)
        self.assertIn('mBaseline = Not supplied', kernel)
        self.assertIn('mBaseline = False', kernel.split('Public Sub EngineKernel_Invalidate()', 1)[1].split('End Sub')[0])
        inputs = sources['EngineInputs']
        for name in ('Clear', 'AddBlock', 'PutNumber', 'PutText', 'PutFlag'):
            self.assertIn('InputsChanged', inputs.split(' EngineInputs_' + name + '(', 1)[1].split('End ')[0])
        self.assertIn('EnginePlan_Reset', inputs)


class ConversionInCalc(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        """Create a disposable profile and require Calc when acceptance requests it."""
        scratch = TemporaryDirectory(prefix='conversion-')
        cls.addClassCleanup(scratch.cleanup)
        cls.folder = Path(scratch.name).resolve()
        cls.profile = cls.folder / 'profile'
        import engine_conversion_fixture as fixture

        result = fixture.create_profile(cls.profile)
        verdict, message = parity.settle(result, required=parity.calc_required())
        if verdict == 'skip':
            raise unittest.SkipTest(message)
        if verdict == 'fail':
            raise AssertionError(message)
        import engine_quote_fixture as quote

        cls.manifest = {'tools_tree': quote.tools_tree()}
        if '+uncommitted' in cls.manifest['tools_tree']:
            raise AssertionError('Conversion parity requires a clean, committed tools tree.')
        parity.install_profile(cls.profile, parity.loader_sources())
        quote.check_tree(cls.manifest)

    def setUp(self) -> None:
        """Reject modules that ceased to match the installed profile between tests."""
        import engine_quote_fixture as quote

        quote.check_tree(self.manifest)
        self.addCleanup(quote.check_tree, self.manifest)

    def test_comparisons(self) -> None:
        """Require the real VBA comparison and each active opening to match P-6."""
        import engine_conversion_fixture as cv

        # One uninterrupted 52-household run took 1,669.509 seconds. Allow 50% headroom.
        cv.run(self, self.profile, self.folder / 'comparisons', limit=2505.)

    def test_decimal_probes(self) -> None:
        """Check binary input, 15 significant digits, the cent and the exact grid order."""
        import engine_conversion_fixture as cv

        cv.probes(self, self.profile, self.folder / 'probes')

    def test_reviews_and_recovery(self) -> None:
        """Exercise refused, unselected, reviewed and expired openings and recover in the same process."""
        import conversion_challenge

        conversion_challenge.run(self, self.profile, self.folder / 'challenge')
