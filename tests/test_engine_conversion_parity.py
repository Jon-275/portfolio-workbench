"""K8a. A conversion comparison prices each request from the same complete base opening.

The VBA kernel receives typed requests, never a sheet. The test compares every populated
field and the absence of every blank with P-6. No Excel publication is exercised.
"""
from __future__ import annotations

from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import engine_parity as parity
from risk_engine.money_cap import MONEY_CAP
from vba_modules import ENGINE, HARNESS


class Offline(unittest.TestCase):
    def test_conversion_kernel_and_mode_exist(self) -> None:
        """A missing implementation is red even on a machine without a spreadsheet host."""
        self.assertIn('EngineConversion', {m.name for m in ENGINE if m.kind == 'kernel'})
        self.assertIn('ParityConversion', {m.name for m in HARNESS if m.needs_engine})
        sources = parity.loader_sources()
        for word in ('Public Sub EngineConversion_Run(', 'EngineFunding_Solve(True,',
                     'EngineQuote_Pure()', 'EngineKernel_ConversionOpening', f'{MONEY_CAP:.0f}#'):
            self.assertIn(word, sources['EngineConversion'])
        self.assertNotRegex(sources['EngineConversion'], r'(?i)\b(IsNumeric|Round|CLng|Int|Fix|Mod)\s*\(')

    def test_reference_cases(self) -> None:
        """Pin the expected presence rules independently of the spreadsheet host."""
        import engine_conversion_fixture as cv

        cv.verify_controls(self)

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
        result = parity.create_profile(cls.profile)
        verdict, message = parity.settle(result, required=parity.calc_required())
        if verdict == 'skip':
            raise unittest.SkipTest(message)
        if verdict == 'fail':
            raise AssertionError(message)
        parity.install_profile(cls.profile, parity.loader_sources())

    def test_comparisons(self) -> None:
        """Require the real VBA comparison and each active opening to match P-6."""
        import engine_conversion_fixture as cv

        cv.run(self, self.profile, self.folder / 'comparisons')

    def test_decimal_probes(self) -> None:
        """Check binary input, 15 significant digits, the cent and the exact grid order."""
        import engine_conversion_fixture as cv

        cv.probes(self, self.profile, self.folder / 'probes')
