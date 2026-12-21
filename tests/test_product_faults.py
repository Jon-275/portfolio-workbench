"""Product fault proofs on a disposable Calc copy and adversarial offline controls."""

import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import engine_candidate_workbook as candidate
import engine_parity as parity
import product_faults as faults


class Controls(unittest.TestCase):
    def test_instruments_only_the_opened_bridge(self) -> None:
        with patch.object(parity, 'install_profile') as install:
            faults.install(Path('unused'))
        driver = install.call_args.args[1]['EngineStateDriver']
        self.assertLess(driver.index('Native copy changed.'), driver.index('Missing fault hook'))
        self.assertLess(driver.index('Missing fault hook'), driver.index('mProvider = mDocument.getScriptProvider()'))
        self.assertIn('ReportBits grid(6, 70), words', driver)
        self.assertEqual(len(faults.CHECKS), 4)
        self.assertEqual(faults.commands().count('call CalculatePlan'), 6)
        with self.assertRaises(ValueError):
            faults.instrument(driver.replace('    mProvider = mDocument.getScriptProvider()', ''))

    def test_reject_false_outcomes_and_wrong_disclosure(self) -> None:
        statuses = [
            'done|',
            'failed|Calculation stopped. Subnormal result at Projection!BR6',
            'failed|Calculation stopped. The inputs changed during the run. Calculate again.',
            "failed|Calculation stopped. The results could not be written, and the prior results were restored. "
            "The written results did not pass the workbook's own check.",
            'done|1 negative zeros written as zero at Projection!BR6.',
            'done|',
        ]
        lines = ['call CalculatePlan -> ' + text for text in statuses]
        faults.check_outcomes(lines)
        for index, old, new in ((1, 'BR6', 'BR60'), (1, 'BR6', 'BR7'), (2, 'failed', 'done'), (3, 'restored', 'lost'),
                                (4, '1 negative', '2 negative'), (4, 'BR6', 'BR7'), (4, 'done', 'failed')):
            changed = lines.copy()
            changed[index] = changed[index].replace(old, new)
            with self.subTest(index=index, new=new), self.assertRaises(ValueError):
                faults.check_outcomes(changed)
        with self.assertRaises(ValueError):
            faults.check_outcomes(lines[:-1])

    def test_changed_result_or_stale_status_is_refused(self) -> None:
        original = {('Projection', 'BR6'): 0., ('Engine_State', 'B14'): 'prior'}
        faults.unchanged('example', original, original)
        for mutation in ({('Projection', 'BR6'): -0.}, {('Projection', 'BR6'): 1.},
                         {('Engine_State', 'B14'): 'changed'}, {('Conversion Detail', 'A59'): 'changed'}):
            with self.assertRaises(ValueError):
                faults.unchanged('example', original, {**original, **mutation})


class ProductFaults(unittest.TestCase):
    def test_faults_in_calc(self) -> None:
        with TemporaryDirectory(prefix='product-faults-') as scratch:
            out = Path(os.environ.get('ENGINE_FAULT_EVIDENCE', Path(scratch) / 'evidence')).resolve()
            self.assertEqual(faults.run(candidate.candidate(), out), faults.CHECKS)
