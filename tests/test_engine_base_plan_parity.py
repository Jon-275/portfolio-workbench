"""Run the published base transaction on all 13 plans in fresh Calc copies of the candidate."""

import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import base_population as population


class BasePlanParity(unittest.TestCase):
    """Compare each loaded input, in-memory report and saved workbook with its independent expectation."""

    def test_base_plan_end_state(self) -> None:
        """Require complete B7, B8, B11, B12 and whole-workbook checks without any partial runs."""
        with TemporaryDirectory(prefix='base-plans-') as scratch:
            folder = Path(os.environ.get('ENGINE_BASE_EVIDENCE', Path(scratch) / 'population')).resolve()
            population.run(folder, [])
            receipt = json.loads((folder / 'receipt.json').read_text())
            self.assertIs(receipt['complete'], True)
            population.require_full(receipt['reports'])
            self.assertEqual((receipt['years'], receipt['cells'], receipt['differing']), (620, 678132, 0))
            for key in ('host', 'platform', 'tree', 'build', 'tools'):
                self.assertTrue(receipt[key], key)
            print(json.dumps({key: value for key, value in receipt.items() if key != 'reports'}, sort_keys=True))


if __name__ == '__main__':
    unittest.main()
