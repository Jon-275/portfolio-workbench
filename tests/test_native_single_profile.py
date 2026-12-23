"""Check the publication contract of the verify-only household draft."""

import json
from pathlib import Path
from subprocess import run
from sys import executable, path
from tempfile import TemporaryDirectory
import unittest

ROOT = Path(__file__).resolve().parents[1]
path.insert(0, str(ROOT / 'tools'))

from filing_profile import MARKET_DISABLED_REASON


class SingleNativeProfileTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        """Compile the disposable annual verification workbook once."""
        with TemporaryDirectory() as directory:
            output = Path(directory) / 'plan.json'
            result = run(
                [executable, str(ROOT / 'tools/model_plan.py'), str(ROOT / 'workbook/build-template.xlsx'),
                 str(output), '--test-single-native-profile'],
                capture_output=True, text=True,
            )
            if result.returncode:
                raise AssertionError(result.stderr)
            cls.plan = json.loads(output.read_text())

    def test_annual_verification_cannot_publish_the_incomplete_context(self) -> None:
        """Keep publication and capture disabled in the annual verification draft, which authors no trial model."""
        cells = self.plan['cells']
        market = cells['Market_Paths']
        self.assertEqual(market['AL3'], MARKET_DISABLED_REASON)
        self.assertIn('Inputs!$B$137', market['AL4'])
        self.assertEqual(sorted(sheet for sheet in cells if sheet.startswith('Trial_') or sheet == 'Random_Numbers'), [])
        self.assertEqual([address for address in cells['Risk_Trials'] if address.endswith('7') and address[:-1].isalpha()], [])
        self.assertEqual(self.plan['native_names']['Market_Paths']['SingleNativePublicationGuard'], '$AL$3')


if __name__ == '__main__':
    unittest.main()
