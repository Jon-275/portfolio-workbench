"""Check the first-open workbook on the platform that built it."""
from unittest import TestCase

from cutover.shipped_ledger import inspect_example
from fresh_risk_fixture import fresh_risk_workbook


class Cutover(TestCase):
    """Acceptance for the shipped plan and its initial calculation state."""

    def test_shipped_values_equal_python(self) -> None:
        """Read the full saved opening, active years and unused tail against entered inputs."""
        receipt = inspect_example(fresh_risk_workbook())
        self.assertEqual((receipt['positions'], receipt['differences']), (52_164, 0))
        self.assertEqual((receipt['base'], receipt['market'], receipt['conversion']), ('current', 'none', 'none'))
        self.assertEqual(receipt['last_age'] - receipt['first_age'], receipt['years'])
