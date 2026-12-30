"""The filing fixture is independent of the historical calculation drivers."""
from unittest import TestCase


class FilingInputs(TestCase):
    """Preserve the one-person example and the two years of return history."""

    def test_filing_data(self) -> None:
        """Both readers share the same fixture while retaining different retirement ages."""
        from filing_inputs import BASE, COMMON

        self.assertEqual(COMMON, BASE | {9: 60, 10: 62, 104: 63, 122: 150_000, 123: 150_000,
                                         137: 'Single', 138: 'MFJ', 139: 'Single', 140: 2025, 141: 2026})
        self.assertEqual((BASE[8], BASE[10], BASE[53], BASE[104]), (62, 64, 66, 65))
