"""Independent fixtures for the two orderings of the C0 market settings."""
from unittest import TestCase

from cutover.market_controls import bind_settings


class MarketControls(TestCase):
    """The native reader and live signature order the same settings differently."""

    def setUp(self) -> None:
        """Enter stress returns before run controls in the signature, after them in VBA."""
        self.live = {f'BB{i}': f'Risk_Settings!B{row}' for i, row in enumerate(
            [*range(5, 10), *range(14, 27), *range(29, 37)], 582)}
        self.guards = {f'Z{i}': f'B{row}' for i, row in enumerate(
            [*range(5, 10), *range(29, 37), *range(14, 27)], 15)}

    def test_jump_between_sections(self) -> None:
        """The first pair count and first stress must bind to their own physical cells."""
        records = bind_settings(self.live, self.guards)
        self.assertEqual(len(records), 26)
        self.assertEqual(records['B29'], dict(guard='Z20', live='BB600'))
        self.assertEqual(records['B14'], dict(guard='Z28', live='BB587'))

    def test_missing_repeated_or_permuted(self) -> None:
        """A same-size swap or duplicate must fail as reliably as a missing setting."""
        for changed in (self.live, self.guards):
            first, second = list(changed)[:2]
            for edit in ('swap', 'missing', 'duplicate', 'extra'):
                live, guards = self.live.copy(), self.guards.copy()
                table = live if changed is self.live else guards
                if edit == 'swap':
                    table[first], table[second] = table[second], table[first]
                elif edit == 'missing':
                    del table[first]
                elif edit == 'duplicate':
                    table[first] = table[second]
                else:
                    table['BB620' if table is live else 'Z41'] = table[first]
                with self.subTest(edit=edit, ref=first), self.assertRaises(ValueError):
                    bind_settings(live, guards)

    def test_override_matches_filing_policy(self) -> None:
        """Catch a change to the substituted number or the selected row in the other branch."""
        from cutover.market_controls import filing_overrides

        formula = 'IF(EXACT(Inputs!$B$137,"Single"),999,INDEX(Inputs!D54:F54,1,Inputs!B4))'
        self.assertEqual(filing_overrides({'BB44': formula}, {54: 999}), {'BB44': formula})
        for changed in ('', formula.replace('999', '0'), formula.replace('F54', 'F55')):
            with self.subTest(changed=changed), self.assertRaises(ValueError):
                filing_overrides({'BB44': changed}, {54: 999})
