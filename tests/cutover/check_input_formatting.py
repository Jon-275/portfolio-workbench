"""Check scenario highlights and blank warnings without starting a spreadsheet host."""
from __future__ import annotations

from copy import deepcopy
from unittest import TestCase

from cutover.input_formatting import check_editor


class EditorTests(TestCase):
    """A highlighted or warned field must be visible, editable and in the active scenario."""

    def setUp(self) -> None:
        """Use three input rows and a fourth optional one in each plan."""
        self.cells = {f'{column}{row}' for row in (12, 13, 16, 17) for column in 'DEF'}
        self.rules = [
            dict(priority=1, color='FFFAE7E3', areas='D12:F12 D16:F16 D17:F17',
                 formula='AND($B$4=COLUMN()-3,ISBLANK(D12))'),
            dict(priority=2, color='FFDCEAF5', areas=' '.join(sorted(self.cells)),
                 formula='$B$4=COLUMN()-3'),
        ]

    def test_each_scenario(self) -> None:
        """Both inactive plans stay clear, even when the required values are blank."""
        report = check_editor(self.rules, self.cells)
        self.assertEqual(len(report), 3)
        for active, col in enumerate('DEF', 1):
            self.assertEqual(report[active]['active'], sorted(c for c in self.cells if c[0] == col))
            self.assertEqual(report[active]['warnings'], [f'{col}{r}' for r in (12, 16, 17)])

    def test_wrong_cell_or_rule(self) -> None:
        """Reject shifted warnings, inactive fills, duplicates, bad colors and inverted priorities."""
        for index, key, value in (
            (0, 'areas', 'D12:F12 D16:F16'), (0, 'areas', 'D12:F12 D13:F13 D17:F17'),
            (0, 'formula', 'ISBLANK(D12)'), (0, 'formula', 'AND($B$4=COLUMN()-3,ISBLANK($D12))'),
            (0, 'priority', 3), (0, 'color', 'FFDCEAF5'), (1, 'areas', ''),
            (1, 'areas', self.rules[1]['areas'] + ' D12'), (1, 'formula', '$B$4=COLUMN()-2'),
        ):
            rules = deepcopy(self.rules)
            rules[index][key] = value
            with self.subTest(key=key, value=value), self.assertRaises(ValueError):
                check_editor(rules, self.cells)
