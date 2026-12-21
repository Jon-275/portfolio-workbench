"""Independent admission controls for the entry and asset checks on the base path."""
from pathlib import Path
from unittest import TestCase
import entry_precision

SOURCE = Path(__file__).resolve().parents[1] / 'tools/vba/engine/EngineSheetRead.bas'


class PlanGuards(TestCase):
    def test_bulk_formula_guard_follows_the_exact_ordered_entries(self) -> None:
        """Only the selected literal coordinates in each rectangle are tested."""
        text = entry_precision.render([('Plan Inputs', 'D12'), ('Plan Inputs', 'B4'), ('Tax_Tables', 'A6')])
        for sheet, end in [('Plan Inputs', 'D12'), ('Tax_Tables', 'A6')]:
            self.assertIn(f'expressions = ThisWorkbook.Worksheets("{sheet}").Range("A1:{end}").Formula', text)
        self.assertIn('CheckEntries held, expressions, "Plan Inputs", "D12 B4"', text)
        reader = SOURCE.read_text(encoding='ascii')
        self.assertIn('If FormulaEntry(expressions(r, c)) Then Refuse "Remove the formula at " & place', reader)

    def test_checks_precede_loading_the_plan(self) -> None:
        """Refuse a bad basis, asymmetric correlation, wrong diagonal and mismatched active labels."""
        source = SOURCE.read_text(encoding='ascii')
        read = source.split('Private Sub ReadBaseArea(', 1)[1].split('End Sub', 1)[0]
        self.assertIn('ReadPlanEntries held, jurisdiction\n            CheckAssetInputs held', read)
        self.assertIn('If held(25, 1) = 0# And held(51, 1) > 0# Then Refuse', source)
        guard = source.split('Private Sub CheckAssetInputs(', 1)[1].split('End Sub', 1)[0]
        for check in ['If i = j Then expected = 1#', 'If Abs(value) > 1#', 'Asset_Allocation!A6:A10',
                      'Asset_Allocation!A15:F20', 'For selector = 15 To 16', 'Asset_Allocation!B16:F20',
                      'matrix(15 + j, 1 + i)', 'matrix(15 + i, 1 + j)', 'absTol = numerator / 10000000000#',
                      'relTol = numerator / 1000000000#', 'difference > absTol', 'difference > relTol']:
            self.assertIn(check, guard)
