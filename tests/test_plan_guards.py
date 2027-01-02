"""Independent admission controls for the entry and fund checks on the base path."""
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
        """Refuse a bad basis, and give the text for the funds and mixes before any other check of the plan."""
        source = SOURCE.read_text(encoding='ascii')
        read = source.split('Private Sub ReadBaseArea(', 1)[1].split('End Sub', 1)[0]
        self.assertIn('ReadPlanEntries held, jurisdiction', read)
        self.assertIn('If held(25, 1) = 0# And held(51, 1) > 0# Then Refuse', source)
        prepare = source.split('Public Function EngineSheetRead_PrepareBase()', 1)[1].split('End Function', 1)[0]
        steps = [prepare.index(step) for step in ('"Check the workbook version."', 'held = MixRows()', 'CheckInputErrors', 'EngineSheetRead_BaseInputs()')]
        self.assertEqual(steps, sorted(steps))
        # The resolver, which test_fund_parity holds to Python, is the one source of the Mix block.
        rows = source.split('Private Function MixRows(', 1)[1].split('End Function', 1)[0]
        self.assertIn('k = EngineFunds_Resolve(', rows)
        self.assertIn('held = MixRows()', source.split('Private Sub ReadMix(', 1)[1].split('End Sub', 1)[0])
