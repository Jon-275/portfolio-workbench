"""Small workbooks challenge the external dependency boundary before retirement."""
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

from cutover.retirement_paths import trace, require_boundary
from workbook_formulas import FormulaView


class Paths(TestCase):
    """Distinguish direct, named and transitive uses while ignoring quoted strings."""

    def setUp(self) -> None:
        """Use a peer on a different sheet and one overlapping source."""
        w = Workbook()
        w.active.title = 'Summary'
        for name in ('Market_Paths', 'Trial_Inputs', 'Bridge', 'Report_Data'):
            w.create_sheet(name)
        w.defined_names.add(DefinedName('Gate', attr_text="'Market_Paths'!$AL$3"))
        w['Market_Paths']['AL3'] = '=Trial_Inputs!A1'
        w['Bridge']['B4'] = '=Gate+Trial_Inputs!A1'
        w['Bridge']['D4'] = '=Market_Paths!A1+Market_Paths!B1'
        w['Report_Data']['B2'] = '=SUM(Bridge!A3:C5)'
        w['Summary']['A1'] = '=Report_Data!B2'
        w['Summary']['A2'] = '="Market_Paths!A1"'
        self.book = w

    def scan(self) -> dict:
        """Pass only the saved package into the real formula reader."""
        with TemporaryDirectory() as tmp:
            source = Path(tmp) / 'test.xlsx'
            authored = Path(tmp) / 'authored.xlsx'
            self.book.save(authored)
            # The engine draft omits caches instead of writing empty numeric values.
            with ZipFile(authored) as original, ZipFile(source, 'w') as out:
                for name in original.namelist():
                    out.writestr(name, original.read(name).replace(b'<v></v>', b''))
            with FormulaView(source) as view:
                return trace(view)

    def test_paths(self) -> None:
        """Preserve a real path through a whole rectangle and the scoped name itself."""
        data = self.scan()
        self.assertEqual(data['direct']['Market_Paths'], ['*!#GATE', 'Bridge!B4', 'Bridge!D4'])
        self.assertEqual(data['direct']['Trial_Inputs'], ['Bridge!B4'])
        self.assertEqual(data['distinct'], 3)
        paths = data['reports']['Market_Paths']
        self.assertEqual(paths['Summary!A1'], ['Summary!A1', 'Report_Data!B2', 'Bridge!B4'])
        self.assertNotIn('Summary!A2', paths)
        self.assertEqual(data['report_direct'], [])

    def test_no_direct_report_or_unknown(self) -> None:
        """Expose a direct report leak, and reject an unbounded reference."""
        self.book['Summary']['A2'] = '=Gate'
        result = self.scan()
        self.assertEqual(result['report_direct'], ['Summary!A2'])
        with self.assertRaisesRegex(ValueError, 'Summary!A2'):
            require_boundary(result)
        self.book['Summary']['A2'] = '=INDIRECT("Bridge!B4")'
        with self.assertRaisesRegex(ValueError, 'Summary!A2'):
            self.scan()

    def test_cross_family_and_report_rules(self) -> None:
        """A rule on A8:A9 reads B8 and B9, and is traced from B9 to the reader that enters the retired sheet.

        Until unit K9-3m the tracer also followed the market gate out of Market_Paths, so the same rule was
        traced on to Trial_Inputs, the second sheet family the gate read. The gate's helper cells are now
        followed on Engine_State only, and no build has either sheet, so the rule ends where it enters
        Market_Paths and nothing reaches Trial_Inputs through the gate.
        """
        from openpyxl.formatting.rule import FormulaRule

        w = self.book
        w['Bridge']['B4'] = '=Gate'
        w['Summary']['B9'] = '=A1'
        w['Summary'].conditional_formatting.add('A8:A9', FormulaRule(formula=['B8>0']))
        affected = self.scan()['reports']
        path = affected['Market_Paths']['Summary!@cfRule1/formula']
        self.assertEqual(path, ['Summary!@cfRule1/formula', 'Summary!B9', 'Summary!A1',
                                'Report_Data!B2', 'Bridge!B4'])
        self.assertEqual(affected['Trial_Inputs'], {})
