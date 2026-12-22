"""Check the C0 formula boundary without opening or generating a workbook."""
from collections import Counter
from unittest import TestCase

from cutover import support_formulas as support
from workbook_formulas import Cell, FormulaView


def _view() -> FormulaView:
    """Build only the minimal data that a formula view exposes to this reader."""
    view = object.__new__(FormulaView)
    view.sheetnames = [*support.POSITIONS, 'Engine_State', 'Risk_Settings']
    view.names = {'Engine_Banner': 'Engine_State!$B$3'}
    view.local_names = {}
    view._sheets = {sheet: {address: Cell('A1', 0, 'f') for address in positions}
                    for sheet, positions in support.POSITIONS.items()}
    return view


class SupportFormulas(TestCase):
    """No formula may shift into the output body or disappear from a helper."""

    def test_population(self) -> None:
        """Independently pin both row-seven edges and the financial ordering population."""
        positions = support.POSITIONS
        self.assertEqual(len(positions), 11)
        counts = Counter(purpose for grid in positions.values() for purpose in grid.values())
        self.assertEqual(counts.total(), 7090)
        self.assertEqual(counts['base status banner'], 7)
        self.assertEqual(len(positions['Conversion Detail']), 2)
        self.assertEqual(len(positions['Path_Ledger']), 4)
        trials = positions['Risk_Trials']
        self.assertEqual(len(trials), 2286)
        self.assertEqual(trials['A7'], 'trial selector template')
        self.assertEqual(trials['AB7'], 'trial date template')
        self.assertEqual(trials['JZ7'], 'trial end signature')
        for column, purpose in (('KA', 'financial ordering'), ('KB', 'rank tie key')):
            self.assertEqual({key for key, role in trials.items() if role == purpose},
                             {f'{column}{r}' for r in range(8, 1008)})
        paths = positions['Funding_Path_Data']
        self.assertEqual(len(paths), 4791)
        self.assertEqual(paths['B7'], 'funding start signature')
        self.assertEqual(paths['GBH7'], 'funding end signature')

    def test_unapproved_formula_changes(self) -> None:
        """Reject a shifted helper, extra output formula, missing banner and same-size rewrite."""
        for sheet, old, new in [('Risk_Trials', 'KA8', 'KA1008'), ('Risk_Trials', '', 'B8'),
                                ('Checks', 'B1', ''), ('Path_Ledger', 'H3', 'I3')]:
            with self.subTest(sheet=sheet, old=old, new=new):
                view = _view()
                grid = view._sheets[sheet]
                if old:
                    del grid[old]
                if new:
                    grid[new] = Cell('A1', 0, 'f')
                with self.assertRaisesRegex(ValueError, sheet):
                    support.inventory(view)
        # Match both counts. Only the reviewed content digest can reject this substitution.
        view = _view()
        prefix = 'COUNT($A$1:INDEX($A$1:$A$2,1))'
        for index, (grid, address) in enumerate((grid, key) for grid in view._sheets.values()
                                              for key in grid):
            text = prefix + '+' + prefix if index < 911 else prefix
            grid[address] = Cell(text, 0, 'f')
        with self.assertRaisesRegex(ValueError, 'catalog drift .*7090 cells, 8001 prefixes'):
            support.inventory(view)

    def test_dependencies(self) -> None:
        """Bind the INDEX start, full physical range, setting and resolved banner."""
        view = _view()
        text = 'IF(A8=1,COUNT($C$8:INDEX($C$8:$C$1007,Risk_Settings!$B$29)),Engine_Banner)'
        self.assertEqual(support.dependencies(view, 'Risk_Trials', text),
                         ['Engine_State!B3', 'Risk_Settings!B29', 'Risk_Trials!A8',
                          'Risk_Trials!C8', 'Risk_Trials!C8:C1007'])
        self.assertEqual(support.dependencies(view, 'Risk_Trials', 'TODAY()'), [])
        view.local_names['Risk_Trials', 'Engine_Banner'] = 'Engine_State!$B$2'
        for bad in ['Engine_Banner', 'Bad_Name', 'Ghost!C8', '#REF!', 'INDIRECT("A1")',
                    '$C$7:INDEX($C$8:$C$1007,A1)', '$C$8:INDEX($C$8:$C$7,A1)',
                    '$C$8:INDEX(Risk_Settings!$C$8:$C$1007,A1)', '$C$8:INDEX(A8,1)']:
            with self.subTest(formula=bad), self.assertRaises(ValueError):
                support.dependencies(view, 'Risk_Trials', bad)
