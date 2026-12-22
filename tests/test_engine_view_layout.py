"""Check the independent Path_Ledger package and its typed, read-only Excel bindings."""
from __future__ import annotations

from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile
import unittest

from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName

import engine_candidate
import engine_view_layout as view
import test_engine_status_formulas as status
from vba_modules import ENGINE

KEY = 'native-risk-v6|' + 'e' * 15200 + 'Example|'


def isolated() -> BytesIO:
    """Replace a blank worksheet part and its styles, using the candidate's package conventions."""
    book = Workbook()
    book.active.title = 'Path_Ledger'
    risk = book.create_sheet('Risk_Data')
    for cell, value in {'A1': 'current', 'Z1': 'current', 'Z6': 'complete', 'Z8': KEY, 'Z10': 2, 'Z11': 137}.items():
        risk[cell] = value
    book.create_sheet('Market_Paths')['BB3'] = KEY
    risk['A2'] = 123
    trials = book.create_sheet('Risk_Trials')
    for row, code in enumerate((1, 1002, 2101, 2207, 2001), 8):
        trials[f'A{row}'] = code
        trials[f'AG{row}'] = 125 if code == 2001 else 124
    for name, area in (view.names() | {'Engine_BaseStatus': 'Risk_Data!$A$1', 'Engine_MarketStatus': 'Risk_Data!$Z$1',
                                       'Engine_FirstAge': 'Risk_Data!$A$2',
                                       'Engine_Out_MarketIDs': 'Risk_Trials!$A$8:$A$12',
                                       'Engine_Out_MarketTrials': 'Risk_Trials!$B$8:$AG$12',
                                       'Engine_LiveMarketContext': 'Market_Paths!$BB$3'}).items():
        book.defined_names.add(DefinedName(name, attr_text=area))
    before, after = BytesIO(), BytesIO()
    book.save(before)
    with ZipFile(before) as source, ZipFile(after, 'w', ZIP_DEFLATED) as out:
        style_bytes = engine_candidate._styles(source.read('xl/styles.xml'))
        updated, styles = view.styles(style_bytes)
        replacements = {'xl/styles.xml': updated, 'xl/worksheets/sheet1.xml': view.worksheet(styles)}
        for item in source.infolist():
            out.writestr(item, replacements.get(item.filename, source.read(item)))
    return after


class ViewPackage(unittest.TestCase):
    def test_candidate_reserves_one_display_and_its_name_scope(self) -> None:
        """Even a mixed-case sheet name or a local shadow must fail before the build."""
        import candidate_layout
        import conversion_layout
        draft = [*candidate_layout.RELEASE_SHEETS, *engine_candidate.DROPPED,
                 conversion_layout.DETAIL, conversion_layout.VIEW]
        engine_candidate.check_draft(draft, [])
        with self.assertRaises(ValueError):
            engine_candidate.check_draft([*draft, 'path_LEDGER'], [])
        for name in view.names():
            with self.assertRaises(ValueError):
                engine_candidate.check_draft(draft, [('0', name.swapcase())])
        self.assertEqual(engine_candidate.CandidateReport().added[-1], view.SHEET)

    def test_names_grid_and_selector(self) -> None:
        self.assertEqual(view.names(), {'Engine_Out_Path_Ledger': 'Path_Ledger!$A$7:$H$131',
                                        'Engine_ViewContext': 'Path_Ledger!$K$3:$N$3',
                                        'Engine_ViewSelector': 'Path_Ledger!$B$3', 'Engine_ViewStatus': 'Path_Ledger!$H$3'})
        book = load_workbook(isolated())
        sheet = book['Path_Ledger']
        self.assertTrue(sheet.protection.sheet)
        # A person may select cells, filter and resize rows and columns, as on every other sheet.
        self.assertEqual([getattr(sheet.protection, name) for name in (
            'selectLockedCells', 'selectUnlockedCells', 'autoFilter', 'formatRows', 'formatColumns')], [False] * 5)
        self.assertIsNone(sheet.protection.password)
        self.assertEqual([cell.coordinate for row in sheet for cell in row if not cell.protection.locked], ['B3'])
        self.assertEqual(sheet['B3'].value, 1)
        self.assertEqual(sheet.freeze_panes, 'A7')
        self.assertEqual(sheet.data_validations.count, 1)
        self.assertEqual(str(sheet.data_validations.dataValidation[0].sqref), 'B3')
        validation = sheet.data_validations.dataValidation[0].formula1
        self.assertLessEqual(len(validation), 255)
        self.assertIn('$K$4', validation)
        self.assertIn('Risk_Data!$Z$10', sheet['K4'].value)
        self.assertTrue(sheet.column_dimensions['K'].hidden)
        self.assertEqual(sheet.column_dimensions['K'].max, 14)
        for label in ('Engine_ViewContext', 'Engine_Out_Path_Ledger'):
            title, address = next(book.defined_names[label].destinations)
            self.assertEqual(title, 'Path_Ledger')
            self.assertTrue(all(c.value is None and c.protection.locked for r in sheet[address] for c in r))
        self.assertEqual([c.value for c in sheet[6][:8]], ['Age', 'Year', 'Opening (nominal)', 'Closing (real)',
                                                           'Closing (nominal)', 'Shortfall (real)', 'Cut (real)', 'Short (1 = yes)'])
        self.assertIn('View path on Summary', sheet['A2'].value)
        self.assertEqual(sheet['C3'].hyperlink.location, 'Summary!M3')
        self.assertIsNone(sheet['C3'].hyperlink.target)
        self.assertTrue(sheet['E3'].value.startswith('='))
        self.assertIn('$K$3', sheet['E3'].value)
        self.assertNotIn('B3', sheet['E3'].value)
        self.assertIn('stale', sheet['A4'].value)
        self.assertEqual(sheet.conditional_formatting['A7:H131'][0].formula, ['$H$3<>"current"'])
        self.assertEqual(book['Risk_Data']['Z8'].value, KEY)

    def test_state_checks_saved_identity_not_the_new_request(self) -> None:
        formula = load_workbook(isolated())['Path_Ledger']['H3'].value
        self.assertEqual(formula, '=' + view.status_formula())
        for literal in ('"none"', '"current"', '"stale"', 'Engine_BaseStatus', 'Engine_MarketStatus',
                        'Engine_LiveMarketContext', 'EXACT($L$3,Risk_Data!$Z$8)', 'SIGN($M$3-Risk_Data!$Z$10)',
                        'SIGN($N$3-Risk_Data!$Z$11)', 'SIGN($K$3-INT($K$3))', 'COUNTA($A$7:$H$131)',
                        '2001', '2013', '2101', '2113', '2201', '2207'):
            self.assertIn(literal, formula)
        end_age = 'INDEX(Engine_Out_MarketTrials,MATCH($K$3,Engine_Out_MarketIDs,0),32)'
        self.assertIn(f'ISNUMBER({end_age})', formula)
        self.assertIn(f'SIGN({end_age}-Engine_FirstAge-COUNT($A$7:$A$131))=0', formula)
        self.assertIn('SIGN(INDEX($A$7:$A$131,MAX(1,COUNT($A$7:$A$131)))-Engine_FirstAge-COUNT($A$7:$A$131))=0', formula)
        self.assertNotIn('$B$3', formula)
        self.assertLess(len(formula), 8192)

    def test_reader_rebinds_and_checks_the_frozen_trial(self) -> None:
        module = next(m for m in ENGINE if m.name == 'EngineViewRead')
        self.assertEqual(module.kind, 'excel')
        source = module.path.read_text('ascii')
        self.assertIn(view.reader_mapping(), source)
        self.assertNotIn('Engine_ViewContext', source)
        for phrase in ('EngineMarket_Position(', 'EngineViewRead_Load ', 'EngineViewRead_Check(', 'vbDouble',
                       'EngineSheetRead_MarketArea("Engine_Out_MarketHeader")', 'EngineSheetRead_MarketArea("Engine_Out_MarketIDs")',
                       'EngineSheetRead_MarketArea("Engine_Out_MarketTrials")', 'vbBinaryCompare', '.Formula', '.Value2'):
            self.assertIn(phrase, source)
        for phrase in ('Application.', 'ActiveWorkbook', 'DoEvents', '.Select', 'ThisWorkbook'):
            self.assertNotIn(phrase, source)


class ViewStatusInCalc(status.CalcTestCase):
    def test_status_after_reopening_and_editing_the_selector(self) -> None:
        """Evaluate copies of the generated marker on a single disposable sheet per variant."""
        book = load_workbook(isolated())
        base = book['Path_Ledger']
        # A stress can outlive the ordinary trial. A complete but shortened prefix is still stale.
        extra_year = {f'{col}8': 1 for col in 'BCDEFGH'} | {'A8': 125}
        cases = [
            ('none', {}), ('stale', {'A7': 1}), ('current', {'B3': 1002}), ('current', {'K3': 1002}),
            ('current', {'K3': 2101}), ('current', {'K3': 2207}), ('stale', {'K3': 3}), ('stale', {'K3': 1003}),
            ('stale', {'K3': 2014}), ('stale', {'K3': 1.5}), ('stale', {'K3': '1'}), ('stale', {'K3': None}),
            ('stale', {'L3': KEY.lower()}), ('stale', {'M3': 1}), ('stale', {'N3': 0}), ('stale', {'H7': None}),
            ('stale', {'A9': 99}), ('stale', {'L3': None}),
            ('stale', {'K3': 2001}), ('current', {'K3': 2001, **extra_year}),
            ('stale', extra_year), ('stale', {'A7': 125}), ('stale', {'K3': 2002}),
        ]
        for i, (expected, changes) in enumerate(cases):
            copy = book.copy_worksheet(base)
            copy.title = f'Case{i}'
            if i >= 2:
                for col, value in zip('KLMN', [1, KEY, 2, 137], strict=True):
                    copy[f'{col}3'] = value
                for col in 'ABCDEFGH':
                    copy[f'{col}7'] = 124 if col == 'A' else 1
            for address, value in changes.items():
                copy[address] = value
        path = self.scratch / 'markers.xlsx'
        book.save(path)
        read = load_workbook(self.recalculated(path), data_only=True)
        for i, (expected, _) in enumerate(cases):
            self.assertEqual(read[f'Case{i}']['H3'].value, expected, i)
        self.assertEqual(read['Case2']['E3'].value, 1)
        book['Risk_Data']['Z1'] = 'stale'
        path = self.scratch / 'stale.xlsx'
        book.save(path)
        stale = load_workbook(self.recalculated(path), data_only=True)
        self.assertEqual(stale['Case2']['H3'].value, 'stale')
