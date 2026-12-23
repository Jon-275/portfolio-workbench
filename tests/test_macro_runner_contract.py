"""Check what the packager refuses in a VBA project: its binary records, its document links and its declarations.

These checks read the project of the published v1.7.0 workbook and small fictional sources. The
tests of the old runner's own source left with it (cutover unit K9-4).
"""
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import Workbook
from pyopenvba.cfb import CFB
from pyopenvba.vba import compress, decompress

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tools'))

from fresh_risk_fixture import fresh_formula_workbook
from package_macro import _vba_codenames, audit_project_metadata
from vba_declarations import audit_vba_declarations, desktop_vba


class MacroPublicationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with ZipFile(fresh_formula_workbook()) as archive:
            cls.payload = archive.read('xl/vbaProject.bin')
            book = ElementTree.fromstring(archive.read('xl/workbook.xml'))
        sheet_count = len(book.find('{*}sheets'))
        cls.module_names = {'ThisWorkbook', 'MarketRiskRunner',
                            *(f'Sheet{i}' for i in range(1, sheet_count + 1))}

    def test_rejects_extra_binary_records_at_each_level(self):
        for path, is_storage in (((), False), ((), True), (('VBA',), False), (('VBA',), True)):
            with self.subTest(path=path, is_storage=is_storage):
                project = CFB.from_bytes(self.payload)
                if is_storage:
                    project.add_substorage_at(path, 'Unexpected')
                else:
                    project.add_stream_at(path, 'Unexpected', b'')
                with self.assertRaisesRegex(ValueError, 'unexpected records'):
                    audit_project_metadata(project.to_bytes(), self.module_names)

    def test_excel_cache_is_admitted_only_when_auditing_a_desktop_save(self) -> None:
        """Keep the published project strict and reject unknown or personal cached data."""
        project = CFB.from_bytes(self.payload)
        project.add_stream_at(('VBA',), '__SRP_1a', b'Excel cache')
        payload = project.to_bytes()
        audit_project_metadata(payload, self.module_names, excel_saved=True)
        with self.assertRaisesRegex(ValueError, 'unexpected records'):
            audit_project_metadata(payload, self.module_names)
        project.write_stream_at(('VBA',), '__SRP_1a', b'/Users/Example')
        with self.assertRaisesRegex(ValueError, 'local profile path'):
            audit_project_metadata(project.to_bytes(), self.module_names, excel_saved=True)
        project.add_stream_at(('VBA',), '__SRP_custom', b'Unknown')
        with self.assertRaisesRegex(ValueError, 'unexpected records'):
            audit_project_metadata(project.to_bytes(), self.module_names, excel_saved=True)

    def test_codenames_identify_document_modules_by_actual_sheet(self) -> None:
        """Keep each sheet bound to the reviewed document module."""
        with TemporaryDirectory() as directory:
            path = Path(directory) / 'document-modules.xlsx'
            with self.subTest(mode='ordinary'):
                book = Workbook()
                book.code_name = 'ThisWorkbook'
                sheet = book.active
                sheet.title = 'Plan'
                sheet.sheet_properties.codeName = 'Sheet1'
                review = book.create_sheet('Review')
                review.sheet_properties.codeName = 'Sheet2'
                book.save(path)
                with ZipFile(path) as archive:
                    self.assertEqual(_vba_codenames(archive),
                                     {'': 'ThisWorkbook', 'Plan': 'Sheet1', 'Review': 'Sheet2'})
            with self.subTest(mode='duplicated worksheet document module'):
                review.sheet_properties.codeName = 'Sheet1'
                book.save(path)
                with ZipFile(path) as archive, self.assertRaisesRegex(ValueError, 'document link for Review'):
                    _vba_codenames(archive)
            with self.subTest(mode='swapped worksheet document modules'):
                sheet.sheet_properties.codeName = 'Sheet2'
                review.sheet_properties.codeName = 'Sheet1'
                book.save(path)
                with ZipFile(path) as archive, self.assertRaisesRegex(ValueError, 'document link for Plan'):
                    _vba_codenames(archive)
            with self.subTest(mode='unbound workbook document module'):
                book.code_name = None
                book.save(path)
                with ZipFile(path) as archive, self.assertRaisesRegex(ValueError, 'workbook codename'):
                    _vba_codenames(archive)
            book.close()

    def test_excel_case_normalization_preserves_literal_and_unknown_text(self) -> None:
        """Accept only the named casing rewrites in a saved runner source."""
        source_built = 'entry.Offset(1).Rows.Count: value = Right$("Offset", 3)'
        excel_saved = 'entry.offset(1).rows.count: value = right$("Offset", 3)'
        context = {'ordered': True, 'shared': True, 'retirement': True}
        self.assertEqual(desktop_vba(source_built, **context), desktop_vba(excel_saved, **context))
        self.assertNotEqual(desktop_vba(source_built, **context),
                            desktop_vba(excel_saved.replace('"Offset"', '"offset"'), **context))
        self.assertNotEqual(desktop_vba(source_built, **context),
                            desktop_vba(excel_saved.replace('.offset(1)', '.offset(2)'), **context))

    def test_rejects_profile_text_in_a_permitted_binary_record(self):
        for sample in ('/HOME/Example', r'C:\Users\Example', 'Macintosh HD:Users:Example'):
            for encoding in ('ascii', 'utf-16le', 'utf-16be'):
                with self.subTest(sample=sample, encoding=encoding):
                    project = CFB.from_bytes(self.payload)
                    original = project.get_stream_at((), 'PROJECTwm')
                    project.write_stream_at((), 'PROJECTwm', original + sample.encode(encoding))
                    with self.assertRaisesRegex(ValueError, 'local profile path'):
                        audit_project_metadata(project.to_bytes(), self.module_names)

    def test_rejects_profile_text_visible_only_after_directory_decompression(self):
        for encoding in ('ascii', 'utf-16le', 'utf-16be'):
            with self.subTest(encoding=encoding):
                project = CFB.from_bytes(self.payload)
                directory = decompress(project.get_stream_at(('VBA',), 'dir'))
                # Repeated pieces cause compression to split the complete path marker.
                sample = 'zzzz/Us**ers/*zz/Users/Example'.encode(encoding)
                project.write_stream_at(('VBA',), 'dir', compress(directory + sample))
                payload = project.to_bytes()
                self.assertNotIn('/users/'.encode(encoding), payload.lower())
                with self.assertRaisesRegex(ValueError, 'local profile path'):
                    audit_project_metadata(payload, self.module_names)


class MacroDeclarationTests(unittest.TestCase):
    def test_packaging_refuses_the_two_compile_defects_before_publishing(self) -> None:
        samples = (
            ('Private Function AuditBlank() As Boolean\nEnd Function\n'
             'Public Sub auditblank()\nEnd Sub', 'duplicate VBA procedure'),
            ('Private Sub LookupNative()\nDim dims(1 To 2, 1 To 3), _\n'
             '    tAb As Variant\nEnd Sub', 'reserved VBA variable name'),
            ('Private Function ViewDigits(ByVal amount As Double, _\n'
             '    ByRef sCaLe As Long, ByRef shortened As Boolean) As Double\nEnd Function',
             'reserved VBA parameter name'),
            ('Public Sub Output(Optional ByVal total As Double = 1, Optional Tab As Integer = 2)\nEnd Sub',
             'reserved VBA parameter name'),
        )
        # The packager runs this check on each module before it publishes a workbook.
        for source, error in samples:
            with self.subTest(error=error), self.assertRaisesRegex(ValueError, error):
                audit_vba_declarations('Attribute VB_Name = "Sample"\n' + source + '\n')

    def test_conditional_declarations_are_compared_on_each_target(self):
        source = """#If Mac Then
Private Sub DetectHost()
End Sub
#ElseIf Win64 Then
Private Sub DetectHost()
End Sub
#Else
Private Sub DetectHost()
End Sub
#End If
"""
        audit_vba_declarations(source)
        for inactive_marker in ('#If Mac Then', '#ElseIf Win64 Then', '#Else\n'):
            with self.subTest(branch=inactive_marker):
                duplicate = source.replace(inactive_marker, inactive_marker + '\nPrivate Function detectHost()\nEnd Function\n')
                with self.assertRaisesRegex(ValueError, 'duplicate VBA procedure'):
                    audit_vba_declarations(duplicate)

    def test_valid_names_attributes_and_distinct_property_accessors(self):
        source = """Attribute VB_Name = "Settings"
Private Type Holder
    Tab As Variant
End Type
Public Property Get Item() As Variant
Attribute Item.VB_Description = "Dim Tab: Public Sub Item()"
End Property
Public Property Let Item(ByVal value As Variant)
End Property
Public Property Set Item(ByVal value As Object)
End Property
Private Sub ReadTable(ByRef [Scale] As Long, Optional ByVal labelText As String = "ByRef Tab")
    Dim mode As Long, year As Integer
    Dim [Tab] As Variant
    Dim tableRange(1 To 3, 1 To 2), _
        threshold As Double
    Rem Dim Tab: Public Sub Item()
    Print #1, Tab(2)
End Sub
"""
        audit_vba_declarations(source)
        with self.assertRaisesRegex(ValueError, 'duplicate VBA procedure'):
            audit_vba_declarations(source + 'Private Property Get ITEM() As Variant\nEnd Property')
        with self.assertRaisesRegex(ValueError, 'duplicate VBA procedure'):
            audit_vba_declarations(source + 'Private Function ITEM() As Variant\nEnd Function')

    def test_custom_directives_leave_unconditional_errors_visible(self):
        source = """#Const Custom = 1 + 2
#If Custom Then
Private Sub Alternate()
End Sub
#Else
Private Sub Alternate()
End Sub
#End If
"""
        with self.assertWarnsRegex(UserWarning, 'Conditional VBA declarations require Excel'):
            audit_vba_declarations(source)
        with self.assertWarns(UserWarning), self.assertRaisesRegex(ValueError, 'reserved VBA variable name'):
            audit_vba_declarations(source + 'Private Sub Work()\nDim Spc As Double\nEnd Sub')
        with self.assertRaisesRegex(ValueError, 'Unclosed #If'):
            audit_vba_declarations(source.removesuffix('#End If\n'))


if __name__ == '__main__':
    unittest.main()
