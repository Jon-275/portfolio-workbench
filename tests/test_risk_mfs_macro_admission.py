"""The one-year MFS diagnostic is isolated from the workbook macros."""

from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from zipfile import ZipFile

from package_macro import package_engine_candidate, verify_engine_candidate


class DiagnosticAdmissionTest(TestCase):
    def test_rejects_each_reserved_sheet_or_the_marker(self) -> None:
        """Partial layout changes cannot make the diagnostic eligible for VBA."""
        sheet_xml = lambda name: f'<sheets><sheet name="{name}"/></sheets>'
        neutral_sheets = sheet_xml('Renamed worksheet')
        defined_name = '<definedNames><definedName name="_MFS_Diagnostic_v1">Sheet1!B2</definedName></definedNames>'
        cases = {
            'marker only': neutral_sheets + defined_name,
            'diagnostic sheet only': sheet_xml('MFS Diagnostic'),
            'inputs only': sheet_xml('MFS Inputs'),
            'returns only': sheet_xml('mfs returns'),
            'audit only': sheet_xml('MFS Audit'),
        }
        with TemporaryDirectory() as folder:
            source, output = (Path(folder, f'diagnostic.{extension}') for extension in ('xlsx', 'xlsm'))
            for fixture, content in cases.items():
                with ZipFile(source, 'w') as archive:
                    archive.writestr('xl/workbook.xml', f'<workbook>{content}</workbook>')
                with self.subTest(fixture=fixture):
                    with self.assertRaisesRegex(ValueError, 'one-year MFS diagnostic'):
                        package_engine_candidate(source, output)
                    with self.assertRaisesRegex(ValueError, 'one-year MFS diagnostic'):
                        verify_engine_candidate(source)
                    self.assertFalse(output.exists())
