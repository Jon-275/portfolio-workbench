"""Check the engine packager with small fictional engine modules.

Invariants:

1. The project holds every listed engine module and nothing else, and each module equals
   its own source.
2. An engine module is refused if it breaks a port rule, shares a public name with
   another module, or spells an identifier in a casing another module does not use.
3. Every earlier protection still applies to every module.
4. An engine module cannot take the name of a document module.

The old runner is deleted (cutover unit K9-4), so nothing here packages a module beside it.
"""
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import Workbook
from pyopenvba import ExcelFile
from pyopenvba.cfb import CFB

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tools'))

import package_macro as packager
from package_macro import package_engine_candidate, verify_engine_candidate
import vba_modules
from vba_modules import VbaModule

KERNEL = '''Attribute VB_Name = "SampleKernel"
Option Explicit

' Return twice the amount.
Public Function SampleTwice(ByVal sampleAmount As Double) As Double
    SampleTwice = sampleAmount + sampleAmount
End Function
'''
SHEET = '''Attribute VB_Name = "SampleSheet"
Option Explicit

' Write twice the sample amount to the first cell.
Public Sub SampleWrite()
    Dim sampleAmount As Double
    sampleAmount = SampleTwice(2)
    ThisWorkbook.Worksheets(1).Range("A1").Value2 = sampleAmount
End Sub
'''

class EnginePackagingTests(unittest.TestCase):
    def setUp(self) -> None:
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        book = Workbook()
        book.active.title = 'Engine_State'
        book.save(self.root / 'example.xlsx')
        book.close()
        self.engine = (VbaModule('SampleKernel', self.root / 'SampleKernel.bas', 'kernel'),
                       VbaModule('SampleSheet', self.root / 'SampleSheet.bas', 'excel'))
        self.write(KERNEL, SHEET)
        patcher = patch.object(vba_modules, 'ENGINE', self.engine)
        patcher.start()
        self.addCleanup(patcher.stop)
        self.count = 0

    def write(self, kernel: str, sheet: str) -> None:
        """Write the two fictional engine sources."""
        self.engine[0].path.write_text(kernel, encoding='ascii')
        self.engine[1].path.write_text(sheet, encoding='ascii')

    def package(self) -> Path:
        """Package the blank workbook into a new file and return it."""
        self.count += 1
        destination = self.root / f'example-{self.count}.xlsm'
        package_engine_candidate(self.root / 'example.xlsx', destination)
        return destination

    def refused(self, error: str) -> None:
        """Require the package to fail with the error and leave no workbook."""
        with self.assertRaisesRegex(ValueError, error):
            self.package()
        self.assertEqual(list(self.root.glob('*.xlsm')), [])

    @staticmethod
    def modules(path: Path) -> dict[str, str]:
        """Read the embedded module texts."""
        with ExcelFile(path) as workbook:
            return dict(workbook.vba_modules())

    def test_engine_package_adds_each_module_as_its_own_source(self) -> None:
        packaged = self.package()
        modules = self.modules(packaged)
        from review_seam import assert_unarmed
        assert_unarmed(modules)
        self.assertEqual(set(modules), {'SampleKernel', 'SampleSheet', 'ThisWorkbook', 'Sheet1'})
        self.assertEqual(modules['SampleKernel'].splitlines(), KERNEL.splitlines())
        self.assertEqual(modules['SampleSheet'].splitlines(), SHEET.splitlines())
        verify_engine_candidate(packaged)

    def test_each_engine_module_is_compared_with_its_own_source(self) -> None:
        packaged = self.package()
        self.write(KERNEL, SHEET.replace('SampleTwice(2)', 'SampleTwice(4)'))
        with self.assertRaisesRegex(ValueError, 'embedded module SampleSheet differs from its source'):
            verify_engine_candidate(packaged)
        self.write(KERNEL.replace('twice the amount', 'two times the amount'), SHEET)
        with self.assertRaisesRegex(ValueError, 'embedded module SampleKernel differs from its source'):
            verify_engine_candidate(packaged)
        self.write(KERNEL, SHEET)
        verify_engine_candidate(packaged)

    def test_a_module_outside_the_list_is_refused(self) -> None:
        packaged = self.package()
        with patch.object(vba_modules, 'ENGINE', self.engine[:1]):
            with self.assertRaisesRegex(ValueError, 'unexpected records'):
                verify_engine_candidate(packaged)
            with patch.object(packager, 'audit_project_metadata'):
                with self.assertRaisesRegex(ValueError, 'unexpected modules or forms'):
                    verify_engine_candidate(packaged)

    def test_what_excel_adds_to_a_project_is_refused_in_a_build(self) -> None:
        """Only the check of an Excel save admits the compiled copies. A build or a release file may not have them."""
        packaged = self.package()
        saved = packaged.with_name('saved.xlsm')
        with ZipFile(packaged) as built, ZipFile(saved, 'w') as output:
            for name in built.namelist():
                data = built.read(name)
                if name == 'xl/vbaProject.bin':
                    project = CFB.from_bytes(data)
                    project.add_stream_at(('VBA',), '__SRP_1a', b'Excel cache')
                    data = project.to_bytes()
                output.writestr(name, data)
        verify_engine_candidate(saved, excel_saved=True)
        with self.assertRaisesRegex(ValueError, 'unexpected records'):
            verify_engine_candidate(saved)

    def test_a_workbook_without_the_state_sheet_is_refused(self) -> None:
        book = Workbook()
        book.save(self.root / 'plain.xlsx')
        book.close()
        with self.assertRaisesRegex(ValueError, 'must have its Engine_State sheet'):
            package_engine_candidate(self.root / 'plain.xlsx', self.root / 'plain.xlsm')
        self.assertEqual(list(self.root.glob('*.xlsm')), [])

    def test_an_engine_module_that_breaks_a_port_rule_is_refused(self) -> None:
        self.write(KERNEL.replace('sampleAmount + sampleAmount', 'IIf(sampleAmount > 0, sampleAmount, 0)'), SHEET)
        self.refused('SampleKernel breaks the VBA port rules. 1 findings: SampleKernel:6: rule 6')
        # The kernel rules follow the module's kind: the same sheet access is allowed in the Excel-only module.
        self.write(KERNEL.replace('SampleTwice = sampleAmount + sampleAmount',
                                  'SampleTwice = ThisWorkbook.Worksheets(1).Range("A1").Value2'), SHEET)
        self.refused('SampleKernel breaks the VBA port rules. 3 findings')

    def test_a_public_procedure_name_in_two_modules_is_refused(self) -> None:
        duplicate = SHEET + "\n' Return the amount.\nPublic Function SampleTwice(ByVal other As Double) As Double\nEnd Function\n"
        self.write(KERNEL, duplicate)
        self.refused('cannot be packaged together. 2 findings: SampleKernel:5: public-name')
        private = duplicate.replace('Public Function SampleTwice', 'Private Function SampleTwice')
        self.write(KERNEL, private.replace('SampleTwice(2)', '2'))
        self.package()

    def test_an_identifier_with_two_casings_is_refused(self) -> None:
        self.write(KERNEL, SHEET.replace('sampleAmount', 'SampleAmount'))
        self.refused('cannot be packaged together. 2 findings: SampleKernel:5: casing: .*SampleAmount, sampleAmount')
        self.write(KERNEL, SHEET)
        self.package()

    def test_an_engine_module_cannot_take_the_name_of_a_document_module(self) -> None:
        packaged = self.package()
        documents = {'ThisWorkbook', 'Sheet1'}
        with self.assertRaisesRegex(ValueError, 'unexpected modules or forms'):
            packager._audit_modules(packaged, documents | {'SampleSheet'}, {'SampleKernel': KERNEL, 'SampleSheet': SHEET})
        packager._audit_modules(packaged, documents, {'SampleKernel': KERNEL, 'SampleSheet': SHEET})

    def test_earlier_protections_apply_to_each_engine_module(self) -> None:
        self.write(KERNEL + "\n' Repeat the name.\nPrivate Sub sampletwice()\nEnd Sub\n", SHEET)
        self.refused('duplicate VBA procedure')
        self.write(KERNEL, SHEET.replace('Dim sampleAmount As Double', 'Dim sampleAmount As Double, tAb As Double'))
        self.refused('reserved VBA variable name')
        self.write(KERNEL.replace('Attribute VB_Name = "SampleKernel"', 'Attribute VB_Name = "Other"'), SHEET)
        self.refused('SampleKernel must start with its own Attribute VB_Name line')
        self.engine[0].path.write_text(KERNEL.replace('twice', 'twic\u00e9'), encoding='latin-1')
        with self.assertRaises(UnicodeDecodeError):
            self.package()
        self.assertEqual(list(self.root.glob('*.xlsm')), [])

    def test_document_modules_stay_empty_and_references_stay_approved(self) -> None:
        packaged = self.package()
        real = ExcelFile.vba_modules

        def with_sheet_code(workbook: ExcelFile) -> dict[str, str]:
            """Return the embedded modules with one line of code in a worksheet module."""
            modules = dict(real(workbook))
            modules['Sheet1'] += '\r\nPublic Sub SampleEvent()\r\nEnd Sub\r\n'
            return modules

        with patch.object(ExcelFile, 'vba_modules', with_sheet_code):
            with self.assertRaisesRegex(ValueError, 'Unexpected code in a workbook or worksheet module'):
                verify_engine_candidate(packaged)
        with patch.object(ExcelFile, 'references', lambda workbook: []):
            with self.assertRaisesRegex(ValueError, 'Unexpected library reference'):
                verify_engine_candidate(packaged)
        with patch.object(ExcelFile, 'forms', lambda workbook: ['SampleForm']):
            with self.assertRaisesRegex(ValueError, 'unexpected modules or forms'):
                verify_engine_candidate(packaged)


class ModuleListTests(unittest.TestCase):
    def test_engine_and_harness_lists(self) -> None:
        self.assertEqual([(module.name, module.kind) for module in vba_modules.ENGINE], [
            ('EngineTypes', 'kernel'), ('EngineFactFields', 'kernel'), ('EngineInputs', 'kernel'),
            ('EnginePlan', 'kernel'), ('EngineFacts', 'kernel'), ('EnginePolicy', 'kernel'),
            ('EngineStatePolicy', 'kernel'), ('EngineKernel', 'kernel'),
            ('EngineSchedule', 'kernel'), ('EngineDecimal', 'kernel'), ('EngineState', 'kernel'), ('EngineQuote', 'kernel'),
            ('EngineMath', 'kernel'), ('EngineLegal', 'kernel'), ('EngineWalk', 'kernel'), ('EngineFunding', 'kernel'),
            ('EngineYear', 'kernel'), ('EngineSettle', 'kernel'), ('EngineLedgerFields', 'kernel'), ('EngineLedger', 'kernel'), ('EngineRandom', 'kernel'), ('EnginePaths', 'kernel'), ('EngineMarket', 'kernel'), ('EngineConversion', 'kernel'), ('EngineSocialSecurity', 'kernel'), ('EngineMarketRows', 'excel'), ('EngineMarketNotice', 'excel'), ('EngineFunds', 'excel'), ('EngineSheetRead', 'excel'), ('EngineCompare', 'excel'), ('EngineViewRead', 'excel'), ('EngineRunner', 'excel'),
            ('EngineWriter', 'excel'),
        ])
        self.assertEqual([(module.name, module.kind) for module in vba_modules.HARNESS],
                         [('ParityCodec', 'harness'), ('ParityHarness', 'harness'), ('ParityLoader', 'harness'),
                          ('ParityFacts', 'harness'), ('ParityQuote', 'harness'), ('ParityFunding', 'harness'),
                          ('ParityMarket', 'harness'), ('ParityConversion', 'harness'), ('ParityFunds', 'harness')])
        # Every listed module has its source: none is marked as not written yet.
        self.assertEqual([module.name for module in (*vba_modules.ENGINE, *vba_modules.HARNESS) if module.pending], [])
        for module in (*vba_modules.ENGINE, *vba_modules.HARNESS):
            self.assertTrue(module.path.is_file(), module.name)
        # Only the loader, the facts, quote, funding and market modes name the engine, so only they are kept out of a
        # profile that has no engine module.
        self.assertEqual([module.name for module in (*vba_modules.ENGINE, *vba_modules.HARNESS) if module.needs_engine],
                         ['ParityLoader', 'ParityFacts', 'ParityQuote', 'ParityFunding', 'ParityMarket', 'ParityConversion', 'ParityFunds'])
        self.assertFalse(VbaModule('Sample', ROOT / 'Sample.bas', 'kernel').pending)
        names = [module.name for module in (*vba_modules.ENGINE, *vba_modules.HARNESS)]
        self.assertEqual(len(names), len(set(names)))
        self.assertNotIn('MarketRiskRunner', names)
        for module in (*vba_modules.ENGINE, *vba_modules.HARNESS):
            self.assertEqual(module.path.name, f'{module.name}.bas')
            self.assertTrue(module.path.is_relative_to(ROOT / 'tools' / 'vba'))
            self.assertNotEqual(module.path.parent, ROOT / 'tools' / 'vba')

    def test_sources_are_read_as_strict_ascii_and_named_once(self) -> None:
        with TemporaryDirectory() as directory:
            path = Path(directory) / 'Sample.bas'
            path.write_text('Option Explicit\n', encoding='ascii')
            module = VbaModule('Sample', path, 'kernel')
            self.assertEqual(vba_modules.sources((module,)), {'Sample': 'Option Explicit\n'})
            with self.assertRaisesRegex(ValueError, 'names Sample twice'):
                vba_modules.sources((module, module))
            path.write_text("' café\n", encoding='utf-8')
            with self.assertRaises(UnicodeDecodeError):
                vba_modules.sources((module,))


if __name__ == '__main__':
    unittest.main()
