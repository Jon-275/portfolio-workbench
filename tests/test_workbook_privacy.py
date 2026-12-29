"""Reject private content even when a workbook's checksum is approved."""

from pathlib import Path
from hashlib import sha256
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from contextlib import redirect_stderr, redirect_stdout
from io import BytesIO, StringIO
import re
from xml.etree import ElementTree as E
from zipfile import ZipFile

from lxml import etree

from release_workbook import EngineReleaseReceipt, ReleaseWorkbookReceipt
import workbook_metadata
import workbook_privacy
from workbook_privacy import audit_fixture, audit_package, audit_start_here
from fresh_risk_fixture import fresh_risk_workbook, published_workbook
from check_workbook_commit import ENGINE_ACTIONS, check_sample_workbook, main as check_index, summary_actions
from start_here import CONTENT
from xlsx_read import Cell, Sheet, Workbook, address_parts, sheet_parts


ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / 'workbook/build-template.xlsx'
X = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'


class WorkbookPrivacyTests(unittest.TestCase):
    def test_tracked_audit_checks_unchanged_files_and_requires_both_artifacts(self):
        required = b'workbook/build-template.xlsx\0workbook/portfolioworkbench-model.xlsm\0'
        for listing, message in ((b'README.md\0', 'both the shared workbook'),
                                 (b'personal.xlsx\0' + required, 'Keep extra workbook copies')):
            with self.subTest(listing=listing), patch('check_workbook_commit.git', return_value=listing) as git:
                errors = StringIO()
                with redirect_stderr(errors):
                    self.assertEqual(check_index(tracked=True), 1)
                git.assert_called_once_with('ls-files', '--cached', '-z')
                self.assertIn(message, errors.getvalue())

    def copy_with(self, directory, changes, source_path=TEMPLATE):
        destination = Path(directory) / 'changed.xlsx'
        with ZipFile(source_path) as source, ZipFile(destination, 'w') as output:
            for entry in source.infolist():
                output.writestr(entry, changes.pop(entry.filename, source.read(entry)))
            for part, payload in changes.items():
                output.writestr(part, payload)
        return destination

    def test_release_workbook_saves_without_the_privacy_prompt(self):
        """Excel for Mac asks about personal information on every save when filterPrivacy is set."""
        with ZipFile(ROOT / 'workbook/portfolioworkbench-model.xlsm') as archive:
            properties = E.fromstring(archive.read('xl/workbook.xml')).find(X + 'workbookPr')
        self.assertIsNotNone(properties)
        self.assertNotIn('filterPrivacy', properties.attrib)

    def test_clean_metadata_drops_the_template_privacy_flag(self):
        """The template sets filterPrivacy; the packaged workbook must not inherit it."""
        with ZipFile(TEMPLATE) as archive:
            workbook = etree.fromstring(archive.read('xl/workbook.xml'))
            self.assertEqual(workbook.find(X + 'workbookPr').get('filterPrivacy'), '1')
            app = etree.fromstring(archive.read('docProps/app.xml'))
            content_types = etree.fromstring(archive.read('[Content_Types].xml'))
            relationships = etree.fromstring(archive.read('xl/_rels/workbook.xml.rels'))
            workbook_metadata.clean_metadata(archive, workbook, app, content_types, relationships, {})
        self.assertNotIn('filterPrivacy', workbook.find(X + 'workbookPr').attrib)

    def test_saved_summary_buttons_call_the_macro_on_their_label(self):
        """The engine build shows its four labeled actions; a detached, swapped or hidden button is caught."""
        release = fresh_risk_workbook()
        self.assertEqual(summary_actions(release), ENGINE_ACTIONS)
        with ZipFile(release) as archive:
            summary = sheet_parts(archive)['Summary']
            sheet = E.fromstring(archive.read(summary))
            drawing_part, = [part for part in archive.namelist()
                             if part.startswith('xl/drawings/') and part.endswith('.xml')
                             and b'[0]!CalculateMarket' in archive.read(part)]
            drawing = E.fromstring(archive.read(drawing_part))
        sheet.remove(sheet.find(X + 'drawing'))
        controls = [shape for shape in drawing.findall('.//{*}sp') if shape.get('macro')]
        self.assertEqual(len(controls), len(ENGINE_ACTIONS))
        run, cancel = controls[:2]
        run_action, cancel_action = run.get('macro'), cancel.get('macro')
        run.set('macro', cancel_action)
        cancel.set('macro', run_action)
        # A swapped pair is still two labeled actions, so it is caught by the comparison, not by a refusal.
        cases = [('detached', {summary: E.tostring(sheet)}, 'button drawing'),
                 ('swapped', {drawing_part: E.tostring(drawing)}, None)]
        run.set('macro', run_action)
        cancel.set('macro', cancel_action)
        cancel.find('{*}nvSpPr/{*}cNvPr').set('hidden', '1')
        cases.append(('hidden', {drawing_part: E.tostring(drawing)}, 'visible, labeled action'))
        for name, changes, diagnostic in cases:
            with self.subTest(name=name), TemporaryDirectory() as directory:
                changed = self.copy_with(directory, changes, release)
                if diagnostic is None:
                    self.assertNotEqual(summary_actions(changed), ENGINE_ACTIONS)
                else:
                    with self.assertRaisesRegex(ValueError, diagnostic):
                        summary_actions(changed)

    def change_cell(self, sheet, address, value, source_path=TEMPLATE):
        with ZipFile(source_path) as source:
            part = sheet_parts(source)[sheet]
            root = E.fromstring(source.read(part))
        cell = root.find(f".//{X}c[@r='{address}']")
        self.assertIsNotNone(cell)
        for node in list(cell):
            cell.remove(node)
        if isinstance(value, str):
            cell.set('t', 'inlineStr')
            E.SubElement(E.SubElement(cell, X + 'is'), X + 't').text = value
        else:
            cell.attrib.pop('t', None)
            E.SubElement(cell, X + 'v').text = str(value)
        return {part: E.tostring(root)}

    def test_clean_template_is_synthetic(self):
        audit_package(TEMPLATE, template=True)
        with Workbook(TEMPLATE) as workbook:
            audit_fixture(workbook)

    def test_personal_profile_text_is_rejected(self):
        with TemporaryDirectory() as directory:
            path = self.copy_with(directory, self.change_cell('Asset_Allocation', 'A33', 'Your plan: private example'))
            with self.assertRaisesRegex(ValueError, 'private profile'):
                audit_package(path, template=True)

    def test_changed_allocation_is_rejected(self):
        with TemporaryDirectory() as directory:
            path = self.copy_with(directory, self.change_cell('Asset_Allocation', 'B38', 0.123))
            with Workbook(path) as workbook, self.assertRaisesRegex(ValueError, 'synthetic'):
                audit_fixture(workbook)

    def test_private_scenario_value_is_rejected(self):
        with TemporaryDirectory() as directory:
            path = self.copy_with(directory, self.change_cell('Inputs', 'D25', 123456))
            with Workbook(path) as workbook, self.assertRaisesRegex(ValueError, 'synthetic'):
                audit_fixture(workbook)

    def test_introduction_rejects_private_data_or_formulas_anywhere(self):
        def put(sheet, address, value, formula=None):
            row, col = address_parts(address)
            sheet.rows.setdefault(row, {})[col] = Cell(address, value, 's', formula)

        for address, value, formula in (('E27', 123456, None), ('G44', 'Household note', None),
                                        ('E30', None, '=Inputs!B12'), ('B3', 'Household name', None)):
            with self.subTest(cell=address):
                sheet = Sheet('Start Here')
                for location, (text, _) in CONTENT.items():
                    put(sheet, location, text)
                audit_start_here(sheet)
                put(sheet, address, value, formula)
                with self.assertRaisesRegex(ValueError, f'Start Here!{address}'):
                    audit_start_here(sheet)

    def introduction_with(self, source_path, content):
        with ZipFile(source_path) as source:
            part = sheet_parts(source)['Start Here']
            sheet = E.fromstring(source.read(part))
        for address, text in content.items():
            cell = sheet.find(f".//{X}c[@r='{address}']")
            cell.clear()
            cell.attrib.update(r=address, t='inlineStr')
            E.SubElement(E.SubElement(cell, X + 'is'), X + 't').text = text
        return {part: E.tostring(sheet)}

    def test_historical_introduction_requires_its_exact_package_bytes(self):
        with ZipFile(TEMPLATE) as source:
            book = E.fromstring(source.read('xl/workbook.xml'))
            legacy = book.find(f'.//{X}sheet[@name="README"]')
            legacy.set('name', 'Start Here')
            introduction = E.Element(X + 'worksheet')
            data = E.SubElement(introduction, X + 'sheetData')
            for address, text in workbook_privacy._V1_0_0_START_HERE.items():
                number, _ = address_parts(address)
                row = E.SubElement(data, X + 'row', r=str(number))
                cell = E.SubElement(row, X + 'c', r=address, t='inlineStr')
                E.SubElement(E.SubElement(cell, X + 'is'), X + 't').text = text
            changes = {'xl/workbook.xml': E.tostring(book),
                       sheet_parts(source)['README']: E.tostring(introduction)}
        with TemporaryDirectory() as directory:
            path = self.copy_with(directory, changes)
            digest = sha256(path.read_bytes()).hexdigest()
            with patch('workbook_privacy._V1_0_0_WORKBOOK_SHA256', digest):
                with Workbook(path) as workbook:
                    audit_fixture(workbook)
                with ZipFile(path, 'a') as archive:
                    archive.comment = b'The introduction is identical but the package changed.'
                with Workbook(path) as workbook, self.assertRaisesRegex(ValueError, 'Start Here!B3'):
                    audit_fixture(workbook)

    def test_unused_shared_string_is_rejected(self):
        with ZipFile(TEMPLATE) as source:
            root = E.fromstring(source.read('xl/sharedStrings.xml'))
        E.SubElement(E.SubElement(root, X + 'si'), X + 't').text = 'Stored only in the package'
        with TemporaryDirectory() as directory:
            path = self.copy_with(directory, {'xl/sharedStrings.xml': E.tostring(root)})
            with self.assertRaisesRegex(ValueError, 'unused or invalid'):
                audit_package(path, template=True)

    def test_inherited_metadata_is_rejected(self):
        with TemporaryDirectory() as directory:
            path = self.copy_with(directory, {'docProps/custom.xml': b'<Properties/>'})
            with self.assertRaisesRegex(ValueError, 'metadata'):
                audit_package(path, template=True)

    def test_template_formula_cache_is_rejected(self):
        with ZipFile(TEMPLATE) as source:
            part = sheet_parts(source)['Summary']
            root = E.fromstring(source.read(part))
        cell = next(cell for cell in root.iter(X + 'c') if cell.find(X + 'f') is not None)
        E.SubElement(cell, X + 'v').text = '123456'
        with TemporaryDirectory() as directory:
            path = self.copy_with(directory, {part: E.tostring(root)})
            with self.assertRaisesRegex(ValueError, 'cached financial'):
                audit_package(path, template=True)

    def test_extended_personal_properties_are_rejected(self):
        for name in ('Company', 'Manager'):
            with self.subTest(property=name), TemporaryDirectory() as directory:
                with ZipFile(TEMPLATE) as source:
                    root = E.fromstring(source.read('docProps/app.xml'))
                namespace = '{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}'
                E.SubElement(root, namespace + name).text = 'Example personal property'
                path = self.copy_with(directory, {'docProps/app.xml': E.tostring(root)})
                with self.assertRaisesRegex(ValueError, 'extended document'):
                    audit_package(path, template=True)

    def test_added_notes_outside_known_ranges_are_rejected(self):
        release = fresh_risk_workbook()
        with ZipFile(release) as source:
            part = sheet_parts(source)['Summary']
            root = E.fromstring(source.read(part))
        row = root.find(X + 'sheetData').find(X + 'row')
        cell = E.SubElement(row, X + 'c', r='M1', t='inlineStr')
        E.SubElement(E.SubElement(cell, X + 'is'), X + 't').text = 'Additional private note'
        changes = self.introduction_with(release, {address: text for address, (text, _) in CONTENT.items()})
        changes[part] = E.tostring(root)
        with TemporaryDirectory() as directory:
            path = self.copy_with(directory, changes, source_path=release)
            with self.assertRaisesRegex(ValueError, 'approved synthetic artifact'):
                check_sample_workbook(path)


class WorkbookNameTests(unittest.TestCase):
    """The commit check looks at every file type that can hold a workbook."""

    def test_templates_and_add_ins_are_workbooks_too(self) -> None:
        """A template or an add-in outside private/ is refused like any other extra workbook."""
        for name in ('workbook/copy.xltm', 'workbook/copy.xltx', 'tools/Copy.XLAM', 'workbook/copy.xlsm'):
            errors = StringIO()
            with (self.subTest(name=name), patch('check_workbook_commit.git', return_value=name.encode() + b'\0'),
                  redirect_stderr(errors)):
                self.assertEqual(check_index(), 1)
                self.assertIn('Keep extra workbook copies', errors.getvalue())


class EngineReleaseCommitTests(unittest.TestCase):
    """Only a release approved with an engine receipt may carry engine parts into a commit."""

    def index(self, release: bytes, template: bytes | None = None) -> tuple[int, str]:
        """Run the index check on a release and a template held in memory; return its exit code and its errors."""
        files = {'workbook/build-template.xlsx': TEMPLATE.read_bytes() if template is None else template,
                 'workbook/portfolioworkbench-model.xlsm': release}

        def git(*arguments: str) -> bytes:
            """Answer the three questions the check asks of the index."""
            if arguments[:2] == ('ls-files', '--cached'):
                return b''.join(name.encode() + b'\0' for name in files)
            if arguments[:2] == ('ls-files', '--stage'):
                return b'100644 ' + b'0' * 40 + b' 0\t' + arguments[-1].encode()
            return files[arguments[-1].removeprefix(':')]

        errors = StringIO()
        with patch('check_workbook_commit.git', git), redirect_stderr(errors), redirect_stdout(StringIO()):
            return check_index(tracked=True), errors.getvalue()

    def engine_file(self, source: Path) -> bytes:
        """Give a tracked workbook an engine sheet, which is all the refusal looks for."""
        made = BytesIO()
        with ZipFile(source) as original, ZipFile(made, 'w') as output:
            for entry in original.infolist():
                data = original.read(entry)
                if entry.filename == 'xl/workbook.xml':
                    data, renamed = re.subn(rb'(<(?:\w+:)?sheet [^>]*?name=")[^"]*', rb'\1Engine_State', data, count=1)
                    self.assertEqual(renamed, 1)
                output.writestr(entry, data)
        return made.getvalue()

    def approve(self, data: bytes, receipt: object) -> None:
        """Approve these bytes for this test only."""
        self.enterContext(patch.dict('release_workbook.APPROVED_WORKBOOKS', {sha256(data).hexdigest(): receipt}))

    def test_an_approved_engine_release_is_audited_and_admitted(self) -> None:
        """The engine audit and the sheet protection decide, not the v1.7.0 content of the file."""
        release = self.engine_file(published_workbook())
        self.approve(release, EngineReleaseReceipt('v1.8.0'))
        with (patch('check_workbook_commit.audit_engine_candidate', return_value=0) as audit,
              patch('check_workbook_commit.check_protection') as protection):
            self.assertEqual(self.index(release), (0, ''))
            self.assertEqual(audit.call_args.kwargs, {'shipped': True})
            protection.assert_called_once()
            protection.side_effect = ValueError('Summary is not protected.')
            self.assertIn('not protected', self.index(release)[1])
        # Without the stand-in the real audit reads this file, which has no engine modules, and refuses it.
        code, errors = self.index(release)
        self.assertEqual(code, 1)
        self.assertIn('failed its publication audit', errors)

    def test_an_engine_file_without_an_engine_receipt_is_refused(self) -> None:
        """An unapproved file, and one approved for the old runner, may not carry an engine sheet."""
        release = self.engine_file(published_workbook())
        for receipt in (None, ReleaseWorkbookReceipt(False, state_catalog_preflight=True)):
            with self.subTest(receipt=receipt):
                if receipt is not None:
                    self.approve(release, receipt)
                code, errors = self.index(release)
                self.assertEqual(code, 1)
                self.assertIn('Only the engine candidate may carry engine parts: sheet Engine_State', errors)

    def test_an_engine_template_is_refused_even_with_an_engine_receipt(self) -> None:
        """The approval belongs to the release's own path."""
        template = self.engine_file(TEMPLATE)
        self.approve(template, EngineReleaseReceipt('v1.8.0'))
        code, errors = self.index((ROOT / 'workbook/portfolioworkbench-model.xlsm').read_bytes(), template)
        self.assertEqual(code, 1)
        self.assertIn('workbook/build-template.xlsx: Only the engine candidate may carry engine parts', errors)


if __name__ == '__main__':
    unittest.main()
