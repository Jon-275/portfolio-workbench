"""End-state 7 of design K-6: retired-sheet readers (B14), candidate equals release (B15), the report census (2.6), one runner and containment (2.4).

``CandidateRulesTest`` needs no workbook beyond the tracked one: the Python sheet-name
census against ``retired_sheet_readers.json``, the build's containment rule, the audit's
refusal of engine parts in a tracked or release workbook, and the gate and re-point rules.
``CandidateWorkbookTest`` reads the built candidate and the release example built with it;
it fails, never skips, when they are missing.
"""

from __future__ import annotations

import json
from hashlib import sha256
from collections import Counter
from dataclasses import replace
from pathlib import Path
import re
import subprocess
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZIP_DEFLATED, ZipFile

from fresh_risk_fixture import published_workbook

import candidate_layout
import conversion_context
import conversion_layout
import check_workbook_commit
import engine_candidate
import engine_candidate_workbook
import engine_context
import input_order
import ledger_fields
import package_macro
import report_census
import summary_controls
import vba_modules
import workbook_budget
from workbook_formulas import FormulaView, address_of, column_letter, references

ROOT = Path(__file__).resolve().parents[1]
RATCHET = json.loads((Path(__file__).with_name('retired_sheet_readers.json')).read_text(encoding='utf-8'))
SHORT = json.loads((Path(__file__).parent / 'reference/short.json').read_text(encoding='utf-8'))
# SHORT holds the texts of the published workbook. Since task cp5-c1 the verdict of the build also shows the status in Inputs!B154.
# Since the tab cleanup it counts the checks on Checks alone, which Cash_Flow repeated.
CHECKED = [f'{sheet}!${column}$5:${column}$130' for sheet, column in (('Cash_Flow', 'AM'), ('Checks', 'J'))]
METRICS = {cell: [text.replace(',Inputs!$B$133)', ',IF(Inputs!$B$133<>"OK",Inputs!$B$133,Inputs!$B$154))')
                  .replace(*CHECKED) for text in texts]
           for cell, texts in SHORT['metrics'].items()}
TRACKED = ROOT / 'workbook' / 'portfolioworkbench-model.xlsm'
BUDGET = ROOT / 'tests' / 'workbook_budget.json'
RETIRED_SHEETS = sorted({sheet for sheets, _ in report_census.RETIRED.values() for sheet in sheets})
# The two search sheets no build holds (cutover units K-6 and K9-5); no part of the candidate may name either.
GONE_SHEETS = ('Funding_Calc', 'Targeting_Calc')
# The listed differences of the build from its draft, by kind, with the number of cells of each. The tab cleanup took 386 withheld cells
# off Report_Data and the title of Inputs, and added the three path codes: 4,422 became 4,038. The funds added three withheld
# notes, and 39 helper cells for the checks of the funds.
LISTED = {'Summary action guidance': 13, 'banner': 9, 'base verdict and gap': 3, 'comparison banner': 2,
          'comparison summary': 22, 'header of an added column': 30, 'helper cell of a long formula': 135,
          're-pointed': 1, 'text that reads the engine': 3, 'verified candidate repair': 99, 'withheld': 4041}
# The cells whose text the build inherits and re-points to the market identity's home on Engine_State (K9-3m).
MARKET_READERS = (('Risk_Data', 'Z5'), ('Risk_Data', 'AB2'), ('Risk_Data', 'BB20'))
# The market input message: always shown, as v1.7.0 showed it. Only the run's message is withheld,
# and it shows for a current batch alone (cp6-freshness).
MARKET_MESSAGE_BEFORE = 'IF(Market_Paths!AL3<>"OK",Market_Paths!AL3,IF(Risk_Data!Z9="","",Risk_Data!Z9))'
MARKET_MESSAGE = ('IF(Engine_State!AL3<>"OK",Engine_State!AL3,'
                  'IF(Risk_Data!Z1="current",Risk_Data!Z9&"",""))')
# The status of the last market run (cp6-freshness): what it was in the draft, and the state of the batch that now comes first.
RUN_STATUS_BEFORE = 'IF(Risk_Data!Z6="","No completed workbook run",Risk_Data!Z6)'
RUN_STATUS = ('IF(Engine_BaseStatus="current",IF(Risk_Data!Z1="stale","Out of date. Choose Run market risk.",'
              'IF(Risk_Data!Z1="incomplete","The risk run is incomplete. Run it again.",IF(Risk_Data!Z1="invalid",'
              '"Risk results are unavailable. Review the plan and risk assumptions.",'
              f'{RUN_STATUS_BEFORE}))),Engine_Banner)')
_SHEET_DATA = re.compile(rb'<sheetData[ >].*?</sheetData>|<sheetData/>', re.S)
_PROTECTION = re.compile(rb'<sheetProtection[^>]*/>')


class CandidateRulesTest(unittest.TestCase):
    """The rules that need no candidate."""

    def test_summary_controls(self) -> None:
        """The generated buttons stay off links, charts and editable fields."""
        summary_controls.exercise(self, published_workbook())

    def test_historical_and_final_layout(self) -> None:
        """Check the exact historical and final layout and the reviewed columns of schema 5."""
        historical = ('Projection', 'Cash_Flow', 'Healthcare', 'Roth_Access', 'Checks')
        self.assertEqual(report_census.LEDGERS, historical)
        self.assertEqual(report_census.RESULT_SHEETS, historical + ('Year_Policy', 'Funding_Detail'))
        # Moved from 7f9d5b79... by cp5-h4-3, which changed two headings to "Match not made", and then
        # from 4fd96d8d... by cp5-h4-5, which changed one to "HSA amount not saved". Then from 423f56a5... by the
        # tab cleanup, which took ten columns out of Cash_Flow and moved ten.
        rows = [(f.sheet, f.name, f.header, f.type, f.column) for f in ledger_fields.load()]
        self.assertEqual(sha256(json.dumps(rows, separators=(',', ':')).encode()).hexdigest(),
                         '025c537c076b6083d5192b357c37c014a187c48dfe19b9b77aee0b5af09a43e4')

    def test_draft_refuses_prebuilt_duplicate_or_renamed_sheets(self) -> None:
        """Reject malformed input before writing the first candidate part."""
        with FormulaView(published_workbook()) as source:
            for scopes in ((None, None), ('1', '1')):
                with self.assertRaises(ValueError):
                    engine_candidate.check_draft(source.sheetnames, list(zip(scopes, ('Example', 'example'))))
            engine_candidate.check_draft(source.sheetnames, [('1', 'Example'), ('2', 'example')])
            with self.assertRaises(ValueError):
                engine_candidate.check_draft(source.sheetnames, [], ['rId1', 'rId1'])
            for original, changed in [('Checks', 'CHECKS'), ('Checks', 'Inputs'), ('Checks', 'Funding_Detail'),
                                      ('Appendix', 'Engine_State'), ('Appendix', 'Year_Policy')]:
                with self.subTest(changed=changed), self.assertRaises(ValueError):
                    engine_candidate.check_draft([changed if s == original else s for s in source.sheetnames], [])

    def test_short_readers_and_dollar_amount(self) -> None:
        """The flag drives verdict and first year. Keep the maximum gap denominated in dollars."""
        with FormulaView(published_workbook()) as source:
            for cell, (before, after) in SHORT['metrics'].items():
                self.assertEqual(source.cell('Planning Metrics', cell).formula, before)
                formula = engine_candidate.short_reader('Planning Metrics', cell, before)
                self.assertEqual(engine_candidate.gate(engine_candidate.repoint(formula, 'Planning Metrics')[0]), after)
            with self.assertRaises(ValueError):
                engine_candidate.short_reader('Planning Metrics', 'B25', 'MAX(A1:B5)')
            with self.assertRaises(ValueError):
                engine_candidate.short_reader('Summary', 'B2', SHORT['metrics']['B25'][0])

    def test_first_short_year_uses_the_flag_row(self) -> None:
        """Projection has an opening row. Funding Detail starts immediately with plan year one."""
        with FormulaView(published_workbook()) as source:
            original = source.cell('Planning Metrics', 'B26').formula
            revised = engine_candidate.short_reader('Planning Metrics', 'B26', original)
        chosen = [area for area in references(revised, 'Planning Metrics') if area.size > 1]
        self.assertEqual(len(chosen), 2)
        calendar, short = chosen
        grid = {('Projection', 2, 5): 2026}
        for index in range(125):
            grid['Projection', 2, 6 + index] = 2027 + index
            grid['Funding_Detail', 1, 5 + index] = 2027 + index
        for first in (0, 62, 124):
            flags = [int(i == first) for i in range(125)]
            offset = flags.index(1)
            self.assertEqual(grid[calendar.sheet, calendar.min_col, calendar.min_row + offset], 2027 + first)
            self.assertEqual((short.sheet, short.min_col, short.min_row), ('Funding_Detail', 13, 5))
            self.assertEqual((calendar.sheet, calendar.min_row, calendar.max_row),
                             (short.sheet, short.min_row, short.max_row))

    def test_python_sheet_names_are_counted(self) -> None:
        """B14: every Python literal naming a retired sheet, by file, equals the pinned census."""
        self.assertEqual(report_census.python_sheet_literals(RETIRED_SHEETS), RATCHET['python'])

    def test_every_family_has_an_owner(self) -> None:
        """B14: each retired family names the unit that takes its readers to 0; the two searches are no family now."""
        self.assertEqual({family: owner for family, (_, owner) in report_census.RETIRED.items()},
                         {family: item['owner'] for family, item in RATCHET['formulas'].items()})
        # The funding search and the conversion search left with their sheets (cutover unit K9-5): no workbook
        # the build makes holds either, so neither is a family to count. The build's audit still refuses both.
        self.assertEqual(list(RATCHET['formulas']), ['Risk_Trials'])
        for sheet in GONE_SHEETS:
            self.assertIn(sheet, check_workbook_commit.RETIRED_IN_CANDIDATE)

    def test_the_candidate_is_built_only_under_the_ignored_cache(self) -> None:
        """2.4: the candidate's builder takes no destination, and writes under the ignored scratch/ cache."""
        self.assertEqual(engine_candidate_workbook.CACHE, ROOT / 'scratch' / 'engine-candidate')
        source = Path(str(engine_candidate_workbook.__file__)).read_text(encoding='utf-8')
        self.assertNotIn('build_model.sh', source)
        self.assertEqual(source.count('CACHE / '), 2)
        ignored = subprocess.run(['git', 'check-ignore', '-q', 'scratch/engine-candidate/x/portfolioworkbench-model.xlsm'],
                                 cwd=ROOT, check=False)
        self.assertEqual(ignored.returncode, 0)

    def test_a_build_that_cannot_run_calc_is_a_missing_candidate(self) -> None:
        """A build that LibreOffice could not recalculate is a missing candidate by name, and leaves no staging folder."""
        from workbook_recalc import RecalculationError

        with TemporaryDirectory() as temporary:
            cache = Path(temporary) / 'engine-candidate'
            failed = RecalculationError('Could not run LibreOffice for recalculation.')
            with (patch.object(engine_candidate_workbook, 'CACHE', cache),
                  patch.object(engine_candidate_workbook, 'build_into', side_effect=failed),
                  self.assertRaisesRegex(engine_candidate_workbook.CandidateMissing, 'Could not run LibreOffice')):
                engine_candidate_workbook.build_candidate('0' * 64)
            self.assertEqual(list(cache.iterdir()), [])

    def test_audit_refuses_a_candidate_inside_the_repository(self) -> None:
        """2.4: the candidate audit refuses a path in the repository outside scratch/."""
        self.assertEqual(check_workbook_commit.audit_engine_candidate(ROOT / 'workbook' / 'candidate.xlsm'), 1)

    def test_tracked_workbook_has_no_engine_parts(self) -> None:
        """2.4: the v1.7.0 publication carries no engine sheet or module, and one that did is refused."""
        self.assertEqual(check_workbook_commit.engine_parts(published_workbook()), [])
        check_workbook_commit.refuse_engine_parts(published_workbook())
        with TemporaryDirectory() as directory:
            mutant = Path(directory) / 'mutant.xlsm'
            with ZipFile(published_workbook()) as source, ZipFile(mutant, 'w', ZIP_DEFLATED) as output:
                for info in source.infolist():
                    data = source.read(info.filename)
                    if info.filename == 'xl/workbook.xml':
                        data = data.replace(b'name="Checks"', b'name="Engine_State"', 1)
                    output.writestr(info, data)
            with self.assertRaisesRegex(ValueError, 'Engine_State'):
                check_workbook_commit.refuse_engine_parts(mutant)

    def test_packager_takes_only_a_calculation_workbook(self) -> None:
        """One runner: the candidate packager refuses an .xlsm source and an existing destination."""
        with self.assertRaises(ValueError):
            package_macro.package_engine_candidate(TRACKED, Path('out.xlsm'))
        with self.assertRaises(FileExistsError):
            package_macro.package_engine_candidate(Path('in.xlsx'), TRACKED)

    def test_release_is_not_an_engine_candidate(self) -> None:
        """One runner: the release (old runner, no Engine_State) fails the candidate's project check."""
        with self.assertRaisesRegex(ValueError, 'Engine_State'):
            package_macro.verify_engine_candidate(published_workbook())

    def test_gate_and_repoint(self) -> None:
        """2.6: the gate is the identity under current; the shape cells read the stored copies."""
        self.assertEqual(engine_candidate.gate('A1+1'), 'IF(Engine_BaseStatus="current",A1+1,"")')
        self.assertEqual(engine_candidate.gate('A1', chart=True), 'IF(Engine_BaseStatus="current",A1,NA())')
        self.assertEqual(engine_candidate.gate('A1', zero=True), 'IF(Engine_BaseStatus="current",A1,0)')
        text, replaced = engine_candidate.repoint('IF(Inputs!$B$70=0,"x",Inputs!$B$8+Inputs!B8+Inputs!$B$53)',
                                                  'Planning Metrics')
        self.assertEqual(text, 'IF(Engine_YearCount=0,"x",Engine_FirstAge+Engine_FirstAge+Engine_LastAge)')
        self.assertEqual(replaced, ['Inputs!$B$70', 'Inputs!$B$8', 'Inputs!$B$8', 'Inputs!$B$53'])
        self.assertEqual(engine_candidate.repoint('Inputs!$B$71', 'Summary'), ('Inputs!$B$71', []))
        self.assertEqual(engine_candidate.runs(['B5', 'B6', 'B7', 'B9', 'C5']), 'B5:B7 B9 C5')


class CandidateWorkbookTest(unittest.TestCase):
    """B14, B15 and the 2.6 census on the built candidate. A missing candidate fails these tests."""

    candidate: FormulaView
    release: FormulaView

    @classmethod
    def setUpClass(cls) -> None:
        """Open the candidate and the release example built with it."""
        path = engine_candidate_workbook.candidate()
        release = path.with_name('release-example.xlsx')
        if not release.is_file():
            raise engine_candidate_workbook.CandidateMissing(f'No release example beside {path}.')
        cls.candidate, cls.release = FormulaView(path), FormulaView(release)
        cls.census = report_census.census(cls.release)

    @classmethod
    def tearDownClass(cls) -> None:
        """Close both workbooks."""
        cls.candidate.close()
        cls.release.close()

    def test_flag_dependents(self) -> None:
        """Pin every downstream report address, including indirect year and age lookups."""
        self.assertEqual([cell for cell in METRICS if METRICS[cell] != SHORT['metrics'][cell]], ['B25'])
        for address, (before, after) in METRICS.items():
            self.assertEqual(self.release.cell('Planning Metrics', address).formula, before)
            self.assertEqual(self.candidate.cell('Planning Metrics', address).formula, after)
        reports = report_census.REPORT_SHEETS + report_census.INPUT_SHEETS
        for view in (self.release, self.candidate):
            inputs = {}
            direct: Counter[tuple[str, str, str, int, int]] = Counter()
            for sheet in reports:
                for address, cell in view.sheet(sheet).items():
                    if cell.formula:
                        areas = references(cell.formula, sheet, view)
                        inputs[sheet, address] = [x for x in areas if x.sheet in reports]
                        for area in areas:
                            if area.sheet.casefold() != 'projection' or area.min_col != area.max_col:
                                continue
                            if area.min_col in (26, 70):
                                direct[sheet, address, column_letter(area.min_col), area.min_row, area.max_row] += 1
            # Neither reads the conversion amount from Projection: the comparison's own figure comes from the
            # engine's row below the grid, and the build only withholds it. Catch a new verdict reader even
            # if it avoids the pinned metrics entirely.
            dollars = Counter({('Planning Metrics', 'B27', 'BR', 5, 130): 1})
            target = 'IF(ISNUMBER(\'Conversion Detail\'!$E$59),\'Conversion Detail\'!$E$59,"")'
            if view is self.release:
                dollars['Planning Metrics', 'B25', 'BR', 5, 130] = 1
                dollars['Planning Metrics', 'B26', 'BR', 5, 130] = 2
            else:
                target = f'IF(Engine_ConversionStatus="current",{target},"")'
            self.assertEqual(view.cell('Income_Targeting', 'B28').formula, target)
            self.assertEqual(direct, dollars)
            targets = {('Planning Metrics', 'B25'), ('Planning Metrics', 'B26')}
            while True:
                more = {k for k, areas in inputs.items() if k not in targets and
                        any((x.sheet, a) in targets for x in areas for a in x.cells())}
                if not more:
                    break
                targets.update(more)
            # A helper cell of a long formula (unit K9-6) is part of its owner, which is among the targets.
            helpers = {(s, r.replace('$', '')) for s in reports for r in engine_candidate.formula_parts(view, s)}
            # O2 is of the first line of Summary, and O8 and O10 are of the line on Social Security, B58 (cp5-h1-2).
            self.assertIn(('Summary', 'B58'), targets)
            self.assertEqual(sorted(targets & helpers), [('Summary', cell) for cell in ('O10', 'O2', 'O8')] if view is self.candidate else [])
            targets -= helpers
            self.assertEqual(Counter(s for s, a in targets), SHORT['counts'])
            keys = sorted(f'{s}!{a}' for s, a in targets)
            self.assertEqual(sha256('\n'.join(keys).encode()).hexdigest(), SHORT['digest'])

    def test_seven_blank_output_ranges(self) -> None:
        """Check real worksheet targets, locked cells, widths and headers with independent range endpoints."""
        from xml.etree import ElementTree
        ends = dict(Projection='DJ', Cash_Flow='AM', Healthcare='AH', Roth_Access='AP',
                    Checks='M', Year_Policy='FW', Funding_Detail='AU')
        self.assertEqual({n for n in self.candidate.names if n.startswith('Engine_Out_')},
                         {'Engine_Out_' + s for s in ends} | {'Engine_Out_Conversion_Detail', 'Engine_Out_Path_Ledger'} | {
                             'Engine_Out_Market' + s for s in ('Trials', 'IDs', 'Header', 'Details', 'Paths', 'PathIDs')})
        with ZipFile(self.candidate.path) as archive:
            for sheet, last in ends.items():
                target = self.candidate.names['Engine_Out_' + sheet].replace("'", '')
                self.assertEqual(target, f'{sheet}!$A$5:${last}$130')
                root = ElementTree.fromstring(archive.read(self.candidate.parts[sheet]))
                self.assertIn(root.find('{*}sheetProtection').get('sheet'), ('1', 'true'), sheet)
                if sheet in ('Funding_Detail', 'Year_Policy'):
                    widths = root.findall('{*}cols/{*}col')
                    captions = [f.header for f in ledger_fields.load() if f.sheet == sheet]
                    self.assertEqual(len(widths), len(captions))
                    for index, (column, caption) in enumerate(zip(widths, captions, strict=True), 1):
                        self.assertEqual((int(column.get('min')), int(column.get('max'))), (index, index))
                        self.assertEqual(float(column.get('width')), min(48, max(16, len(caption) + 2)))
                        self.assertIsNone(column.get('style'))
                    self.assertFalse(any(c.get('s') for c in root.iterfind('.//{*}c')))
                for field in ledger_fields.load():
                    if field.sheet != sheet:
                        continue
                    self.assertEqual(self.candidate.cell(sheet, field.column + '4').value, field.header)
                    for row in range(5, 131):
                        cell = self.candidate.cell(sheet, field.column + str(row))
                        self.assertIsNone(cell.formula)
                        self.assertIn(cell.value, (None, ''))

    def test_candidate_meets_the_protection_contract(self) -> None:
        """Every sheet passes the release's protection check; the four added sheets unlock Path_Ledger!B3 alone."""
        from xml.etree import ElementTree
        import workbook_protection_acceptance
        with ZipFile(self.candidate.path) as archive:
            formulas, entries = workbook_protection_acceptance.check(archive)
            styles = ElementTree.fromstring(archive.read('xl/styles.xml')).find('{*}cellXfs')
            unlocked = {str(index) for index, style in enumerate(styles)
                        if style.find('{*}protection[@locked="0"]') is not None}
            found = {}
            for sheet in engine_candidate.CandidateReport().added:
                root = ElementTree.fromstring(archive.read(self.candidate.parts[sheet]))
                found[sheet] = [cell.get('r') for cell in root.iterfind('.//{*}c') if cell.get('s', '0') in unlocked]
        self.assertGreater(min(formulas, entries), 0)
        self.assertEqual(found, {'Year_Policy': [], 'Funding_Detail': [], 'Engine_State': [], 'Path_Ledger': ['B3']})

    def test_stale_ledger_protection(self) -> None:
        """The raw ledger range must turn grey on invalid, absent and stale results, preserving review rows."""
        from xml.etree import ElementTree
        with ZipFile(self.candidate.path) as archive:
            styles = ElementTree.fromstring(archive.read('xl/styles.xml')).find('{*}dxfs')
            for sheet, last in zip(('Projection', 'Cash_Flow', 'Healthcare', 'Roth_Access', 'Checks',
                                    'Year_Policy', 'Funding_Detail'), ('DJ', 'AM', 'AH', 'AP', 'M', 'FW', 'AU'),
                                   strict=True):
                self.assertEqual(candidate_layout.headers()[sheet][-1][0], last, 'the last ledger column')
                root = ElementTree.fromstring(archive.read(self.candidate.parts[sheet]))
                rules = [r for form in root.findall('{*}conditionalFormatting')
                         if form.get('sqref') == f'A5:{last}130' for r in form.findall('{*}cfRule')
                         if r.findtext('{*}formula') == 'AND(Engine_BaseStatus<>"current",Engine_BaseStatus<>"review")']
                self.assertEqual(len(rules), 1, sheet)
                cf, = rules
                self.assertEqual((cf.get('priority'), cf.get('stopIfTrue')), ('1', '1'))
                style = styles[int(cf.get('dxfId'))]
                self.assertEqual(style.find('{*}font/{*}color').get('rgb'), 'FF7F7F7F')
                self.assertEqual(style.find('{*}fill/{*}patternFill/{*}bgColor').get('rgb'), 'FFEDEDED')
                self.assertEqual(sum(c.formula == 'Engine_Banner' for c in self.candidate.sheet(sheet).values()), 1)

    def test_conversion_ledger_and_reports(self) -> None:
        """The whole 55-by-22 write is protected, blank and withheld until the comparison is current."""
        from xml.etree import ElementTree as xml

        detail, view = 'Conversion Detail', 'Income_Targeting'
        for sheet in GONE_SHEETS:
            self.assertNotIn(sheet, self.candidate.sheetnames)
            self.assertNotIn(sheet, self.release.sheetnames)
        for key, value in conversion_context.NAMES.items():
            self.assertEqual(self.candidate.names[key], value)
        for sheet in (detail, view):
            before, after = [xml.fromstring(w.archive.read(w.parts[sheet])) for w in (self.release, self.candidate)]
            for item in ('sheetProtection', 'autoFilter', 'pageMargins', 'pageSetup', 'printOptions',
                         'mergeCells', 'cols', 'dataValidations'):
                self.assertEqual([xml.tostring(n) for n in before.findall('{*}' + item)],
                                 [xml.tostring(n) for n in after.findall('{*}' + item)], (sheet, item))
            self.assertEqual(after.find('{*}sheetProtection').get('sheet'), '1')
            self.assertIn('Engine_ConversionBanner', self.candidate.cell(sheet, 'A2').formula)
        for cell in ('B5', 'B21', 'B36'):
            self.assertEqual(self.candidate.cell(view, cell), self.release.cell(view, cell))
        for cell, formula in conversion_layout._summary().items():
            self.assertEqual(self.candidate.cell(view, cell).formula, formula, cell)
        before, after = [xml.fromstring(w.archive.read(w.parts[detail])) for w in (self.release, self.candidate)]
        self.assertEqual(after.find('{*}dimension').get('ref'), 'A1:V59')
        self.assertEqual([row.get('r') for row in after.iterfind('.//{*}row[@hidden="1"]')], ['56', '57', '58', '59'])
        old, cells = [{node.get('r'): node for node in root.iterfind('.//{*}c')} for root in (before, after)]
        for col in 'ABCDEFGHIJKLMNOPQRSTUV':
            self.assertEqual(self.candidate.cell(detail, col + '4'), self.release.cell(detail, col + '4'))
            for row in range(5, 60):
                key = f'{col}{row}'
                self.assertEqual(len(cells[key]), 0, key)
                if row < 56:
                    self.assertEqual(cells[key].get('s'), old[key].get('s'), key)
        rule, = after.findall('{*}conditionalFormatting[@sqref="A5:V59"]/{*}cfRule')
        self.assertEqual((rule.get('priority'), rule.get('stopIfTrue')), ('1', '1'))
        self.assertEqual(rule.findtext('{*}formula'), 'IFERROR(Engine_ConversionStatus<>"current",TRUE)')
        styles = xml.fromstring(self.candidate.archive.read('xl/styles.xml')).find('{*}dxfs')
        self.assertEqual(styles[int(rule.get('dxfId'))].find('{*}numFmt').get('formatCode'), ';;;')

    def test_conversion_charts_use_blank_slots_when_stale(self) -> None:
        """Never plot old conversions. Preserve series order, row count, row-four legends and the portfolio chart."""
        from xml.etree import ElementTree as xml

        expected = report_census.chart_references(self.release)
        detail = 'Conversion Detail'
        for col in 'ALSU':
            name = 'RMChartConversion' + col
            span = f"'{detail}'!${col}$5:${col}$110"
            formula = (f'INDEX({span},IF(Engine_ConversionStatus="current",1,56)):'
                       f'INDEX({span},IF(Engine_ConversionStatus="current",51,106))')
            self.assertEqual(self.candidate.local_names[detail, name], formula)
            for row in range(60, 111):
                cell = self.candidate.cell(detail, f'{col}{row}')
                self.assertIsNone(cell.value)
                self.assertIsNone(cell.formula)
            for refs in expected.values():
                for i, text in enumerate(refs):
                    if text == f"'{detail}'!${col}$5:${col}$55":
                        refs[i] = f"'{detail}'!{name}"
        self.assertEqual(expected, report_census.chart_references(self.candidate))
        for part in ('xl/charts/chart2.xml', 'xl/charts/chart3.xml'):
            chart = xml.fromstring(self.candidate.archive.read(part))
            self.assertEqual(chart.findall('.//{*}numCache'), [])
            self.assertEqual(chart.find('.//{*}dispBlanksAs').get('val'), 'gap')

    def test_retired_readers(self) -> None:
        """B14: no formula names a removed search sheet or holds #REF!; the family left equals the ratchet."""
        found = report_census.census(self.candidate)
        print('retired readers: ' + ', '.join(f'{family} {count}' for family, count in found.retired.items()))
        # A long formula counts once with its helper cells (unit K9-6): the candidate's Risk_Data!Z5 was one
        # reader of Risk_Trials, and is now six helper cells that read it and a formula that reads the first.
        # The tab cleanup cleared 756 formulas of Risk_Data that read it, so 1,709 became 953.
        whole = Counter({family: 0 for family in report_census.RETIRED})
        for sheet in self.candidate.sheetnames:
            helpers = {reference.replace('$', '') for reference in engine_candidate.formula_parts(self.candidate, sheet)}
            for address, cell in self.candidate.sheet(sheet).items():
                if cell.formula is not None and address not in helpers:
                    named = report_census.sheets_in(engine_candidate.whole_formula(self.candidate, sheet, address))
                    whole.update(family for family, (sheets, _) in report_census.RETIRED.items()
                                 if named & set(sheets) and sheet not in sheets)
        self.assertEqual(whole, {family: item['count'] for family, item in RATCHET['formulas'].items()})
        self.assertEqual({family: count - whole[family] for family, count in found.retired.items()}, {'Risk_Trials': 5})
        self.assertEqual(found.unresolved, ())
        self.assertEqual(report_census.text_mentions(self.candidate, list(GONE_SHEETS)), [])
        with ZipFile(self.candidate.path) as archive:
            broken = [part for part in archive.namelist()
                      if part.startswith('xl/') and part.endswith('.xml') and b'#REF!' in archive.read(part)]
        self.assertEqual(broken, [])

    def test_one_runner_and_the_calculate_button(self) -> None:
        """2.4: the candidate carries the engine modules only, no market runner, and the four engine actions."""
        package_macro.verify_engine_candidate(self.candidate.path)
        summary_controls.check_candidate(self, self.candidate.path)
        self.assertEqual(check_workbook_commit.audit_engine_candidate(self.candidate.path), 0)
        modules = [item for item in check_workbook_commit.engine_parts(self.candidate.path)
                   if item.startswith('module ')]
        self.assertEqual(sorted(modules), sorted(f'module {module.name}' for module in vba_modules.ENGINE))

    def test_candidate_is_within_its_budget(self) -> None:
        """The engine_candidate profile of the workbook budget holds the candidate's size and formulas."""
        measured = workbook_budget.measure(self.candidate.path)
        print('engine candidate: ' + json.dumps(measured.totals))
        self.assertEqual(workbook_budget.findings(measured, workbook_budget.load_budget(BUDGET, 'engine_candidate'),
                                                  exempt=('file_bytes',)), [])

    def test_census_is_pinned(self) -> None:
        """2.6: the withheld cells, names and chart sources are generated and equal the pinned counts."""
        self.assertEqual({sheet: len(cells) for sheet, cells in self.census.cells.items()}, RATCHET['census'])
        self.assertEqual(list(self.census.names), RATCHET['census_names'])
        self.assertEqual({sheet: len(cells) for sheet, cells in self.census.chart_sources.items()},
                         RATCHET['chart_sources'])
        # The shape was 244 cells. The note Inputs!A3 left with the tab cleanup.
        self.assertEqual(len(self.census.shape), RATCHET['shape'])
        print(f'census: {self.census.size} cells, {len(self.census.names)} names, '
              f'{sum(map(len, self.census.chart_sources.values()))} chart sources, {len(self.census.shape)} shape cells')

    def test_census_cells_are_withheld_and_read_the_stored_shape(self) -> None:
        """B16 by structure: every census cell is gated, and no withheld cell reads the live plan shape.

        One cell is withheld in part: the market input message is an input check and is always
        shown, and only the run status it reads is gated.
        """
        in_part = []
        for sheet, cells in self.census.cells.items():
            for address in cells:
                formula = self.candidate.cell(sheet, address).formula or ''
                if (sheet, address) == engine_candidate.MESSAGE:
                    self.assertEqual(formula, MARKET_MESSAGE)
                    in_part.append(f'{sheet}!{address}')
                    continue
                if sheet == 'Conversion Detail' and address_of(address)[1] >= 5:
                    self.assertFalse(formula, address)
                    self.assertIsNone(self.candidate.cell(sheet, address).value, address)
                    continue
                gate = (conversion_layout.STATUS if sheet == 'Income_Targeting' and address in conversion_layout._summary()
                        else engine_candidate.GATE)
                self.assertTrue(formula.startswith(f'IF({gate},'), f'{sheet}!{address}')
                for live in report_census.SHAPE:
                    self.assertIsNone(re.search(re.escape(live) + '(?![0-9])', formula), f'{sheet}!{address}')
        self.assertEqual(in_part, RATCHET['census_in_part'])

    def _repairs(self) -> dict[tuple[str, str], str]:
        """Require each corrected formula, protected blank ID, validation and empty series cache."""
        from xml.etree import ElementTree as xml
        import engine_denominators
        import engine_market_ranks
        import engine_market_status
        import native_results
        from test_engine_chart_cache import check_candidate

        check_candidate(self.candidate.path)
        original = self.release.cell('Risk_Data', 'Z1').formula
        rules = engine_market_status.formulas(original, engine_market_ranks.rank_checks())
        expected = {('Risk_Data', address): rule for address, rule in rules.items()}
        for address in set(rules) - {'Z1'}:
            self.assertNotIn(address, self.release.sheet('Risk_Data'))
        for row, percentile in enumerate((.1, .5, .9), 5):
            match = native_results._rank_position(percentile)
            for col in 'GHIJKLMNOPQRSTUVWXYZ':
                key = 'Risk_Data', f'A{col}{row}'
                before = self.release.cell(*key).formula
                self.assertEqual(before.count(match), 2, key)
                expected[key] = before.replace(match, f'$Z${row + 7}')
        for key in (('Inputs', 'B71'), ('Planning Metrics', 'B8')):
            expected[key] = engine_denominators.formula(*key, self.release.cell(*key).formula)
        # The market identity moved to Engine_State (K9-3m): three inherited readers name its new home. The four
        # on row 7 of the capture sheets left with the trial model (K9-4).
        for key in MARKET_READERS:
            before = self.release.cell(*key).formula
            expected[key] = before.replace('Market_Paths!$BB$3', 'Engine_State!$BB$3').replace(
                'Market_Paths!AL3', 'Engine_State!AL3')
            self.assertNotEqual(expected[key], before, key)
            self.assertNotIn('Market_Paths', expected[key], key)
        self.assertEqual(self.release.cell(*engine_candidate.MESSAGE).formula, MARKET_MESSAGE_BEFORE)
        expected[engine_candidate.MESSAGE] = MARKET_MESSAGE
        # Two texts of sheets with no banner show it themselves while the plan is not current (cp6-freshness).
        self.assertEqual(self.release.cell('Risk_Settings', 'A43').formula, RUN_STATUS_BEFORE)
        expected['Risk_Settings', 'A43'] = RUN_STATUS
        expected['Risk Results', 'B3'] = (f'IF(Engine_BaseStatus="current",{self.release.cell("Risk Results", "B3").formula},'
                                          'Engine_Banner)')
        for key, rule in expected.items():
            # Read whole: Inputs!B71 has arguments in helper cells (unit K9-6).
            self.assertEqual(engine_candidate.whole_formula(self.candidate, *key), rule, key)
        with ZipFile(self.candidate.path) as archive:
            risk = xml.fromstring(archive.read(self.candidate.parts['Risk_Data']))
            self.assertIn(risk.find('{*}sheetProtection').get('sheet'), ('1', 'true'))
            styles = xml.fromstring(archive.read('xl/styles.xml')).find('{*}cellXfs')
            for address in ('Z12', 'Z13', 'Z14'):
                nodes = risk.findall(f'.//{{*}}c[@r="{address}"]')
                self.assertEqual(len(nodes), 1, address)
                self.assertEqual(len(nodes[0]), 0, address)
                style = styles[int(nodes[0].get('s', '0'))]
                self.assertIsNone(style.find('{*}protection[@locked="0"]'), address)
            inputs = xml.fromstring(archive.read(self.candidate.parts['Plan Inputs']))
            for col in 'DEF':
                last, retirement, birth = (input_order.ENTRIES[f'{col}{row}'] for row in (53, 10, 8))
                for row in (41, 62):
                    address = input_order.ENTRIES[f'{col}{row}']
                    checks = inputs.findall(f'.//{{*}}dataValidation[@sqref="{address}"]')
                    self.assertEqual(len(checks), 1, address)
                    rule = checks[0]
                    self.assertEqual(rule.get('allowBlank'), '0')
                    self.assertEqual(rule.get('showErrorMessage'), '1')
                    if row == 41:
                        self.assertEqual((rule.get('type'), rule.get('operator')), ('decimal', 'greaterThan'))
                        self.assertEqual(rule.findtext('{*}formula1'), '0')
                    else:
                        self.assertEqual(rule.get('type'), 'custom')
                        self.assertEqual(rule.findtext('{*}formula1'),
                                         f'AND(ISNUMBER({address}),{address}>=0,OR({address}>0,'
                                         f'{last}<MAX({retirement},$B$8-{birth}+1)))')
        return expected

    def test_candidate_equals_release_except_where_listed(self) -> None:
        """B15: every sheet, cell, name and protection equals the release but for the listed changes."""
        self.assertEqual(self.candidate.sheetnames,
                         [s for s in self.release.sheetnames if s not in engine_candidate.DROPPED]
                         + ['Year_Policy', 'Funding_Detail', 'Engine_State', 'Path_Ledger'])
        columns = engine_candidate.ledger_columns()
        repairs = self._repairs()
        listed: dict[str, int] = {}
        other: list[str] = []
        with ZipFile(self.candidate.path) as cand, ZipFile(self.release.path) as rel:
            for sheet in self.release.sheetnames:
                if sheet in engine_candidate.DROPPED:
                    continue
                left = rel.read(self.release.parts[sheet])
                right = cand.read(self.candidate.parts[sheet])
                if _PROTECTION.findall(left) != _PROTECTION.findall(right):
                    other.append(f'{sheet} protection')
                if _SHEET_DATA.findall(left) == _SHEET_DATA.findall(right):
                    continue
                census = set(self.census.cells.get(sheet, ()))
                reference = self.release.sheet(sheet)
                changed = self.candidate.sheet(sheet)
                # The candidate's formulas over 800 characters have arguments in helper cells (unit K9-6):
                # a helper is a listed new cell, and every formula is compared with its helpers put back.
                helpers = {r.replace('$', '') for r in engine_candidate.formula_parts(self.candidate, sheet)}
                for address in sorted(set(reference) | set(changed), key=lambda a: address_of(a)[::-1]):
                    before, after = reference.get(address), changed.get(address)
                    if address in helpers:
                        if before is None:
                            listed['helper cell of a long formula'] = listed.get('helper cell of a long formula', 0) + 1
                        else:
                            other.append(f'{sheet}!{address}')
                        continue
                    if helpers and after is not None and after.formula is not None:
                        after = replace(after, formula=engine_candidate.whole_formula(self.candidate, sheet, address))
                    kind = _listed(sheet, address, before, after, columns, census, repairs,
                                   {a for k, a in (key.split('!', 1) for key in self.census.shape) if k == sheet},
                                   set(self.census.chart_sources.get(sheet, ())))
                    if kind is None:
                        other.append(f'{sheet}!{address}')
                    elif kind:
                        listed[kind] = listed.get(kind, 0) + 1
        added = set(self.candidate.names) - set(self.release.names)
        required = {'Engine_' + name for name in (
            'Version', 'BaseStatus', 'Banner', 'InputsReady', 'InputErrors', 'ChunkCount', 'ReviewYear', 'ReviewRule', 'YearCount',
            'FirstAge', 'LastAge', 'CapCheck', 'LiveContext', 'BaseContext', 'In_Plan', 'In_Law',
            'In_OneOffs', 'In_Rules', 'In_Sources', 'Out_Projection', 'Out_Cash_Flow', 'Out_Healthcare', 'Out_Roth_Access',
            'Out_Checks', 'Out_Year_Policy', 'Out_Funding_Detail', 'LiveMarketContext', 'MarketContext',
            'MarketStatus', 'MarketReady', 'Out_MarketTrials', 'Out_MarketIDs', 'Out_MarketHeader',
            'Out_MarketDetails', 'Out_MarketPaths', 'Out_MarketPathIDs', 'Out_Path_Ledger',
            'ViewContext', 'ViewSelector', 'ViewStatus')}
        self.assertEqual(added, required | set(conversion_context.NAMES))
        self.assertEqual(self.candidate.names['Engine_LiveContext'], 'Engine_State!$B$13:$I$13')
        self.assertEqual(self.candidate.names['Engine_BaseContext'], 'Engine_State!$B$14:$I$14')
        self.assertEqual(self.release.names, {k: v for k, v in self.candidate.names.items() if k not in added})
        original = dict(self.release.local_names)
        chart = {('Conversion Detail', name): text for name, text in conversion_layout.chart_names().items()}
        self.assertEqual(original | chart, self.candidate.local_names)
        print('listed differences: ' + ', '.join(f'{kind} {count}' for kind, count in sorted(listed.items())))
        self.assertEqual(other, [], f'{len(other)} unlisted differences')
        self.assertEqual(listed, LISTED)


def _listed(sheet: str, address: str, before: object, after: object, columns: dict[str, list[str]],
            census: set[str], repairs: dict[tuple[str, str], str], shape: set[str], charts: set[str]) -> str | None:
    """The listed kind of one changed cell, ``''`` for no change, or ``None`` for an unlisted change."""
    from workbook_formulas import Cell

    empty = Cell(None, None, '')
    left = before if isinstance(before, Cell) else empty
    right = after if isinstance(after, Cell) else empty
    same = left.formula == right.formula and (left.formula is not None or left.value == right.value)
    column, row = address_of(address)
    if sheet in ledger_fields.SHEETS and column_letter(column) in columns.get(sheet, ()) \
            and ledger_fields.FIRST_ROW <= row <= ledger_fields.LAST_ROW:
        # Neither the draft nor the build writes a ledger cell: the engine fills them when it runs.
        return '' if all(cell.formula is None and cell.value in (None, '') for cell in (left, right)) else None
    if row in (3, 4) and before is None:
        # The draft has no cell above a column that v1.7.0 did not have: the build authors them (task cp4-l2a).
        for field in ledger_fields.load():
            if (field.sheet, field.column, field.v170_column) == (sheet, column_letter(column), ''):
                if row == 4:
                    return 'header of an added column' if right == Cell(None, field.header, 's') else None
                marked = field.name in ledger_fields.staged() and right == Cell(None, engine_candidate.NOT_USED, 's')
                return 'marker of a staged column' if marked else None
    if (sheet, address) in repairs:
        return 'verified candidate repair' if right.formula == repairs[sheet, address] else None
    if same:
        return ''
    if sheet in ('Income_Targeting', 'Conversion Detail') and address == 'A2':
        return 'comparison banner' if right.formula and right.formula.endswith(',Engine_ConversionBanner)') else None
    if sheet == 'Income_Targeting' and address in conversion_layout._summary():
        return 'comparison summary' if right.formula == conversion_layout._summary()[address] and left.formula else None
    if right.formula == 'Engine_Banner' and left.formula is None and left.value in (None, ''):
        return 'banner'
    # The result line of Summary (cp6-u2) and the savings limits of Plan Inputs (cp6-u1) read the engine, so the build writes them.
    written = {('Summary', engine_candidate.RESULT_LINE): engine_context.result_formula(),
               **{('Plan Inputs', cell): formula for cell, formula in engine_candidate.limit_formulas().items()}}
    if (sheet, address) in written and left.formula is None and left.value in (None, ''):
        return 'text that reads the engine' if right.formula == written[sheet, address] else None
    if sheet == 'Summary' and address in engine_candidate.ACTION_NOTES:
        if before is None and right.formula is None and right.value == engine_candidate.ACTION_NOTES[address]:
            return 'Summary action guidance'
        return None
    if left.formula is not None and right.formula is not None:
        if sheet == 'Planning Metrics' and address in METRICS:
            return 'base verdict and gap' if [left.formula, right.formula] == METRICS[address] else None
        moved = left.formula
        if address in shape:
            for row, name in ((70, 'YearCount'), (8, 'FirstAge'), (53, 'LastAge')):
                moved = re.sub(rf"(?<![A-Za-z_])'?Inputs'?!\$?B\$?{row}(?![0-9])", 'Engine_' + name, moved)
        if address in census:
            otherwise = '0' if (sheet, address) == ('Report_Data', 'Q2') else 'NA()' if address in charts else '""'
            gated = f'IF(Engine_BaseStatus="current",{moved},{otherwise})'
            return 'withheld' if right.formula == gated else None
        if address in shape:
            return 're-pointed' if right.formula == moved else None
    return None


if __name__ == '__main__':
    unittest.main()
