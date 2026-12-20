"""End-state 7 of design K-6: retired-sheet readers (B14), candidate equals release (B15), the report census (2.6), one runner and containment (2.4).

``CandidateRulesTest`` needs no workbook beyond the tracked one: the Python sheet-name
census against ``retired_sheet_readers.json``, the build's containment rule, the audit's
refusal of engine parts in a tracked or release workbook, and the gate and re-point rules.
``CandidateWorkbookTest`` reads the built candidate and the release example built with it;
it fails, never skips, when they are missing.
"""

from __future__ import annotations

import json
from pathlib import Path
import re
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZIP_DEFLATED, ZipFile

import check_workbook_commit
import engine_candidate
import engine_candidate_workbook
import ledger_fields
import package_macro
import report_census
import vba_modules
import workbook_budget
from workbook_formulas import FormulaView, address_of, column_letter

ROOT = Path(__file__).resolve().parents[1]
RATCHET = json.loads((Path(__file__).with_name('retired_sheet_readers.json')).read_text(encoding='utf-8'))
TRACKED = ROOT / 'workbook' / 'retirement-model.xlsm'
BUDGET = ROOT / 'tests' / 'workbook_budget.json'
RETIRED_SHEETS = sorted({sheet for sheets, _ in report_census.RETIRED.values() for sheet in sheets})
_SHEET_DATA = re.compile(rb'<sheetData[ >].*?</sheetData>|<sheetData/>', re.S)
_PROTECTION = re.compile(rb'<sheetProtection[^>]*/>')


class CandidateRulesTest(unittest.TestCase):
    """The rules that need no candidate."""

    def test_python_sheet_names_are_counted(self) -> None:
        """B14: every Python literal naming a retired sheet, by file, equals the pinned census."""
        self.assertEqual(report_census.python_sheet_literals(RETIRED_SHEETS), RATCHET['python'])

    def test_every_family_has_an_owner(self) -> None:
        """B14: each retired family names the unit that takes its readers to 0; Funding_Calc is K-6's, at 0."""
        self.assertEqual({family: owner for family, (_, owner) in report_census.RETIRED.items()},
                         {family: item['owner'] for family, item in RATCHET['formulas'].items()})
        self.assertEqual(RATCHET['formulas']['Funding_Calc']['count'], 0)

    def test_build_refuses_a_candidate_inside_the_repository(self) -> None:
        """2.4: the candidate is built outside the repository or under the ignored scratch/ cache."""
        result = subprocess.run(
            ['bash', str(ROOT / 'tools' / 'build_model.sh'), '--engine-candidate',
             str(ROOT / 'workbook' / 'build-template.xlsx'), str(ROOT / 'workbook' / 'engine-candidate.xlsm')],
            capture_output=True, text=True, check=False, env={'PATH': '/usr/bin:/bin', 'PYTHON_BIN': sys.executable})
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertIn('outside the repository or under scratch/', result.stderr)
        self.assertFalse((ROOT / 'workbook' / 'engine-candidate.xlsm').exists())
        ignored = subprocess.run(['git', 'check-ignore', '-q', 'scratch/engine-candidate/x/retirement-model.xlsm'],
                                 cwd=ROOT, check=False)
        self.assertEqual(ignored.returncode, 0)

    def test_audit_refuses_a_candidate_inside_the_repository(self) -> None:
        """2.4: the candidate audit refuses a path in the repository outside scratch/."""
        self.assertEqual(check_workbook_commit.audit_engine_candidate(ROOT / 'workbook' / 'candidate.xlsm'), 1)

    def test_tracked_workbook_has_no_engine_parts(self) -> None:
        """2.4: the tracked release carries no engine sheet or module, and one that did is refused."""
        self.assertEqual(check_workbook_commit.engine_parts(TRACKED), [])
        check_workbook_commit.refuse_engine_parts(TRACKED)
        with TemporaryDirectory() as directory:
            mutant = Path(directory) / 'mutant.xlsm'
            with ZipFile(TRACKED) as source, ZipFile(mutant, 'w', ZIP_DEFLATED) as output:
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
            package_macro.verify_engine_candidate(TRACKED)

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

    def test_retired_readers(self) -> None:
        """B14: no formula reads Funding_Calc or holds #REF!; the other families equal the ratchet."""
        found = report_census.census(self.candidate)
        print('retired readers: ' + ', '.join(f'{family} {count}' for family, count in found.retired.items()))
        self.assertEqual(found.retired, {family: item['count'] for family, item in RATCHET['formulas'].items()})
        self.assertEqual(found.unresolved, ())
        self.assertEqual(report_census.text_mentions(self.candidate, ['Funding_Calc']), [])
        with ZipFile(self.candidate.path) as archive:
            broken = [part for part in archive.namelist()
                      if part.startswith('xl/') and part.endswith('.xml') and b'#REF!' in archive.read(part)]
        self.assertEqual(broken, [])

    def test_one_runner_and_the_calculate_button(self) -> None:
        """2.4: the candidate carries the engine modules only, no market runner, and one Calculate button."""
        package_macro.verify_engine_candidate(self.candidate.path)
        self.assertEqual(check_workbook_commit.summary_actions(self.candidate.path),
                         [check_workbook_commit.CALCULATE_ACTION])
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
        self.assertEqual(len(self.census.shape), RATCHET['shape'])
        print(f'census: {self.census.size} cells, {len(self.census.names)} names, '
              f'{sum(map(len, self.census.chart_sources.values()))} chart sources, {len(self.census.shape)} shape cells')

    def test_census_cells_are_withheld_and_read_the_stored_shape(self) -> None:
        """B16 by structure: every census cell is gated, and no withheld cell reads the live plan shape."""
        for sheet, cells in self.census.cells.items():
            for address in cells:
                formula = self.candidate.cell(sheet, address).formula or ''
                self.assertTrue(formula.startswith(f'IF({engine_candidate.GATE},'), f'{sheet}!{address}')
                for live in report_census.SHAPE:
                    self.assertIsNone(re.search(re.escape(live) + '(?![0-9])', formula), f'{sheet}!{address}')

    def test_candidate_equals_release_except_where_listed(self) -> None:
        """B15: every sheet, cell, name and protection equals the release but for the listed changes."""
        self.assertEqual(self.candidate.sheetnames,
                         [s for s in self.release.sheetnames if s not in engine_candidate.DROPPED]
                         + [engine_candidate.STATE])
        columns = engine_candidate.ledger_columns()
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
                for address in sorted(set(reference) | set(changed), key=lambda a: address_of(a)[::-1]):
                    before, after = reference.get(address), changed.get(address)
                    kind = _listed(sheet, address, before, after, columns, census,
                                   {a for k, a in (key.split('!', 1) for key in self.census.shape) if k == sheet})
                    if kind is None:
                        other.append(f'{sheet}!{address}')
                    elif kind:
                        listed[kind] = listed.get(kind, 0) + 1
        added = set(self.candidate.names) - set(self.release.names)
        self.assertTrue(all(name.startswith('Engine_') for name in added), sorted(added))
        self.assertEqual(self.release.names, {k: v for k, v in self.candidate.names.items() if k not in added})
        self.assertEqual(self.release.local_names.keys() - {(s, n) for s, n in self.release.local_names
                                                             if s in engine_candidate.DROPPED},
                         set(self.candidate.local_names))
        print('listed differences: ' + ', '.join(f'{kind} {count}' for kind, count in sorted(listed.items())))
        self.assertEqual(other, [], f'{len(other)} unlisted differences')


def _listed(sheet: str, address: str, before: object, after: object, columns: dict[str, list[str]],
            census: set[str], shape: set[str]) -> str | None:
    """The listed kind of one changed cell, ``''`` for no change, or ``None`` for an unlisted change."""
    from workbook_formulas import Cell

    empty = Cell(None, None, '')
    left = before if isinstance(before, Cell) else empty
    right = after if isinstance(after, Cell) else empty
    same = left.formula == right.formula and (left.formula is not None or left.value == right.value)
    column, row = address_of(address)
    if sheet in ledger_fields.SHEETS and column_letter(column) in columns.get(sheet, ()) \
            and ledger_fields.FIRST_ROW <= row <= ledger_fields.LAST_ROW:
        return 'ledger cell cleared' if right.formula is None and right.value in (None, '') else None
    if same:
        return ''
    if right.formula == 'Engine_Banner' and left.formula is None and left.value in (None, ''):
        return 'banner'
    if (sheet, address) == engine_candidate.NOTE_CELL and right.value == engine_candidate.CALCULATE_NOTE:
        return 'Calculate note'
    if sheet == 'Appendix' and right.formula is None and right.value in (None, ''):
        return 'guide entry of a dropped sheet'
    if left.formula is not None and right.formula is not None:
        moved, _ = engine_candidate.repoint(left.formula, sheet) if address in shape else (left.formula, [])
        if address in census:
            gated = {engine_candidate.gate(moved), engine_candidate.gate(moved, chart=True),
                     engine_candidate.gate(moved, zero=True)}
            return 'withheld' if right.formula in gated else None
        if address in shape:
            return 're-pointed' if right.formula == moved else None
    return None


if __name__ == '__main__':
    unittest.main()
