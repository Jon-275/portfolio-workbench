"""Phase 7 of the cutover (unit K9-7): no ``IFERROR`` of the workbook hides an error as a result.

A call that replaces an error with a number, a cell or an expression shows a wrong figure as a right one,
and a blank that something reads does the same one step later. ``iferror_audit`` classifies every call of
the built workbook by the form of its fallback and by what reads its cell. Ten calls failed the rule and
are rewritten; the others stay, each for the reason its class gives.

- E1. Every call is classified: each ``IFERROR`` or ``IFNA`` in a cell, a defined name, a conditional format,
  a validation or a chart has one class, decided by the rule and not by a list of addresses.
- E2. The rule: a call stays only as a ``guard`` (``FALSE()`` or ``TRUE()`` where a logical value is tested:
  in ``AND``, ``OR``, ``NOT``, the condition of an ``IF``, a format or a validation, or as the whole value of
  a cell whose every reader tests it), a ``text`` (not ``OK``, ``current``, empty, a logical word or a number,
  in a cell nothing adds up or computes with), a ``blank`` that nothing reads, or one of the three named
  zeros, each reference to which lies under the test named beside it. A number, a cell, an expression, a
  logical value used as a number, or a blank that something reads, is refused. The rule does not decide
  which way a guard fails: the number of ``FALSE()`` and ``TRUE()`` fallbacks is held by sheet instead.
- E3. A rewrite keeps the valid value: ``IFERROR(N/D,F)`` is ``IF(D=0,F,N/D)`` with the texts of the old
  ``N``, ``D`` and ``F``, so with numbers the value is the old one, a zero or blank divisor included.
  ``Inputs!B136`` loses its call and nothing else: its only error is a scenario selector that is not 1, 2 or
  3, which the scenario check of ``Inputs!B71`` reports.
- E4. No saved value moves. The ten cells hold the values of the build of before. It is shown once by
  comparing the two builds cell by cell, and the counts are in the pull request.
- E5. The counts are shown: the calls are printed by sheet and class, and the totals are held (96 kept in
  cells, one of them since cp5-h7-a, 10 rewritten, 2 outside cells, none refused).
- E6. No engine module changed: the modules have the digest phase 4 holds since unit K9-5. No rewritten
  formula is over 800 characters.
- E7. The engine's code uses no kept blank and no kept zero from a block it loads by sheet and address:
  the two blocks that hold such cells are read through listed addresses, none of which is one of them.

A build holds ``Inputs!B136`` bare and the published v1.7.0 workbook holds it in ``IFERROR``; the build's
audit and the Python reader each take the one text of their layout.

The build moves whole arguments of a long formula to helper cells (unit K9-6). A call is judged in its whole
formula: the audit puts the helpers back, so a call in a helper cell is counted once, at its formula's cell.

With a broken input the ten cells now show the Excel error where they showed 0, the target mix or a blank.

``Parser``, ``Rule`` and ``Sources`` need no workbook. ``Built`` reads the build's formula texts: from the workbook
``RISK_FRESH_WORKBOOK`` names, or else from one it authors without a spreadsheet program, by the route the
build takes before Calc calculates it (plan, author, package, ``engine_candidate.build``). The saved values
need the calculated build, and that test is skipped by name without it.
"""

from __future__ import annotations

from collections import Counter
from contextlib import redirect_stderr, redirect_stdout
from io import StringIO
import os
from pathlib import Path
import re
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

import candidate_layout
import check_workbook_commit
import cp4_gate
from cutover import dispositions
import engine_candidate
import engine_candidate_workbook
import formula_split
import fresh_risk_fixture
import iferror_audit as audit
import investment_results
import ledger_fields
from test_cutover_phase_3 import known_tests
from test_cutover_phase_4 import MODULES, digest
from vba_modules import ENGINE
from workbook_formulas import Area, FormulaView, X, area
import xlsx_read

MIX, METRICS = 'Asset_Allocation', 'Planning Metrics'
_BLEND = ('IFERROR((Inputs!$B$25*{0}99+Inputs!$B$26*{0}100+Inputs!$B$27*{0}101+Inputs!$B$31*{0}102)'
          '/SUM(Inputs!$B$25:$B$27,Inputs!$B$31),{0}99)')
_FINAL = 'INDEX({},MAX(1,Inputs!$B$10-Engine_FirstAge))'
_TAX, _WAGES = (_FINAL.format(candidate_layout.column_range(field))
                for field in ('projection.current_year_tax', 'projection.gross_wages'))
# The divisions as the build of before held them: an error showed as 0 or as the target mix. Six more of them were about the asset
# classes, whose place the funds took.
DIVIDED = {
    f'{MIX}!B103': _BLEND.format('B'),
    f'{MIX}!C103': _BLEND.format('C'),
    f'{METRICS}!B39': ('IF(Engine_BaseStatus="current",IF(OR(Engine_YearCount=0,Inputs!$B$10>Engine_LastAge),"",'
                       'IF((Inputs!$B$10<=Engine_FirstAge),"n/a - no working years",'
                       f'IFERROR({_TAX}/{_WAGES},0))),"")'),
}
# The state selection as the build of before held it: a bad scenario selector showed as a blank state.
SELECTION = 'Inputs!B136'
SELECTED = 'IFERROR(IF(ISBLANK(INDEX($D$136:$F$136,1,$B$4)),"",INDEX($D$136:$F$136,1,$B$4)),"")'
# The calls that stay, by sheet and class, and the two outside cells with their fallbacks.
KEPT = {
    # One more guard since cp5-h7-a, the check of the entered start age (row 67), and 12 since cp5-h5b: in B142 a wrong or
    # missing entry of a past return names its row, also when the cell holds an error. Its two copies on Engine_State do too.
    # One more since cp5-h1-1, the check of the Social Security claim age (row 45). Two fewer since the mixes are chosen by name.
    'Inputs': {'guard': 37, 'text': 8},
    'Risk_Data': {'guard': 32, 'text': 2},
    'Engine_State': {'guard': 26, 'text': 6, 'sentinel': 1},
    # The two mixes are chosen by name: a name that is no mix shows as a blank.
    'Plan Inputs': {'text': 1, 'blank': 9},
    'Path_Ledger': {'guard': 3, 'text': 1, 'sentinel': 1},
    # The status of each fund and mix, in the words the engine refuses it with.
    MIX: {'guard': 1, 'text': 12, 'blank': 1},
    'Fund_List': {'text': 128 + 9},
    'Summary': {'text': 2},
    'Annual Detail': {'text': 1},
    'Income_Targeting': {'sentinel': 1},
}
OUTSIDE = {'Conversion Detail!@format': 'TRUE', 'Path_Ledger!@validation': 'FALSE'}
# The guards by sheet: which way each fails, and where it stands. ``check`` is an argument of AND, OR or NOT
# or the condition of an IF; ``whole`` is the whole value of its cell, format or validation. A guard whose
# fallback changes side, or that moves out of a check, changes a number here.
GUARDS = {
    'Inputs': {('FALSE', 'check'): 23, ('TRUE', 'check'): 14},
    'Risk_Data': {('FALSE', 'whole'): 32},
    'Engine_State': {('FALSE', 'check'): 2, ('TRUE', 'check'): 24},
    MIX: {('FALSE', 'check'): 1},
    'Path_Ledger': {('FALSE', 'whole'): 4},
    'Conversion Detail': {('TRUE', 'whole'): 1},
}
# The cells whose whole value is a guard, and the formulas and names that read them, each testing the value.
CHECK_CELLS = 35
CHECK_READERS = ('Risk_Data!Z1', 'Risk_Data!Z44', 'Risk_Data!Z5', 'Engine_PairIDsValid', 'Engine_StressIDsValid',
                 'Path_Ledger!H3', 'Engine_ViewIdentityValid', 'Engine_ViewCodeValid', 'Engine_ViewRowsValid')
# The readers of the chosen conversion year on its own sheet: each shows nothing, or a prompt, while the
# position is 0, and refers to it twice, in the test and in the branch for a chosen year. One more reader is
# a cell above the comparison table, which the test finds by its sheet; it refers to the position in its test only.
YEAR = 'Income_Targeting'
YEAR_READERS = (f'{YEAR}!F5', *(f'{YEAR}!B{row}' for row in (*range(7, 21), 31, 32)))
# The blocks the engine loads by sheet and address that hold a kept blank or a kept zero, and how many
# addresses of each the engine uses. Every other access to a sheet by a name computed at run time is one of
# the two lines below, which read no value.
LOADS = {('EngineSheetRead', 'Plan Inputs', 'A1:F139'): 347, ('EngineCompare', 'Income_Targeting', 'B5:B36'): 3}
COMPARED = ('B5', 'B21', 'B36')
BY_VARIABLE = ('EngineSheetRead_Owns = (area.Worksheet.index = ThisWorkbook.Worksheets(sheetLabel).index)',
               'With ThisWorkbook.Worksheets(sheetLabel)')
_SHEET_ACCESS = re.compile(r'Worksheets\(([^()]*)\)(?:\.(\w+)(?:\(([^()]*)\))?)?')
# Saved values of the fictional example that only the entries decide, equal on every host.
VALUES = {f'{MIX}!B103': 0.0657547624999999, f'{MIX}!C103': 0.060978362499999994,
          SELECTION: 'TX'}


def division(value: str) -> int:
    """Where the one division outside brackets is in an expression."""
    depth, found = 0, []
    for index, character in enumerate(value):
        depth += (character == '(') - (character == ')')
        if character == '/' and depth == 0:
            found.append(index)
    (index,) = found
    return index


def tested(before: str) -> str:
    """A formula with its one call ``IFERROR(N/D,F)`` written ``IF(D=0,F,N/D)``, the three texts as they were."""
    ((start, end, value, fallback),) = audit.spans(before)
    cut = division(value)
    numerator, divisor = value[:cut], value[cut + 1:]
    return f'{before[:start]}IF({divisor}=0,{fallback},{numerator}/{divisor}){before[end:]}'


def split(place: str) -> tuple[str, str]:
    """A place ``Sheet!A1`` as its sheet and its address."""
    sheet, address = place.rsplit('!', 1)
    return sheet, address


class Parser(unittest.TestCase):
    """The reader of calls: nesting, quoted text, prefixes and malformed calls."""

    def test_calls_nesting_and_literals(self) -> None:
        """Calls are found in the order they open, with their fallbacks whole; text and sheet names hold none."""
        formula = 'IFERROR(IFERROR(A1,0),MAX(1,2))&"IFERROR(,)"&_xlfn.iferror(A1,"x,y")&IFNA(B1,{1,2})&_xlfn.IFNA(C1,D1)'
        self.assertEqual(audit.calls(formula), ['MAX(1,2)', '0', '"x,y"', '{1,2}', 'D1'])
        self.assertEqual(audit.calls('iferror (A1, "X")'), ['"X"'])
        for none in ("'IFERROR(x'!A1+1", '"IFNA(A1,0)"', 'MYIFERROR(A1,0)', 'My.IFNA(A1,0)', 'SUM(A1:A3)'):
            self.assertEqual(audit.calls(none), [], none)
        text = 'IF(A1,IFERROR(B1/C1,D1),"")'
        self.assertEqual(audit.spans(text), [(6, 23, 'B1/C1', 'D1')])
        self.assertEqual(text[6:23], 'IFERROR(B1/C1,D1)')
        for bad in ('IFERROR(A1)', 'IFERROR(A1,0,TRUE)', 'IFERROR(A1,)', 'IFERROR(,0)', 'IFERROR(A1,0', 'IFNA(A1,0))'):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                audit.calls(bad)

    def test_the_rewrite_keeps_the_three_texts(self) -> None:
        """The expected text of a rewrite is the old value, divisor and fallback, moved and not changed."""
        self.assertEqual(tested('IF(A1,IFERROR((B1+B2)/SUM(C1:C2,D1),E1),"")'), 'IF(A1,IF(SUM(C1:C2,D1)=0,E1,(B1+B2)/SUM(C1:C2,D1)),"")')
        for bad in ('IFERROR(A1,0)', 'IFERROR(A1/B1/C1,0)', 'IFERROR(A1/B1,0)+IFERROR(A2/B2,0)', 'A1/B1'):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                tested(bad)


    def test_the_tree_places_calls_and_references(self) -> None:
        """A formula is read into its functions and arguments, and written back as it was."""
        for text in ('COUNT($A$7:INDEX($A$7:$H$131,2,8))', '_xlfn.IFNA(A1,{1,2})', '-A1%+2', 'IF(A1=TRUE,1,TRUE())',
                     "'Plan Inputs'!$B$4&\"x,(y\"", 'INDEX(A1:A9,1):INDEX(A1:A9,3)', 'IF((A1+B1)*2>0,SUM(A1,,B1),"")'):
            with self.subTest(text=text):
                self.assertEqual(audit.render(audit.tree(text)), text)
        self.assertEqual(audit.render(audit.tree(' IF( A1 = 0 , "" , B1 ) ')), 'IF(A1=0,"",B1)')
        # The start of a range that ends at a function's result is an operand of its own.
        (count,) = audit.tree('COUNT($A$7:INDEX($A$7:$H$131,2,8))')
        self.assertEqual([(node.kind, node.text) for node in count.parts[0]],
                         [('operand', '$A$7'), ('operator', ':'), ('function', 'INDEX')])
        self.assertEqual(audit.tree('_xlfn.IFNA(A1,0)')[0].name, 'IFNA')
        for bad in ('IF(A1', 'A1)', 'A1#', 'IF(A1,{1,2)'):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                audit.tree(bad)
        # Where the value of a call ends up: brackets, an outer call and the branches of an IF pass it through.
        for text, where in (('IF(IFERROR(A1,FALSE()),1,2)', 'check'), ('AND(B1,(IFERROR(A1,FALSE())))', 'check'),
                            ('NOT(IF(B1,IFERROR(A1,TRUE()),FALSE))', 'check'), ('IFERROR(A1,FALSE())', 'whole'),
                            ('IF(B1,"B5",(IFERROR(A1,FALSE())))', 'whole'), ('IFERROR(A1,FALSE())*1', 'part of an expression'),
                            ('IF(B1,1,IFERROR(A1,FALSE()))+1', 'part of an expression'),
                            ('SUM(IFERROR(A1,FALSE()),1)', 'an argument of SUM'), ('IF(B1,{1,2},3)', None),
                            ('{1,IFERROR(A1,TRUE())}', 'an item of an array')):
            found = [audit.stands(path, items) for node, path, items in audit.walk(audit.tree(text))
                     if node.kind == 'function' and node.name in audit.CALLS]
            with self.subTest(text=text):
                self.assertEqual(found, [where] if where else [])

    def test_a_quotient_needs_whole_terms(self) -> None:
        """The division the rewrites use adds no brackets, so it takes each of its three texts as one term only."""
        quotient = investment_results.quotient
        self.assertEqual(quotient('(A1+B1)', 'SUM(C1:C2)', 'D1'), 'IF(SUM(C1:C2)=0,D1,(A1+B1)/SUM(C1:C2))')
        self.assertEqual(quotient("'Plan Inputs'!$B$4", '(C1-C2)', '"-"'), "IF((C1-C2)=0,\"-\",'Plan Inputs'!$B$4/(C1-C2))")
        for bad in (('A1+B1', 'C1', '0'), ('A1', 'C1-C2', '0'), ('A1', 'C1', 'D1,E1'), ('-A1', 'C1', '0'), ('A1', '(C1)(C2)', '0'),
                    ('A1', 'SUM(C1', '0'), ('A1', 'C1', ''), ('A1 B1', 'C1', '0'), ('A1', 'C1%', '0')):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                quotient(*bad)


class Rule(unittest.TestCase):
    """E2 on small workbooks: each class, each refusal, and every kind of reader and holder."""

    def setUp(self) -> None:
        """Make a folder for the saved workbooks and start the first workbook."""
        folder = TemporaryDirectory(prefix='phase-7-')
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)
        self.start()

    def start(self) -> None:
        """Start a workbook with an input sheet and a report sheet."""
        self.book = Workbook()
        self.sheet = self.book.active
        self.sheet.title = 'Inputs'
        self.report = self.book.create_sheet('Annual Detail')

    def classified(self, old: bytes = b'<v></v>', new: bytes = b'') -> audit.Audit:
        """Save the workbook as a build is saved, a formula with no value holding none, and classify its calls.

        ``old`` and ``new`` replace one more text in the saved parts, for what the writer cannot be asked to write.
        """
        first, saved = self.folder / 'first.xlsx', self.folder / 'saved.xlsx'
        self.book.save(first)
        with ZipFile(first) as source, ZipFile(saved, 'w') as target:
            for name in source.namelist():
                target.writestr(name, source.read(name).replace(b'<v></v>', b'').replace(old, new))
        with FormulaView(saved) as view:
            return audit.classify(view)

    def one(self, formula: str, cell: str = 'B3') -> tuple[str, str]:
        """The class and the reason of the one call of a formula written to a cell of the input sheet."""
        self.sheet[cell] = '=' + formula
        (call,) = [call for call in self.classified().calls if call.where == f'Inputs!{cell}']
        return call.verdict, call.reason

    def read_through(self, reader: str) -> tuple[str, str]:
        """The class and the reason of the call at ``Inputs!B3`` when the report reads it with the given formula."""
        self.report['D4'] = '=' + reader
        (call,) = [call for call in self.classified().calls if call.where == 'Inputs!B3']
        return call.verdict, call.reason

    def verdict(self, fallback: str, cell: str = 'B3') -> tuple[str, str]:
        """The class and the reason of one call with the given fallback."""
        self.sheet[cell] = f'=IFERROR(B2,{fallback})'
        (call,) = self.classified().calls
        self.assertEqual((call.where, call.kind, call.fallback), (f'Inputs!{cell}', 'cell', fallback))
        return call.verdict, call.reason

    def test_each_class_and_each_refusal(self) -> None:
        """A logical value, a status text and an unread blank stay; a result, a passing word and an unlisted zero do not."""
        for fallback, kept in (('FALSE()', 'guard'), ('TRUE()', 'guard'), ('TRUE', 'guard'), ('"Check the scenario"', 'text'),
                               ('"not current"', 'text'), ('"n/a"', 'text'), ('"-"', 'text'), ('"Step 2 of 3"', 'text'),
                               ('""', 'blank')):
            with self.subTest(fallback=fallback):
                self.assertEqual(self.verdict(fallback), (kept, ''))
        valued = 'reads as a logical value or a number'
        for fallback, reason in (('0', 'no named sentinel'), ('1', 'a number'), ('-0.5', 'a number'), ('1E3', 'a number'),
                                 ('50%', 'a number'), ('B4', 'a cell or an expression'), ('$B$78', 'a cell or an expression'),
                                 ('IF(A1,0,1)', 'a cell or an expression'), ('NA()', 'a cell or an expression'),
                                 ('"OK"', 'passes a check'), ('" current "', 'passes a check'), ('" "', 'passes a check'),
                                 ('"12"', valued), ('"TRUE"', valued), ('"false"', valued), ('"1,000"', valued),
                                 ('"1/2"', valued), ('"12%"', valued), ('"$5"', valued), ('"(5)"', valued),
                                 ('"1E3"', valued), ('"2026-01-02"', valued)):
            with self.subTest(fallback=fallback):
                verdict, said = self.verdict(fallback)
                self.assertEqual(verdict, audit.REFUSED)
                self.assertIn(reason, said)
        self.sheet['B3'] = '=_xlfn.IFNA(B2,0)+IFERROR(B1,"")'
        self.assertEqual([(call.fallback, call.verdict) for call in self.classified().calls], [('0', audit.REFUSED), ('""', 'blank')])

    def test_a_guard_stands_in_a_check(self) -> None:
        """A logical fallback is a guard where a logical value is tested, and is refused where it is used as a value."""
        for formula in ('IF(IFERROR(B2>0,FALSE()),"a","b")', 'AND(B1>0,IFERROR(B2>0,FALSE()))',
                        'IF(NOT((IFERROR(B2>0,TRUE()))),1,2)', 'IF(OR(B1>0,IF(B1=1,IFERROR(B2>0,FALSE()),TRUE)),1,2)',
                        'IF(B1>0,"B2",IFERROR(B2>0,FALSE()))',
                        # The rule does not decide which way a guard fails: this one passes on an error.
                        'IF(IFERROR(B2>0,TRUE()),"OK","Check")'):
            with self.subTest(formula=formula):
                self.assertEqual(self.one(formula), ('guard', ''))
        for formula, reason in (('IFERROR(B2>0,TRUE())*1', 'a logical value that is part of an expression, not in a check'),
                                ('IF(IFERROR(B2>0,FALSE())=FALSE,1,2)', 'a logical value that is part of an expression, not in a check'),
                                ('IF(B1>0,1,IFERROR(B2>0,FALSE()))+1', 'a logical value that is part of an expression, not in a check'),
                                ('SUM(IFERROR(B2>0,FALSE()),1)', 'a logical value that is an argument of SUM, not in a check'),
                                ('CHOOSE(1,IFERROR(B2>0,TRUE()))', 'a logical value that is an argument of CHOOSE, not in a check')):
            with self.subTest(formula=formula):
                self.assertEqual(self.one(formula), (audit.REFUSED, reason))
        self.sheet['B3'] = '=IFERROR(IFERROR(B2>0,FALSE()),TRUE())&""'
        self.assertEqual([(call.fallback, call.verdict) for call in self.classified().calls],
                         [('TRUE()', audit.REFUSED), ('FALSE()', audit.REFUSED)])

    def test_a_check_cell_is_a_guard_while_its_readers_test_it(self) -> None:
        """A call that is the whole value of its cell is a guard only if every reader reads the cell as a logical value."""
        self.sheet['B3'] = '=IF(ISERROR(B2),"B2",IFERROR(B2>0,FALSE()))'
        for reader in ('IF(Inputs!B3,"OK","Check")', 'COUNTIF(Inputs!B1:B5,TRUE)=5', 'IF(AND(Inputs!B3=TRUE,Inputs!B1>0),1,2)',
                       'NOT((Inputs!B3))', 'IF(Inputs!$B$3<>FALSE(),1,2)', 'IF(OR(Inputs!B3,COUNTIF(Inputs!B:B,FALSE)>0),1,2)'):
            with self.subTest(reader=reader):
                self.assertEqual(self.read_through(reader), ('guard', ''))
        loose = (audit.REFUSED, 'a logical value that Annual Detail!D4 reads without testing it')
        for reader in ('Inputs!B3', 'Inputs!B3*1', 'SUM(Inputs!B1:B5)', 'COUNTIF(Inputs!B1:B5,1)', 'IF(Inputs!B1>0,Inputs!B3,FALSE)',
                       'COUNTIF(Inputs!B1:B5,TRUE)+Inputs!B3', 'IF(Inputs!B3=1,1,2)', 'COUNTIF(Inputs!B1:B5,TRUE,1)'):
            with self.subTest(reader=reader):
                self.assertEqual(self.read_through(reader), loose)
        # A defined name that is only the cell passes it on: the formulas that use the name are its readers.
        self.book.defined_names['Ready'] = DefinedName('Ready', attr_text='Inputs!$B$3')
        self.assertEqual(self.read_through('IF(Ready,1,2)'), ('guard', ''))
        self.assertEqual(self.read_through('AND(Ready=TRUE,Inputs!B1>0)'), ('guard', ''))
        self.assertEqual(self.read_through('Ready+0'), loose)
        self.book.defined_names['Ready'] = DefinedName('Ready', attr_text='Inputs!$B$3*1')
        self.assertEqual(self.read_through('IF(Inputs!B3,1,2)'), (audit.REFUSED, 'a logical value that Ready reads without testing it'))

    def test_a_text_is_refused_where_a_formula_computes_with_it(self) -> None:
        """A text stays where it is compared, shown, joined or looked up, and not where it is added up or computed with."""
        self.sheet['B3'] = '=IFERROR(B2,"n/a")'
        for reader in ('IF(Inputs!B3="n/a",1,0)', '"State: "&Inputs!B3', 'COUNTIF(Inputs!B1:B9,"n/a")',
                       'IF(EXACT(Inputs!B3,"OK"),1,0)+1', 'LEFT(Inputs!B3,3)', 'IF(Inputs!B3<>"OK",Inputs!B3,"")'):
            with self.subTest(reader=reader):
                self.assertEqual(self.read_through(reader), ('text', ''))
        for reader, how in (('SUM(Inputs!B1:B9)', 'adds up'), ('MAX(0,(Inputs!B3))', 'adds up'), ('SUMPRODUCT(Inputs!B1:B9,Inputs!C1:C9)', 'adds up'),
                            ('Inputs!B3+1', 'computes with'), ('(Inputs!B3)*2', 'computes with'), ('-Inputs!B3', 'computes with'),
                            ('Inputs!B3%', 'computes with'), ('IF(Inputs!B1>0,Inputs!B3/2,0)', 'computes with')):
            with self.subTest(reader=reader):
                self.assertEqual(self.read_through(reader), (audit.REFUSED, f'a text that Annual Detail!D4 {how}'))
        self.book.defined_names['Shown'] = DefinedName('Shown', attr_text='Inputs!$B$3')
        self.assertEqual(self.read_through('Shown&"."'), ('text', ''))
        self.assertEqual(self.read_through('Shown*2'), (audit.REFUSED, 'a text that Annual Detail!D4 computes with'))

    def test_a_blank_that_is_read_is_refused(self) -> None:
        """A cell, a range, a whole column or row, a name, a format and a validation are readers; a print area is not."""
        # The start of a range that ends at a function's result is read like any other cell of the range.
        for reader in ('Inputs!B3', 'SUM(Inputs!A2:C4)', 'SUM(inputs!$B:$B)', 'SUM(Inputs!2:4)',
                       'SUM(Inputs!B3:INDEX(Inputs!C1:C9,2))'):
            self.report['D4'] = '=' + reader
            with self.subTest(reader=reader):
                self.assertEqual(self.verdict('""'), (audit.REFUSED, 'a blank that Annual Detail!D4 reads'))
        # A reference across several sheets, or to another workbook, is not followed, so it is refused and not passed over.
        for reader in ("SUM('Inputs:Annual Detail'!B3)", '[1]Inputs!B3'):
            self.report['D4'] = '=' + reader
            with self.subTest(reader=reader), self.assertRaisesRegex(ValueError, 'Annual Detail!D4 refers to .* no sheet of the workbook'):
                self.verdict('""')
        del self.report['D4']
        self.assertEqual(self.verdict('""'), ('blank', ''))
        # A print area prints the cell and reads nothing of it. One that computes its extent reads what it computes with.
        self.sheet.print_area = 'A1:C10'
        self.assertEqual(self.verdict('""'), ('blank', ''))
        self.assertEqual(self.classified().print_names, 1)
        printed = b"'Inputs'!$A$1:$C$10"
        for extent, expected in ((b'Inputs!$B$1', ('blank', '')), (b'Inputs!$B$3', (audit.REFUSED, 'a blank that _xlnm.Print_Area reads'))):
            computed = b'Inputs!$A$1:INDEX(Inputs!$C$1:$C$10,MAX(1,' + extent + b'))'
            with self.subTest(extent=extent):
                (call,) = self.classified(printed, computed).calls
                self.assertEqual((call.verdict, call.reason), expected)
        self.assertEqual(self.classified(printed, b'Inputs!$A$1:$C$10').print_names, 1)
        # A named engine block is read by the engine, whether or not a formula uses the name.
        block = DefinedName('Engine_In_Plan', attr_text='Inputs!$B$1:$B$141')
        self.book.defined_names[block.name] = block
        self.assertEqual(self.verdict('""'), (audit.REFUSED, 'a blank that Engine_In_Plan reads'))
        del self.book.defined_names[block.name]
        # A format or a validation reads from every cell of its range: D3 reads B3 where D1 reads B1.
        for fixed, expected in (('$B$1', ('blank', '')), ('B1', (audit.REFUSED, 'a blank that Inputs!@format reads'))):
            self.start()
            self.sheet.conditional_formatting.add('D1:D5', FormulaRule(formula=[f'{fixed}=""']))
            with self.subTest(format=fixed):
                self.assertEqual(self.verdict('""'), expected)
        self.start()
        self.sheet.add_data_validation(DataValidation(type='custom', formula1='LEN(B1)>0', sqref='C1:C5'))
        self.assertEqual(self.verdict('""'), (audit.REFUSED, 'a blank that Inputs!@validation reads'))

    def test_a_zero_stays_only_as_a_named_sentinel(self) -> None:
        """The chosen conversion year may be 0 while every reader tests it for 0 first, and not otherwise."""
        year = self.book.create_sheet('Income_Targeting')
        year['B6'] = '=IFERROR(B5,0)'
        year['B7'] = '=IF($B$6=0,"",INDEX(A1:A9,MAX(1,$B$6)))'
        self.report['D3'] = '=IF(Income_Targeting!$B$6=0,"Choose a retirement age","Age "&Income_Targeting!$B$6)'
        found = self.classified()
        (call,) = found.calls
        self.assertEqual((call.where, call.verdict), ('Income_Targeting!B6', 'sentinel'))
        self.assertEqual(found.uses, {'Income_Targeting!B6': {'Income_Targeting!B7': 2, 'Annual Detail!D3': 2}})
        year['B8'] = '=IF($B$6=0,"",IF(A1>0,INDEX(A1:A9,$B$6),$B$6+1))'
        found = self.classified()
        self.assertEqual((found.calls[0].verdict, found.uses['Income_Targeting!B6']['Income_Targeting!B8']), ('sentinel', 3))
        # Every reference must lie under the test: one beside it, in the branch for 0, or under another test, does not.
        for reader in ('INDEX(A1:A9,MAX(1,$B$6))', 'IF($B$6=0,"x",1)&INDEX(A1:A9,$B$6+1)', 'IF($B$6=0,$B$6,1)',
                       'IF($B$6>=0,"",$B$6)', 'IF(B6=0,"",B6)', 'IF(AND($B$6=0,A1>0),"",$B$6)'):
            year['B8'] = '=' + reader
            (call,) = self.classified().calls
            with self.subTest(reader=reader):
                self.assertEqual((call.verdict, call.reason), (audit.REFUSED, 'a zero that Income_Targeting!B8 reads untested'))
        del year['B8']
        self.report['D5'] = '=IF(Income_Targeting!$B$6=0,"",1)+Income_Targeting!B6*100'
        (call,) = self.classified().calls
        self.assertEqual((call.verdict, call.reason), (audit.REFUSED, 'a zero that Annual Detail!D5 reads untested'))
        del self.report['D5']
        self.sheet['B6'] = '=IFERROR(B5,0)'
        self.assertEqual([(call.where, call.verdict) for call in self.classified().calls],
                         [('Inputs!B6', audit.REFUSED), ('Income_Targeting!B6', 'sentinel')])

    def test_the_count_of_ready_inputs_is_read_under_its_test(self) -> None:
        """The zero of the ready count stays while its reader gives "invalid" unless the count is a number above 0."""
        state = self.book.create_sheet('Engine_State')
        state['B4'] = '=IFERROR(B5,0)'
        self.book.defined_names['Engine_InputsReady'] = DefinedName('Engine_InputsReady', attr_text='Engine_State!$B$4')
        state['B2'] = '=IFERROR(IF(NOT(AND(ISNUMBER(Engine_InputsReady),Engine_InputsReady>0)),"invalid","current"),"invalid")'
        found = self.classified()
        self.assertEqual([(call.where, call.verdict) for call in found.calls],
                         [('Engine_State!B2', 'text'), ('Engine_State!B4', 'sentinel')])
        self.assertEqual(found.uses, {'Engine_State!B4': {'Engine_State!B2': 2, 'Engine_InputsReady': 1}})
        for reader in ('IF(Engine_InputsReady>0,"current","invalid")',
                       'IF(NOT(AND(ISNUMBER(Engine_InputsReady),Engine_InputsReady>0)),"invalid","current")&Engine_InputsReady'):
            state['B2'] = '=' + reader
            (call,) = self.classified().calls
            with self.subTest(reader=reader):
                self.assertEqual((call.verdict, call.reason), (audit.REFUSED, 'a zero that Engine_State!B2 reads untested'))

    def test_a_call_outside_a_cell_is_found(self) -> None:
        """A defined name, a conditional format and a validation cannot hide a call, and admit only a guard."""
        for name, text in (('Live', 'IFERROR(Inputs!$B$3,1)'), ('Shown', 'IFERROR(Inputs!$B$3,"Check")')):
            self.book.defined_names[name] = DefinedName(name, attr_text=text)
        self.sheet.conditional_formatting.add('A1:A5', FormulaRule(formula=['IFERROR(A1>0,TRUE)']))
        self.sheet.add_data_validation(DataValidation(type='custom', formula1='IFERROR(C1>0,FALSE())', sqref='C1:C5'))
        self.sheet.add_data_validation(DataValidation(type='custom', formula1='_xlfn.IFNA(D1,0)>0', sqref='D1:D5'))
        for name, text in (('Valid', 'IFERROR(Inputs!$B$3>0,FALSE())'), ('Tested', 'IF(IFERROR(Inputs!$B$3>0,FALSE()),1,2)')):
            self.book.defined_names[name] = DefinedName(name, attr_text=text)
        self.sheet.add_data_validation(DataValidation(type='custom', formula1='IFERROR(E1>0,TRUE())+0', sqref='E1:E5'))
        found = {(call.where, call.kind, call.fallback): call.verdict for call in self.classified().calls}
        self.assertEqual(found, {('Live', 'name', '1'): audit.REFUSED, ('Shown', 'name', '"Check"'): audit.REFUSED,
                                 ('Valid', 'name', 'FALSE()'): audit.REFUSED, ('Tested', 'name', 'FALSE()'): 'guard',
                                 ('Inputs!@format', 'format', 'TRUE'): 'guard',
                                 ('Inputs!@validation', 'validation', 'FALSE()'): 'guard',
                                 ('Inputs!@validation', 'validation', 'TRUE()'): audit.REFUSED,
                                 ('Inputs!@validation', 'validation', '0'): audit.REFUSED})
        # A call written as no spreadsheet saves it, which the two readers of a formula would place differently, is not judged.
        self.start()
        self.sheet['B3'] = '=iferror (B2,FALSE())'
        with self.assertRaises(ValueError):
            self.classified()


    def test_a_call_in_a_helper_cell_is_judged_in_its_whole_formula(self) -> None:
        """A call the build moved to a helper cell is counted once, at its formula's cell, where it stood before the split."""
        first = formula_split.HELPER_CELLS['Inputs']
        self.assertEqual(first, 'L161')
        # A guard that is the whole of a helper is in a check where its formula reads it: the helper has no readers of its own.
        self.sheet['B3'] = '=IFERROR(IF(B1>0,$L$161,"b"),"Check")'
        self.sheet['L161'] = '=IF($L$162,"x","y")'
        self.sheet['L162'] = '=IFERROR(B2>0,FALSE())'
        found = self.classified()
        self.assertEqual([(call.where, call.fallback, call.verdict, call.stands) for call in found.calls],
                         [('Inputs!B3', '"Check"', 'text', 'whole'), ('Inputs!B3', 'FALSE()', 'guard', 'check')])
        # A blank in a helper is read through its formula: the reader of the formula's cell is the reader of the blank.
        self.sheet['B3'] = '=IF(AND(B1>0,$L$161),"a","b")'
        self.sheet['L161'] = '=OR(B1=2,IFERROR(B2,"")="x")'
        del self.sheet['L162']
        self.assertEqual([(call.where, call.verdict) for call in self.classified().calls], [('Inputs!B3', 'blank')])
        self.report['D4'] = '=Inputs!B3'
        self.assertEqual([(call.where, call.reason) for call in self.classified().calls],
                         [('Inputs!B3', 'a blank that Annual Detail!D4 reads')])
        # A helper that anything but its formula reads, that two formulas read, or that stands where the
        # build puts none, stops the audit: its call would be missed, counted twice or judged out of place.
        for cell, formula, reason in (('D4', '=Inputs!L161', r'Inputs!L161 is a helper cell of a long formula, and Annual Detail!D4 reads'),
                                      ('D4', '=SUM(Inputs!K1:M200)', r'Inputs!L161 is a helper cell'),
                                      ('B4', '=IF($L$161,1,2)', r'Inputs!L161 is a helper cell put back into 2 formulas'),
                                      ('B4', '=IF(B1>0,$L$161+1,2)', r'Inputs!B4: The helper \$L\$161 is not a whole argument')):
            self.start()
            self.sheet['B3'] = '=IF(AND(B1>0,$L$161),"a","b")'
            self.sheet['L161'] = '=IFERROR(B2>0,FALSE())'
            (self.report if cell == 'D4' else self.sheet)[cell] = formula
            with self.subTest(formula=formula), self.assertRaisesRegex(ValueError, reason):
                self.classified()


class Sources(unittest.TestCase):
    """E6 in the sources."""

    def test_engine_is_untouched(self) -> None:
        """No engine module changed with this unit: the CP3 record has the digest of phase 4. test_cp6_scope holds the code since."""
        lines = cp4_gate.recorded_engine()
        self.assertEqual((len(lines), digest(lines)), MODULES)

    def test_no_other_test_is_gone(self) -> None:
        """This unit retired no test: the tests of before, its own and the two it added beside them were the tests then."""
        current = known_tests()
        counts = dispositions.IFERROR_COUNTS
        own = {test for test in current if test.startswith('test_cutover_phase_7.')}
        self.assertEqual(sorted(set(dispositions.IFERROR_ADDED) - current), [])
        self.assertEqual((counts['tests'], len(own | set(dispositions.IFERROR_ADDED))), (0, counts['added']))
        # The closeout then retired and added tests of its own, which its record counts the same way.
        closeout = dispositions.CLOSEOUT_COUNTS
        self.assertEqual(closeout['before'], counts['before'] + counts['added'])
        # The records after the closeout carry the count to now (dispositions.tests_now).
        self.assertEqual(len(current), dispositions.tests_now())


class Built(unittest.TestCase):
    """E1 to E6 on the build: its formula texts, and its saved values when it is calculated."""

    book: Path
    calculated: bool
    view: FormulaView
    found: audit.Audit

    @classmethod
    def setUpClass(cls) -> None:
        """Take the fresh build when one is given; otherwise author the build's formulas without calculating them."""
        given = os.environ.get(fresh_risk_fixture.ENVIRONMENT)
        cls.calculated = bool(given)
        if given:
            cls.book = Path(given)
        else:
            folder = TemporaryDirectory(prefix='phase-7-')
            cls.addClassCleanup(folder.cleanup)
            cls.book = Path(folder.name) / 'engine.xlsx'
            engine_candidate.build(engine_candidate_workbook.author(Path(folder.name)), cls.book, distinguish_unrun=True)
        cls.view = FormulaView(cls.book)
        cls.addClassCleanup(cls.view.close)
        cls.found = audit.classify(cls.view)

    def formula(self, place: str) -> str:
        """The formula text of a cell of the build, as its generator wrote it: the helper cells of a long one put back."""
        text = engine_candidate.whole_formula(self.view, *split(place))
        self.assertIsNotNone(text, place)
        return text or ''

    def formula_outside(self, place: str) -> str:
        """The one formula text held at a place outside the cells."""
        (text,) = [text for where, _, _, text in audit.inventory(self.view) if where == place]
        return text

    def number(self, sheet: str, address: str) -> float:
        """A saved number of the build."""
        value = self.view.cell(sheet, address).value
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            self.fail(f'{sheet}!{address} holds no number: {value!r}')
        return float(value)

    def test_every_call_is_classified(self) -> None:
        """No call is refused, and the calls by sheet and class are the 282 that stay, with two outside cells."""
        self.assertEqual([(call.where, call.fallback, call.reason) for call in self.found.refused], [])
        counts = self.found.counts()
        table = {sheet: {kind: counts[sheet, kind] for kind in audit.KEPT if counts[sheet, kind]}
                 for sheet in dict.fromkeys(sheet for sheet, _ in counts)}
        totals = Counter(kind for (_, kind), number in counts.items() for _ in range(number))
        for sheet, row in table.items():
            print(f'{sheet}: ' + ', '.join(f'{kind} {number}' for kind, number in row.items()))
        outside = {call.where: (call.fallback, call.verdict) for call in self.found.calls if call.kind != 'cell'}
        rewritten = [place for place in (*DIVIDED, SELECTION) if not audit.calls(self.formula(place))]
        print(f'kept in cells: {sum(totals.values())} (' + ', '.join(f'{kind} {totals[kind]}' for kind in audit.KEPT)
              + f'); rewritten: {len(rewritten)}; outside cells: {len(outside)}; refused: {len(self.found.refused)}; '
              f'print names: {self.found.print_names}')
        # A count that moved names the calls it counts: every call of each sheet and class that differs from the table.
        moved = [(sheet, kind) for sheet in dict.fromkeys((*KEPT, *table)) for kind in audit.KEPT
                 if table.get(sheet, {}).get(kind, 0) != KEPT.get(sheet, {}).get(kind, 0)]
        differing = '\n'.join(
            f'{sheet}, {kind}: {table.get(sheet, {}).get(kind, 0)} found, {KEPT.get(sheet, {}).get(kind, 0)} expected: '
            + '; '.join(f'{call.where} {call.fallback}' for call in self.found.calls
                        if (call.sheet, call.verdict, call.kind) == (sheet, kind, 'cell'))
            for sheet, kind in moved)
        self.assertEqual(moved, [], 'the calls of each sheet and class whose count moved:\n' + differing)
        self.assertEqual(table, KEPT)
        self.assertEqual(dict(totals), {'guard': 99, 'text': 170, 'blank': 10, 'sentinel': 3})
        self.assertEqual(outside, {place: (fallback, 'guard') for place, fallback in OUTSIDE.items()})
        self.assertEqual((sum(totals.values()), len(rewritten), len(outside), len(self.found.calls)), (282, 4, 2, 284))
        self.assertEqual(self.found.print_names, 3)

    def test_guards_keep_their_side_and_their_place(self) -> None:
        """The guards by sheet: how many fall to FALSE and to TRUE, in a check or as a whole value, and who reads those."""
        guards = [call for call in self.found.calls if call.verdict == 'guard']
        found: dict[str, Counter[tuple[str, str]]] = {}
        for call in guards:
            found.setdefault(call.sheet, Counter())[call.fallback.upper().removesuffix('()'), call.stands] += 1
        for sheet, row in found.items():
            print(f'{sheet}: ' + ', '.join(f'{side} {where} {number}' for (side, where), number in row.items()))
        self.assertEqual({sheet: dict(row) for sheet, row in found.items()}, GUARDS)
        # The whole-value guards in cells are check cells: every formula and name that reads one tests it.
        cells = [call.where for call in guards if call.stands == 'whole' and call.kind == 'cell']
        self.assertEqual(len(cells), CHECK_CELLS)
        readers = dict.fromkeys(reader for cell in cells for reader in self.found.readers[cell])
        self.assertEqual(tuple(readers), CHECK_READERS)

    def test_rewrites_keep_their_fallback(self) -> None:
        """Each of the three divisions tests its old divisor for zero and keeps its old texts; the selection lost its call."""
        self.assertEqual(len(DIVIDED), 3)
        for place, before in DIVIDED.items():
            with self.subTest(place=place):
                now = self.formula(place)
                self.assertEqual(now, tested(before))
                self.assertEqual(audit.calls(now), [])
                ((_, _, value, fallback),) = audit.spans(before)
                cut = division(value)
                self.assertIn(f'IF({value[cut + 1:]}=0,{fallback},{value})', now)
        ((start, end, value, fallback),) = audit.spans(SELECTED)
        self.assertEqual((start, end, fallback), (0, len(SELECTED), '""'))
        self.assertEqual(self.formula(SELECTION), value)

    def test_sentinels_fail_closed(self) -> None:
        """Each of the three zeros is read only by the check named beside it."""
        zeros = {call.where: call.fallback for call in self.found.calls if call.verdict == 'sentinel'}
        self.assertEqual(zeros, dict.fromkeys(audit.SENTINELS, '0'))
        readers, uses = self.found.readers, self.found.uses
        self.assertEqual({cell: tuple(by) for cell, by in uses.items()}, {cell: readers[cell] for cell in audit.SENTINELS})
        # The count of ready inputs: the base status is "invalid" unless it is a number above 0. The formula
        # refers to the count twice, both times in that test, and the engine reads it through its name.
        self.assertEqual(uses['Engine_State!B4'], {'Engine_State!B2': 2, 'Engine_InputsReady': 1})
        self.assertEqual(self.view.names['Engine_InputsReady'], 'Engine_State!$B$4')
        self.assertIn('IF(NOT(AND(ISNUMBER(Engine_InputsReady),Engine_InputsReady>0)),"invalid",', self.formula('Engine_State!B2'))
        # The pairs of the run: with 0 the path selector admits no pair code.
        self.assertEqual(uses['Path_Ledger!K4'], {'Path_Ledger!@validation': 2})
        self.assertIn('OR(AND(B3>=1,B3<=$K$4),AND(B3>1000,B3<=1000+$K$4),', self.formula_outside('Path_Ledger!@validation'))
        # The chosen conversion year: every reader shows nothing, or a prompt, while it is 0. The rule placed
        # each reference under that test; the number of references of each reader is held here.
        found = readers[f'{YEAR}!B6']
        beside = tuple(place for place in found if split(place)[0] == YEAR)
        self.assertEqual(beside, YEAR_READERS)
        (above,) = [place for place in found if place not in beside]
        self.assertEqual(split(above)[0], ledger_fields.COMPARISON)
        self.assertEqual(uses[f'{YEAR}!B6'], {**dict.fromkeys(YEAR_READERS, 2), above: 1})
        for place in found:
            text = self.formula(place)
            test = 'IF($B$6=0,"' if place in beside else f'IF({YEAR}!$B$6=0,"'
            # The test is made once, and it is the first thing the reader does with the position.
            self.assertEqual((place, text.count(test)), (place, 1))
            self.assertEqual(text.index('$B$6'), text.index(test) + test.index('$B$6'), place)

    def test_the_engine_uses_no_kept_blank_or_zero_from_a_loaded_block(self) -> None:
        """E7: the engine's sources use none of the kept blanks or zeros from a block they load by sheet and address."""
        kept = sorted(call.where for call in self.found.calls if call.verdict in ('blank', 'sentinel'))
        self.assertEqual(len(kept), 13)
        sheets = {split(cell)[0] for cell in kept}
        loads: dict[tuple[str, str, str], set[str]] = {}
        variable: list[str] = []
        for module in ENGINE:
            lines = module.path.read_text(encoding='utf-8').splitlines()
            for number, line in enumerate(lines):
                for sheet, member, block in _SHEET_ACCESS.findall(line):
                    if not sheet.startswith('"'):
                        variable.append(line.strip())
                        continue
                    name = sheet.strip('"')
                    if named := re.fullmatch(r'\s*Set (\w+) = ThisWorkbook\.Worksheets\("[^"]+"\)', line):
                        # A sheet held in a variable: no block read through it holds a kept cell.
                        self.assertEqual(self.kept_through(lines[number + 1:], named[1], name, kept), [], f'{module.name}: {line.strip()}')
                        continue
                    if name not in sheets or member != 'Range':
                        # A sheet that holds a kept cell is read through Range, or asked whether it calculates.
                        self.assertTrue(name not in sheets or member == 'EnableCalculation', f'{module.name}: {line.strip()}')
                        continue
                    self.assertRegex(block, r'^"[A-Z]+[0-9]+(:[A-Z]+[0-9]+)?"$', f'{module.name}: {line.strip()}')
                    held = area(block.strip('"'), name)
                    inside = [cell for cell in kept if split(cell)[0] == name and split(cell)[1] in set(held.cells())]
                    if inside:
                        loads.setdefault((module.name, name, block.strip('"')), set()).update(self.used(lines, number, name, held))
        self.assertEqual(sorted(variable), sorted(BY_VARIABLE))
        self.assertEqual({key: len(cells) for key, cells in loads.items()}, LOADS)
        self.assertEqual(sorted(loads['EngineCompare', YEAR, 'B5:B36'], key=lambda cell: int(cell[1:])), list(COMPARED))
        used = {f'{sheet}!{cell}' for (_, sheet, _), cells in loads.items() for cell in cells}
        self.assertEqual(sorted(used & set(kept)), [])
        print(f'kept blanks and zeros: {len(kept)}; loaded blocks that hold one: {len(loads)}; '
              f'addresses the engine uses from them: {len(used)}, none of them kept')

    def kept_through(self, lines: list[str], variable: str, name: str, kept: list[str]) -> list[str]:
        """The kept cells in the blocks a procedure reads through its variable of a sheet. It may use the variable in no other way."""
        found: list[str] = []
        blocks = 0
        for line in lines:
            if re.match(r'\s*End (Sub|Function)\b', line):
                break
            for mention in re.finditer(rf'\b{variable}\b', line):
                block = re.match(r'\.Range\("([A-Z]+\d+(?::[A-Z]+\d+)?)"\)\.Value2', line[mention.end():])
                self.assertIsNotNone(block, f'a use of {variable} that is not read: {line.strip()}')
                if block:
                    blocks += 1
                    held = set(area(block[1], name).cells())
                    found.extend(cell for cell in kept if split(cell)[0] == name and split(cell)[1] in held)
        self.assertGreater(blocks, 0, variable)
        return found

    def used(self, lines: list[str], number: int, sheet: str, held: Area) -> set[str]:
        """The addresses the engine uses from a block it loaded into a variable on the given line.

        A use is an element by two whole numbers, or a list of addresses given with the variable to the entry
        check. Any other mention of the variable, before it is assigned again or its procedure ends, fails.
        """
        loaded = re.fullmatch(r'\s*(\w+) = ThisWorkbook\.Worksheets\("[^"]+"\)\.Range\("[^"]+"\)\.(?:Value2|Formula)', lines[number])
        self.assertIsNotNone(loaded, lines[number])
        variable = loaded[1] if loaded else ''
        found: set[str] = set()
        for line in lines[number + 1:]:
            if re.match(r'\s*End (Sub|Function)\b', line) or re.match(rf'\s*{variable} = ', line):
                break
            listed = re.fullmatch(rf'\s*CheckEntries held, expressions, "{re.escape(sheet)}", "([A-Z0-9 ]+)"', line)
            if listed and variable in ('held', 'expressions'):
                found.update(listed[1].split())
                continue
            for mention in re.finditer(rf'\b{variable}\b', line):
                element = re.match(r'\((\d+), (\d+)\)', line[mention.end():])
                self.assertIsNotNone(element, f'a use of {variable} that is not read: {line.strip()}')
                if element:
                    found.add(f'{audit.column_letter(held.min_col + int(element[2]) - 1)}{held.min_row + int(element[1]) - 1}')
        self.assertTrue(found, lines[number])
        return found

    def with_selection(self, text: str, folder: Path) -> Path:
        """A copy of the build whose ``Inputs!B136`` holds the given formula text."""
        copy = folder / self.book.name
        part = self.view.parts['Inputs']
        with ZipFile(self.book) as source, ZipFile(copy, 'w', ZIP_DEFLATED) as target:
            for item in source.infolist():
                data = source.read(item.filename)
                if item.filename == part:
                    root = etree.fromstring(data)
                    (formula,) = root.findall(f'.//{X}c[@r="B136"]/{X}f')
                    formula.text = text
                    data = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
                target.writestr(item, data)
        return copy

    def test_the_build_audit_takes_the_bare_selection_only(self) -> None:
        """The audit of a build refuses the published text of ``Inputs!B136``, which showed a bad selector as a blank."""
        bare = self.formula(SELECTION)
        self.assertEqual(SELECTED, f'IFERROR({bare},"")')
        with TemporaryDirectory(prefix='phase-7-') as temporary:
            for text, refused in ((bare, False), (SELECTED, True)):
                folder = Path(temporary) / ('published' if refused else 'bare')
                folder.mkdir()
                copy = self.with_selection(text, folder)
                with self.subTest(text=text), xlsx_read.Workbook(copy) as workbook:
                    if refused:
                        with self.assertRaisesRegex(ValueError, r'Inputs!B136 must hold the active state selection'):
                            check_workbook_commit.audit_state_selection(workbook)
                    else:
                        check_workbook_commit.audit_state_selection(workbook)
                if self.calculated:
                    # The whole audit of the build, on the copy: the selection alone decides it.
                    said, shown = StringIO(), StringIO()
                    with redirect_stderr(said), redirect_stdout(shown):
                        result = check_workbook_commit.audit_engine_candidate(copy)
                    self.assertEqual((result, 'Inputs!B136 must hold the active state selection' in said.getvalue()),
                                     (int(refused), refused), said.getvalue())

    def test_saved_values_hold(self) -> None:
        """The four cells hold their values, and none of their formulas is over 800 characters."""
        for place in (*DIVIDED, SELECTION):
            self.assertLessEqual(len(self.formula(place)), 800, place)
        if not self.calculated:
            self.skipTest(f'The saved values need the calculated build: set {fresh_risk_fixture.ENVIRONMENT}.')
        saved = {place: self.view.cell(*split(place)).value for place in VALUES}
        self.assertEqual(saved, VALUES)
        # The two blended returns are the segments of the market identity that read them.
        segments = [self.number('Engine_State', address) for address in ('BB103', 'BB104')]
        self.assertEqual(segments, [VALUES[f'{MIX}!B103'], VALUES[f'{MIX}!C103']])
        # Tax over wages of the final working year: the quotient of the two ledger cells the formula reads.
        row = 4 + int(self.number('Inputs', 'B10') - self.number('Inputs', 'B8'))
        tax, wages = (self.number(*split(ledger_fields.ref(field, row).replace('$', '')))
                      for field in ('projection.current_year_tax', 'projection.gross_wages'))
        self.assertGreater(wages, 0)
        self.assertEqual(self.number(METRICS, 'B39'), tax / wages)


if __name__ == '__main__':
    unittest.main()
