"""Phase 7 of the cutover (unit K9-7): no ``IFERROR`` of the workbook hides an error as a result.

A call that replaces an error with a number, a cell or an expression shows a wrong figure as a right one,
and a blank that something reads does the same one step later. ``iferror_audit`` classifies every call of
the built workbook by the form of its fallback and by what reads its cell. Ten calls failed the rule and
are rewritten; the others stay, each for the reason its class gives.

- E1. Every call is classified: each ``IFERROR`` or ``IFNA`` in a cell, a defined name, a conditional format,
  a validation or a chart has one class, decided by the rule and not by a list of addresses.
- E2. The rule: a call stays only as a ``guard`` (``FALSE()`` or ``TRUE()`` in a check), a ``text`` (a status
  or label that is not ``OK``, ``current``, empty or a number), a ``blank`` that nothing reads, or one of the
  three named zeros, each read only through the check named beside it. A number, a cell, an expression, or
  a blank that something reads, is refused.
- E3. A rewrite keeps the valid value: ``IFERROR(N/D,F)`` is ``IF(D=0,F,N/D)`` with the texts of the old
  ``N``, ``D`` and ``F``, so with numbers the value is the old one, a zero or blank divisor included.
  ``Inputs!B136`` loses its call and nothing else: its only error is a scenario selector that is not 1, 2 or
  3, which the scenario check of ``Inputs!B71`` reports.
- E4. No saved value moves. The ten cells hold the values of the build of before. It is shown once by
  comparing the two builds cell by cell, and the counts are in the pull request.
- E5. The counts are shown: the calls are printed by sheet and class, and the totals are held (95 kept in
  cells, 10 rewritten, 2 outside cells, none refused).
- E6. No engine module changed: the modules have the digest phase 4 holds since unit K9-5. No rewritten
  formula is over 800 characters.

With a broken input the ten cells now show the Excel error where they showed 0, the target mix or a blank.
In each such state a status cell already reads other than ``OK`` and the market identity is an error, so
the run is refused.

``Parser``, ``Rule`` and ``Sources`` need no workbook. ``Built`` reads the build's formula texts: from the workbook
``RISK_FRESH_WORKBOOK`` names, or else from one it authors without a spreadsheet program, by the route the
build takes before Calc calculates it (plan, author, package, ``engine_candidate.build``). The saved values
need the calculated build, and that test is skipped by name without it.
"""

from __future__ import annotations

from collections import Counter
from hashlib import sha256
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

import candidate_layout
import engine_candidate
import engine_candidate_workbook
import fresh_risk_fixture
import iferror_audit as audit
import ledger_fields
from test_cutover_phase_4 import MODULES, digest
from vba_modules import ENGINE
from workbook_formulas import FormulaView

MIX, METRICS = 'Asset_Allocation', 'Planning Metrics'
_BLEND = ('IFERROR((Inputs!$B$25*{0}99+Inputs!$B$26*{0}100+Inputs!$B$27*{0}101+Inputs!$B$31*{0}102)'
          '/SUM(Inputs!$B$25:$B$27,Inputs!$B$31),{0}99)')
_FINAL = 'INDEX({},MAX(1,Inputs!$B$10-Engine_FirstAge))'
_TAX, _WAGES = (_FINAL.format(candidate_layout.column_range(field))
                for field in ('projection.current_year_tax', 'projection.gross_wages'))
# The nine divisions as the build of before held them: an error showed as 0 or as the target mix.
DIVIDED = {
    **{f'{MIX}!C{row}': f'IFERROR($B{row}/SUM($B$71:$B$75),0)' for row in range(71, 76)},
    f'{MIX}!B90': 'IFERROR(SUMPRODUCT($C$73:$C$75,$B$8:$B$10)/($C$73+$C$74+$C$75),$B$78)',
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
    'Inputs': {'guard': 25, 'text': 8},
    'Risk_Data': {'guard': 32, 'text': 2},
    'Engine_State': {'guard': 2, 'text': 6, 'sentinel': 1},
    'Plan Inputs': {'text': 1, 'blank': 7},
    'Path_Ledger': {'guard': 3, 'text': 1, 'sentinel': 1},
    MIX: {'text': 2},
    'Summary': {'text': 2},
    'Annual Detail': {'text': 1},
    'Income_Targeting': {'sentinel': 1},
}
OUTSIDE = {'Conversion Detail!@format': 'TRUE', 'Path_Ledger!@validation': 'FALSE'}
# The readers of the chosen conversion year on its own sheet: each shows nothing, or a prompt, while the
# position is 0. One more reader is a cell above the comparison table, which the test finds by its sheet.
YEAR = 'Income_Targeting'
YEAR_READERS = (f'{YEAR}!F5', *(f'{YEAR}!B{row}' for row in (*range(7, 21), 31, 32)))
# Saved values of the fictional example that only the entries decide, equal on every host.
VALUES = {f'{MIX}!C71': 0.35, f'{MIX}!C72': 0.2, f'{MIX}!C73': 0.35, f'{MIX}!C74': 0.1, f'{MIX}!C75': 0.0,
          f'{MIX}!B90': 0.04472222222222222, f'{MIX}!B103': 0.06345968749999997, f'{MIX}!C103': 0.05872156249999994,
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

    def classified(self) -> audit.Audit:
        """Save the workbook as a build is saved, a formula with no value holding none, and classify its calls."""
        first, saved = self.folder / 'first.xlsx', self.folder / 'saved.xlsx'
        self.book.save(first)
        with ZipFile(first) as source, ZipFile(saved, 'w') as target:
            for name in source.namelist():
                target.writestr(name, source.read(name).replace(b'<v></v>', b''))
        with FormulaView(saved) as view:
            return audit.classify(view)

    def verdict(self, fallback: str, cell: str = 'B3') -> tuple[str, str]:
        """The class and the reason of one call with the given fallback."""
        self.sheet[cell] = f'=IFERROR(B2,{fallback})'
        (call,) = self.classified().calls
        self.assertEqual((call.where, call.kind, call.fallback), (f'Inputs!{cell}', 'cell', fallback))
        return call.verdict, call.reason

    def test_each_class_and_each_refusal(self) -> None:
        """A logical value, a status text and an unread blank stay; a result, a passing word and an unlisted zero do not."""
        for fallback, kept in (('FALSE()', 'guard'), ('TRUE()', 'guard'), ('TRUE', 'guard'), ('"Check the scenario"', 'text'),
                               ('"not current"', 'text'), ('""', 'blank')):
            with self.subTest(fallback=fallback):
                self.assertEqual(self.verdict(fallback), (kept, ''))
        for fallback, reason in (('0', 'no named sentinel'), ('1', 'a number'), ('-0.5', 'a number'), ('1E3', 'a number'),
                                 ('50%', 'a number'), ('B4', 'a cell or an expression'), ('$B$78', 'a cell or an expression'),
                                 ('IF(A1,0,1)', 'a cell or an expression'), ('NA()', 'a cell or an expression'),
                                 ('"OK"', 'passes a check'), ('" current "', 'passes a check'), ('"12"', 'reads as a number'),
                                 ('" "', 'passes a check')):
            with self.subTest(fallback=fallback):
                verdict, said = self.verdict(fallback)
                self.assertEqual(verdict, audit.REFUSED)
                self.assertIn(reason, said)
        self.sheet['B3'] = '=_xlfn.IFNA(B2,0)+IFERROR(B1,"")'
        self.assertEqual([(call.fallback, call.verdict) for call in self.classified().calls], [('0', audit.REFUSED), ('""', 'blank')])

    def test_a_blank_that_is_read_is_refused(self) -> None:
        """A cell, a range, a whole column or row, a name, a format and a validation are readers; a print area is not."""
        for reader in ('Inputs!B3', 'SUM(Inputs!A2:C4)', 'SUM(inputs!$B:$B)', 'SUM(Inputs!2:4)'):
            self.report['D4'] = '=' + reader
            with self.subTest(reader=reader):
                self.assertEqual(self.verdict('""'), (audit.REFUSED, 'a blank that Annual Detail!D4 reads'))
        del self.report['D4']
        self.assertEqual(self.verdict('""'), ('blank', ''))
        # A print area shows the cell and computes nothing with it.
        self.sheet.print_area = 'A1:C10'
        self.assertEqual(self.verdict('""'), ('blank', ''))
        self.assertEqual(self.classified().print_names, 1)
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
        (call,) = self.classified().calls
        self.assertEqual((call.where, call.verdict), ('Income_Targeting!B6', 'sentinel'))
        year['B8'] = '=INDEX(A1:A9,MAX(1,$B$6))'
        (call,) = self.classified().calls
        self.assertEqual((call.verdict, call.reason), (audit.REFUSED, 'a zero that Income_Targeting!B8 reads untested'))
        del year['B8']
        self.sheet['B6'] = '=IFERROR(B5,0)'
        self.assertEqual([(call.where, call.verdict) for call in self.classified().calls],
                         [('Inputs!B6', audit.REFUSED), ('Income_Targeting!B6', 'sentinel')])

    def test_a_call_outside_a_cell_is_found(self) -> None:
        """A defined name, a conditional format and a validation cannot hide a call, and admit only a guard."""
        for name, text in (('Live', 'IFERROR(Inputs!$B$3,1)'), ('Shown', 'IFERROR(Inputs!$B$3,"Check")')):
            self.book.defined_names[name] = DefinedName(name, attr_text=text)
        self.sheet.conditional_formatting.add('A1:A5', FormulaRule(formula=['IFERROR(A1>0,TRUE)']))
        self.sheet.add_data_validation(DataValidation(type='custom', formula1='IFERROR(C1>0,FALSE())', sqref='C1:C5'))
        self.sheet.add_data_validation(DataValidation(type='custom', formula1='_xlfn.IFNA(D1,0)>0', sqref='D1:D5'))
        found = {(call.where, call.kind, call.fallback): call.verdict for call in self.classified().calls}
        self.assertEqual(found, {('Live', 'name', '1'): audit.REFUSED, ('Shown', 'name', '"Check"'): audit.REFUSED,
                                 ('Inputs!@format', 'format', 'TRUE'): 'guard',
                                 ('Inputs!@validation', 'validation', 'FALSE()'): 'guard',
                                 ('Inputs!@validation', 'validation', '0'): audit.REFUSED})


class Sources(unittest.TestCase):
    """E6 in the sources."""

    def test_engine_is_untouched(self) -> None:
        """No engine module changed with this unit: their digest is the one phase 4 holds since unit K9-5."""
        lines = [f'{module.name}\t{sha256(module.path.read_bytes()).hexdigest()}' for module in ENGINE]
        self.assertEqual((len(lines), digest(lines)), MODULES)
        self.assertEqual(MODULES, (31, '771509e3794c52776e22db0cce503680b606a9bea3aa28b6bfbcb0a56812420f'))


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
        """The formula text of a cell of the build."""
        text = self.view.cell(*split(place)).formula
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
        """No call is refused, and the calls by sheet and class are the 95 that stay, with two outside cells."""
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
              f'print names not taken as readers: {self.found.print_names}')
        self.assertEqual(table, KEPT)
        self.assertEqual(dict(totals), {'guard': 62, 'text': 23, 'blank': 7, 'sentinel': 3})
        self.assertEqual(outside, {place: (fallback, 'guard') for place, fallback in OUTSIDE.items()})
        self.assertEqual((sum(totals.values()), len(rewritten), len(outside), len(self.found.calls)), (95, 10, 2, 97))
        self.assertEqual(self.found.print_names, 3)

    def test_rewrites_keep_their_fallback(self) -> None:
        """Each of the nine divisions tests its old divisor for zero and keeps its old texts; the selection lost its call."""
        self.assertEqual(len(DIVIDED), 9)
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
        readers = self.found.readers
        # The count of ready inputs: the base status is "invalid" unless it is a number above 0.
        self.assertEqual(readers['Engine_State!B4'], ('Engine_State!B2', 'Engine_InputsReady'))
        self.assertEqual(self.view.names['Engine_InputsReady'], 'Engine_State!$B$4')
        self.assertIn('IF(NOT(AND(ISNUMBER(Engine_InputsReady),Engine_InputsReady>0)),"invalid",', self.formula('Engine_State!B2'))
        # The pairs of the run: with 0 the path selector admits no pair code.
        self.assertEqual(readers['Path_Ledger!K4'], ('Path_Ledger!@validation',))
        self.assertIn('OR(AND(B3>=1,B3<=$K$4),AND(B3>1000,B3<=1000+$K$4),', self.formula_outside('Path_Ledger!@validation'))
        # The chosen conversion year: every reader shows nothing, or a prompt, while it is 0.
        found = readers[f'{YEAR}!B6']
        beside = tuple(place for place in found if split(place)[0] == YEAR)
        self.assertEqual(beside, YEAR_READERS)
        self.assertEqual([split(place)[0] for place in found if place not in beside], [ledger_fields.COMPARISON])
        for place in found:
            text = self.formula(place)
            test = 'IF($B$6=0,"' if place in beside else f'IF({YEAR}!$B$6=0,"'
            # The test is made once, and it is the first thing the reader does with the position.
            self.assertEqual((place, text.count(test)), (place, 1))
            self.assertEqual(text.index('$B$6'), text.index(test) + test.index('$B$6'), place)

    def test_saved_values_hold(self) -> None:
        """The ten cells hold the values of the build of before, and none of their formulas is over 800 characters."""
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
