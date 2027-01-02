"""Summary says what the result is and how to read it, and a stopped run says why in words (cp6-u2).

- R1. ``Summary!B4``, on page 1, has one text for each state of the base result. It reads the status and the review year, and
  works out no state itself. Page 1 prints it, so a page with no figures says why.
- R2. Page 6 ends with three lines: Withdrawals, Returns and Not included. Nothing else on Summary looks different.
- M1. The dialog has a sentence for each stop code ``EngineSettle`` raises. The outcome a run keeps does not change.
- M2. The dialog names an entry by its cell on Plan Inputs, and only where the hidden cell holds a plain link to it.
- M3. The general refusal quotes what Plan Inputs asks for, when it asks for something.
- P1. Both readers refuse a Medicare start age outside 0 to 126 when healthcare is priced by person. This is the one refusal that
  L07 changes: the workbook had it, and the Python reader did not.

The macros run here in the package's own interpreter on the formulas of the authored workbook. Excel is not started. ``InCalc``
runs the same dialog text and the live states in LibreOffice. It is skipped by name unless ``ENGINE_PARITY_REQUIRE_CALC=1``, and
then needs a built workbook in ``RISK_FRESH_WORKBOOK``: it builds none.
"""
from __future__ import annotations

import os
import re
from functools import cache
from pathlib import Path
from shutil import copyfile
from tempfile import TemporaryDirectory
from typing import Any, NamedTuple
from unittest import SkipTest, TestCase, main
from unittest.mock import patch
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
from openpyxl import load_workbook

import cp4_gate as gate
import input_order
import policy_moves as chain
from risk_engine import plan_inputs
from risk_engine.scenario import ScenarioError
from vba_modules import ENGINE, sources
from workbook_formulas import FormulaView, X

PLAN = 'Plan Inputs'
# What Summary!B4 says in each state. In 'review' the year is 2051.
RESULT = {
    'invalid': 'An entry needs attention. Choose Calculate plan to see which one.',
    'none': 'Not calculated yet. Choose Calculate plan.',
    'stale': 'Out of date. Choose Calculate plan.',
    'review': 'Needs review from 2051. Later years are not shown.',
    'current': 'Up to date with the inputs.',
}
INVALID_BANNER = 'An entry needs attention. Choose Calculate plan to see which one.'
READING = {
    'B189': 'How to read these results',
    'B190': 'Withdrawals',
    'D190': 'Before tax. The year’s taxes are paid from income and withdrawals.',
    'B191': 'Returns',
    'D191': 'The base plan earns your investment mix’s expected return every year, after fees. Returns include inflation.',
    'B192': 'Not included',
    'D192': 'Local, property and sales taxes, moves between states, life insurance and changes in state law. The plan never takes a '
            'taxed HSA withdrawal to cover a shortfall. The guides have the full list.',
}
MARKET = ('Market risk needs a plan with at least one year after the opening year. '
          'Check Plan through age and any message on Plan Inputs.')
# US Letter leaves 729 points between the margins. A taller page would print on two sheets.
TALLEST = 727
SENTENCES = {
    'S2': 'the withdrawal does not match its split between accounts',
    'S3': 'the Roth withdrawal does not match its parts',
    'S4': 'the taxes paid and still owed do not add up to the taxes due',
    'S5': 'the spending paid and still owed does not add up to the spending due',
    'S6': "the year's cash does not add up",
    'S7': 'the brokerage cost basis or gain does not add up',
    'S8': 'an account balance does not add up',
    'S9': 'a result is not a number',
    'S11': "the shortfall does not match the year's status",
    'S12': 'the required withdrawal does not agree with the rest of the year',
}
FAULT = 'This is a fault in the workbook, not in your entries. No results were changed. Please report it with code '
STOPPED = 'Calculation stopped. '
NOT_REFRESHED = ' Could not refresh the workbook. Recalculate before using the results.'
GENERAL = 'Check the active plan inputs.'
# What the dialog says of a selected value while no scenario is chosen.
NO_SCENARIO = 'Choose scenario 1, 2 or 3 in Scenario to view or edit (Plan Inputs!B4).'


def told(code: str, where: str = '') -> str:
    """Return what the dialog says of a stop code, typed from the plan."""
    return f'The calculation stopped{where}: {SENTENCES[re.sub("[a-z]$", "", code)]}. {FAULT}{code}.'


# The scenario in use, what the run says and what the dialog says.
TRANSLATED = (
    (1, 'InputAboveCap: Inputs!B25 is above the cap.', 'InputAboveCap: Plan Inputs!D28 is above the cap.'),
    (2, 'InputAboveCap: Inputs!B25 is above the cap.', 'InputAboveCap: Plan Inputs!E28 is above the cap.'),
    (3, 'InputAboveCap: Inputs!B25 is above the cap.', 'InputAboveCap: Plan Inputs!F28 is above the cap.'),
    (1, 'Calculation error at Inputs!B8 formula', 'Calculation error at Plan Inputs!D12 formula'),
    (1, 'Calculation error at Inputs!B131', 'Calculation error at Plan Inputs!B60'),
    (3, 'Calculation error at Inputs!$B$130', 'Calculation error at Plan Inputs!B8'),
    (1, 'Enter a number at Inputs!C75', 'Enter a number at Plan Inputs!C132'),
    (1, 'Enter a year at Inputs!B76', 'Enter a year at Plan Inputs!B133'),
    (2, 'Enter a rate on Plan Inputs row 62 (Inputs!B41).', 'Enter a rate on Plan Inputs row 62 (Plan Inputs!E62).'),
    # The workbook names the hidden cell and the visible ones that feed it. Only the visible ones stay, one or more.
    (1, 'Calculation error at Inputs!B25 fed by Plan Inputs!E28', 'Calculation error at Plan Inputs!E28'),
    (1, 'Calculation error at Inputs!B8 fed by Plan Inputs!D12', 'Calculation error at Plan Inputs!D12'),
    (2, 'Calculation error at Inputs!B25 fed by Plan Inputs!D28 Plan Inputs!E28', 'Calculation error at Plan Inputs!D28 Plan Inputs!E28'),
    # Left alone: a visible cell or row, a row of the hidden sheet, two cells, a range, and a cell that holds no link.
    (1, 'Enter a whole age from 72 to 120 on Plan Inputs row 92, or leave it blank.', None),
    (1, 'Remove the formula at Plan Inputs!D12', None),
    (1, 'Enter a birth year (Plan Inputs!D12) first.', None),
    (1, 'Enter a birth year (Plan Inputs!D8) first.', None),
    (1, 'Remove the formula at Plan Inputs!D8', None),    # Inputs!D8 holds a link, and this is not that cell
    (1, 'Inputs row 148 needs 1 or 2, for a benefit in row 44.', None),
    (1, 'Check taxable basis at Inputs!B25/B51.', None),
    (1, 'Expected Inputs!B75:C83.', None),
    (1, 'Calculation error at Inputs!B70 formula', None),
    (1, 'Remove the formula at Tax_Tables!B413', None),
)


class Built(NamedTuple):
    """What the tests read of the authored workbook."""

    formulas: dict[str, dict[str, str]]
    values: dict[str, dict[str, Any]]
    heights: dict[int, float]
    merged: set[str]
    names: dict[str, str]


@cache
def built() -> Built:
    """Read the authored workbook once."""
    with FormulaView(gate.authored()) as view:
        cells = {sheet: view.sheet(sheet) for sheet in ('Summary', 'Engine_State', 'Inputs', PLAN)}
        root = etree.fromstring(view.archive.read(view.parts['Summary']))
        names = {**view.names, **{f'{sheet}!{name}': text for (sheet, name), text in view.local_names.items()}}
    return Built({sheet: {address: cell.formula for address, cell in own.items() if cell.formula is not None} for sheet, own in cells.items()},
                 {sheet: {address: cell.value for address, cell in own.items() if cell.formula is None} for sheet, own in cells.items()},
                 {int(row.get('r')): float(row.get('ht', 18)) for row in root.iter(f'{X}row')},
                 {node.get('ref') for node in root.iter(f'{X}mergeCell')}, names)


@cache
def excel() -> Any:
    """Open an Excel instance in memory with the links of Plan Inputs, the two lines of state and the Runner's module."""
    from pyopenvba.apps.excel import ExcelApplication

    app = ExcelApplication()
    book = app.add_workbook()
    for sheet in ('Inputs', PLAN, 'State'):
        book.vba_get('Worksheets').vba_call('Add').vba_set('Name', sheet)
    held = built().formulas['Inputs']
    for address in ('D7', 'E7', 'B7', 'D8', 'B8', *(f'{column}{row}' for row in (25, 41) for column in 'BDEF'), 'B130', 'B131', 'B75', 'C75', 'B76', 'C76'):
        app.sheet('Inputs').set_value(address, '=' + held[address])
    app.sheet('State').set_value('B3', '=' + state_formula(built().formulas['Engine_State']['B3']))
    app.sheet('State').set_value('B4', '=' + state_formula(built().formulas['Summary']['B4']))
    text = sources(ENGINE)
    for name in ('EngineTypes', 'EngineSheetRead', 'EngineRunner'):
        app.add_module(text[name], name=name)
    app.add_module('Attribute VB_Name = "EngineSettle"\nPublic EngineSettle_FaultYear As Long\n'
                   'Public Sub SetYear(ByVal value As Long)\n    EngineSettle_FaultYear = value\nEnd Sub\n', name='EngineSettle')
    return app


def state_formula(formula: str) -> str:
    """Point the three names a line of state reads at the test's own cells."""
    for name, cell in (('Engine_BaseStatus', '$A$1'), ('Engine_ReviewYear', '$A$2'), ('Engine_ReviewRule', '$A$3')):
        formula = formula.replace(name, cell)
    return formula


def shown(message: str, *, scenario: float | str = 1, year: int = 0, rows: float = 61, asks: str = 'Ready to review') -> str:
    """Return the dialog's text for a message of a run."""
    app = excel()
    app.sheet(PLAN).set_value('B4', scenario)
    app.sheet(PLAN).set_value('A3', asks)
    app.sheet('Inputs').set_value('B70', rows)
    app.run('EngineSettle.SetYear', year)
    return str(app.run('EngineRunner.DialogText', message))


class ResultLine(TestCase):
    """R1."""

    def test_each_state_has_its_text(self) -> None:
        sheet = excel().sheet('State')
        for state, text in RESULT.items():
            with self.subTest(state=state):
                for address, value in (('A1', state), ('A2', 2051), ('A3', 'StepBudget')):
                    sheet.set_value(address, value)
                self.assertEqual(sheet.value('B4'), text)
                self.assertEqual(sheet.value('B3'), {
                    'invalid': INVALID_BANNER, 'none': 'Calculate the plan.', 'stale': 'Results are out of date. Calculate.', 'current': '',
                    'review': 'The plan needs review from 2051 (StepBudget). Later years are not shown.'}[state])

    def test_the_line_reads_the_status_and_stands_on_page_one(self) -> None:
        formula = built().formulas['Summary']['B4']
        self.assertEqual(set(re.findall(r'[A-Za-z_]+(?:![$A-Z0-9]+)|Engine_\w+', re.sub('"[^"]*"', '', formula))),
                         {'Engine_BaseStatus', 'Engine_ReviewYear'})
        self.assertIn('B4:I4', built().merged)
        self.assertEqual(built().names['Summary!_xlnm.Print_Area'], 'Summary!$B$2:$I$192')

    def test_the_market_message_says_what_is_missing(self) -> None:
        self.assertIn(f'IF(Inputs!B70<2,"{MARKET}",', built().formulas['Engine_State']['BF57'])


class Reading(TestCase):
    """R2."""

    def test_page_six_ends_with_the_three_lines(self) -> None:
        values = built().values['Summary']
        self.assertEqual({address: values.get(address) for address in READING}, READING)
        self.assertLessEqual({'B189:I189', *(f'{left}{row}:{right}{row}' for row in (190, 191, 192) for left, right in ('BC', 'DI'))},
                             built().merged)
        last = [int(re.sub('[A-Z]', '', address)) for cells in (values, built().formulas['Summary']) for address in cells if address[0] in 'BCDEFGHI']
        self.assertEqual(max(last), 192)

    def test_each_page_of_the_report_fits_on_its_sheet(self) -> None:
        """The rows of each of the six pages are no taller than US Letter leaves."""
        for first in range(1, 193, 32):
            with self.subTest(page=first // 32 + 1):
                self.assertLessEqual(sum(built().heights[row] for row in range(max(first, 2), first + 32)), TALLEST)

    def test_each_printed_page_says_it_is_an_estimate_and_not_advice(self) -> None:
        """The foot of the two sheets made for printing."""
        with FormulaView(gate.authored()) as view:
            for sheet in ('Summary', 'Annual Detail'):
                with self.subTest(sheet):
                    self.assertIn(b'Educational planning estimate, not advice.&amp;R', view.archive.read(view.parts[sheet]))

    def test_nothing_else_on_summary_looks_different(self) -> None:
        """Take out the new cells, those about the funds and the size of the age title: the looks are those of the end of L06, but for the tab color and the footer."""
        with TemporaryDirectory() as scratch:
            book = Path(scratch) / 'before.xlsx'
            with FormulaView(gate.authored()) as view, ZipFile(book, 'w', ZIP_DEFLATED) as output:
                for part in view.archive.namelist():
                    data = view.archive.read(part)
                    if part == view.parts['Summary']:
                        data = without_the_task(data)
                    elif part == 'xl/charts/chart1.xml':
                        data = without_the_title_size(data)
                    output.writestr(part, data)
            found = gate.looks_of(book)['Summary']
        held = {name: steps[''] for name, steps in chain.chain()['looks']['Summary'].items()}
        self.assertEqual({name: look for name, look in found.items() if held.get(name) != look and name not in ('sheetPr', 'headerFooter')}, {})
        self.assertEqual(held.keys() - found.keys(), set())


def without_the_title_size(data: bytes) -> bytes:
    """Take the size and font of the age title out of the chart of Summary (cp6-look-fixes)."""
    root = etree.fromstring(data)
    chart, drawing = '{http://schemas.openxmlformats.org/drawingml/2006/chart}', '{http://schemas.openxmlformats.org/drawingml/2006/main}'
    run = root.find(f'.//{chart}catAx/{chart}title//{drawing}r')
    run.remove(run.find(drawing + 'rPr'))
    return etree.tostring(root)


def without_the_task(data: bytes) -> bytes:
    """Take the result line, the three lines, the educational statement and the lines about the funds out of Summary's part."""
    root = etree.fromstring(data)
    funds = ('B32', 'B83', 'B158', 'B159', 'B160')
    for row in root.findall(f'{X}sheetData/{X}row'):
        number = int(row.get('r'))
        if number > 189:
            row.getparent().remove(row)
        elif number in (32, 83, 157, 158, 159, 160):
            row.set('ht', '6' if number == 83 else '18')
            for cell in [cell for cell in row if cell.get('r') in funds]:
                row.remove(cell)
        elif number in (4, 188, 189):
            row.set('ht', '18')
            for cell in row:
                if number != 4 or cell.get('r') == 'B4':
                    row.remove(cell)
    block = root.find(f'{X}mergeCells')
    for node in list(block):
        if node.get('ref') in ('B4:I4', *(f'{address}:I{address[1:]}' for address in funds)) or int(re.sub('[A-Z]', '', node.get('ref').split(':')[0])) > 187:
            block.remove(node)
    block.set('count', str(len(block)))
    for node in root.iter(f'{X}conditionalFormatting'):
        node.set('sqref', node.get('sqref').replace(' B82:B84 ', ' B82 B84 '))
    root.find(f'{X}dimension').set('ref', 'A1:O187')
    return etree.tostring(root)


class Dialog(TestCase):
    """M1, M2 and M3."""

    def test_every_code_the_engine_raises_has_its_sentence(self) -> None:
        source = sources(ENGINE)['EngineSettle']
        raised = set(re.findall(r'CheckGap k, "(S\d+[a-z]?)"', source))
        self.assertEqual({re.sub('[a-z]$', '', code) for code in raised}, SENTENCES.keys())
        for code in sorted(raised):
            with self.subTest(code=code):
                self.assertEqual(shown(STOPPED + code, year=2051), told(code, ' in 2051'))
        self.assertEqual(shown(STOPPED + 'S4'), told('S4'))
        self.assertEqual(shown(STOPPED + 'S4' + NOT_REFRESHED), told('S4') + NOT_REFRESHED)
        self.assertIn(': a check of the calculation failed. ', shown(STOPPED + 'S10'))

    def test_a_market_stop_keeps_its_own_words(self) -> None:
        text = 'Failed on path 1003 in 2051 (error 20734). {}. No cells changed. Any previous batch remains in place.'
        self.assertEqual(shown(text.format('S5'), year=2051), text.format('The spending paid and still owed does not add up to the spending due (code S5)'))

    def test_a_text_without_a_code_stays(self) -> None:
        for text in ('Calculation cancelled. The prior results are unchanged.', 'Calculation stopped. Check Tax_Tables!S4.',
                     'Calculation stopped. S4x5', 'Calculation stopped. USS4', 'Calculate the plan before the market results.'):
            with self.subTest(text=text):
                self.assertEqual(shown(text, year=2051), text)

    def test_an_entry_is_named_where_a_person_can_see_it(self) -> None:
        for scenario, said, says in TRANSLATED:
            with self.subTest(said=said, scenario=scenario):
                self.assertEqual(shown(STOPPED + said, scenario=scenario), STOPPED + (says or said))

    def test_the_general_refusal_quotes_the_page(self) -> None:
        for asks, quoted in (('Check healthcare inputs', 'Check healthcare inputs.'), ('Choose a scenario.', 'Choose a scenario.')):
            self.assertEqual(shown(STOPPED + GENERAL, rows=0, asks=asks), f'{STOPPED}{GENERAL} Plan Inputs says: {quoted}')
        self.assertEqual(shown(STOPPED + GENERAL + NOT_REFRESHED, rows=0, asks='Check healthcare inputs'),
                         f'{STOPPED}{GENERAL} Plan Inputs says: Check healthcare inputs.{NOT_REFRESHED}')
        # The page says it is ready: it has nothing to add.
        self.assertEqual(shown(STOPPED + GENERAL), STOPPED + GENERAL)

    def test_an_entry_that_cannot_be_named_quotes_the_page(self) -> None:
        """A hidden cell that holds no link has no visible cell, so it stays and the page says what is missing."""
        said = STOPPED + 'Calculation error at Inputs!B70 formula'
        for scenario in (1, '', 4):
            self.assertEqual(shown(said, scenario=scenario, rows=0, asks='Check healthcare inputs'), f'{said}. Plan Inputs says: Check healthcare inputs.')
        self.assertEqual(shown(STOPPED + 'Calculation error at Inputs!B25 formula', rows=0, asks='Choose a scenario'),
                         STOPPED + 'Calculation error at Plan Inputs!D28 formula')

    def test_no_scenario_is_said_in_place_of_a_hidden_cell(self) -> None:
        """Without a scenario a selected value has no column, so the dialog names the scenario entry and no hidden cell.

        Excel keeps "Calculation error at Inputs!B7 formula" for a blank, a word, 0, 4 and -1 in Plan Inputs!B4. The live test
        in LibreOffice cannot show this: it reads a cell with an error as a number, so a run there refuses the mix first.
        """
        for scenario in ('', 0, 4, 2.5, 'two'):
            for said in ('Calculation error at Inputs!B7 formula', 'Calculation error at Inputs!B25', 'Expected a number at Inputs!$B$25',
                         'InputAboveCap: Inputs!B25 is above the cap.', 'Enter a rate on Plan Inputs row 62 (Inputs!B41).'):
                with self.subTest(said=said, scenario=scenario):
                    self.assertEqual(shown(STOPPED + said, scenario=scenario, rows=0, asks='Check scenario and ages'), STOPPED + NO_SCENARIO)
        # The words before the sentence and after it stay.
        self.assertEqual(shown(STOPPED + 'Calculation error at Inputs!B7 formula' + NOT_REFRESHED, scenario=''), STOPPED + NO_SCENARIO + NOT_REFRESHED)
        self.assertEqual(shown(STOPPED + 'InputAboveCap: Inputs!B25 is above the cap.' + NOT_REFRESHED, scenario=4), STOPPED + NO_SCENARIO + NOT_REFRESHED)
        self.assertEqual(shown('Calculation error at Inputs!B7 formula', scenario=''), NO_SCENARIO)
        # An entry of every scenario, a visible cell, a pair and a range do not depend on the scenario.
        for said, says in (('Calculation error at Inputs!B131', 'Calculation error at Plan Inputs!B60'),
                           ('Calculation error at Inputs!B25 fed by Plan Inputs!E28', 'Calculation error at Plan Inputs!E28'),
                           ('Remove the formula at Plan Inputs!D12', None), ('Check taxable basis at Inputs!B25/B51.', None),
                           ('Expected Inputs!B75:C83.', None)):
            with self.subTest(said=said):
                self.assertEqual(shown(STOPPED + said, scenario=''), STOPPED + (says or said))
        # With a scenario the cell is named, as before.
        self.assertEqual(shown(STOPPED + 'Calculation error at Inputs!B7 formula', scenario=2), STOPPED + 'Calculation error at Plan Inputs!E11 formula')

    def test_a_text_that_cannot_be_worked_out_comes_back_as_given(self) -> None:
        """The sheets are missing here, so each read fails. The stop code needs none."""
        from pyopenvba.apps.excel import ExcelApplication

        bare = ExcelApplication()
        bare.add_workbook()
        text = sources(ENGINE)
        for name in ('EngineTypes', 'EngineSheetRead', 'EngineRunner'):
            bare.add_module(text[name], name=name)
        bare.add_module('Attribute VB_Name = "EngineSettle"\nPublic EngineSettle_FaultYear As Long\n', name='EngineSettle')
        for said in (STOPPED + 'Calculation error at Inputs!B25', STOPPED + GENERAL):
            self.assertEqual(bare.run('EngineSheetRead.EngineSheetRead_ForPerson', said), said)
            self.assertEqual(bare.run('EngineRunner.DialogText', said), said)
        self.assertEqual(bare.run('EngineRunner.DialogText', STOPPED + 'S4'), told('S4'))

    def test_only_the_dialog_is_translated(self) -> None:
        runner = sources(ENGINE)['EngineRunner']
        self.assertEqual(re.findall(r'^(?!\s*\').*\bDialogText\(.*$', runner, re.M), [
            '    If Len(mMessage) > 0 Then MsgBox DialogText(mMessage), vbInformation, "PortfolioWorkbench"',
            'Private Function DialogText(ByVal message As String) As String'])
        self.assertEqual({name: text.count('EngineSheetRead_ForPerson(') for name, text in sources(ENGINE).items()
                          if 'EngineSheetRead_ForPerson(' in text}, {'EngineRunner': 1, 'EngineSheetRead': 1})
        self.assertIn('EngineRunner_LastOutcome = mOutcome & "|" & mMessage', runner)


class MedicareAge(TestCase):
    """P1."""

    def said(self, entries: dict[str, object]) -> str:
        """Return what the Python reader says of some entries of the example."""
        source = load_workbook(gate.authored(), read_only=True, keep_links=False)
        try:
            plan_inputs.read_plan_inputs(plan_inputs._Book(source, {PLAN: input_order.fixture_entries(entries)}))
        except ScenarioError as error:
            return str(error)
        finally:
            source.close()
        return ''

    def test_both_readers_take_0_to_126(self) -> None:
        # The build keeps long checks in helper cells: B125 reads L190.
        check = built().formulas['Inputs']['L190']
        self.assertIn('IF($L$190,', built().formulas['Inputs']['B125'].replace('IFERROR(', 'IF('))
        joint: dict[str, object] = {'D101': 1, 'D137': 'Joint'}
        for row in (104, 105):
            self.assertIn(f'B{row}=INT(B{row}),B{row}>=0,B{row}<=126', check)
            for age, says in ((126, ''), (127, f'Inputs!D{row}: integer outside the supported range.'),
                              (-1, f'Inputs!D{row}: integer outside the supported range.')):
                with self.subTest(row=row, age=age):
                    self.assertEqual(self.said({**joint, f'D{row}': age}), says)
                    # With a healthcare budget neither reader uses the row, so neither checks it.
                    self.assertEqual(self.said({'D101': 0, 'D137': 'Joint', f'D{row}': age}), '')
        # A Single plan has no spouse to start Medicare.
        self.assertEqual(self.said({'D101': 1, 'D137': 'Single', 'D105': 127}), '')


class InCalc(TestCase):
    """The dialog's text and the two lines of state in LibreOffice, on a built workbook."""

    def test_the_live_states_and_messages(self) -> None:
        if os.environ.get('ENGINE_PARITY_REQUIRE_CALC') != '1':
            raise SkipTest('The live dialog and states require ENGINE_PARITY_REQUIRE_CALC=1 and RISK_FRESH_WORKBOOK')
        import calc_binary
        import engine_parity as parity
        import engine_state_calc as calc
        from input_order import ENTRIES

        def entry(address: str, value: float) -> str:
            """Write a command that types into the visible cell of an entry."""
            # A command has no space in a sheet's name. The driver below puts it back.
            return calc.command(('set', 'Plan_Inputs', ENTRIES[address], value))

        script = ['shown', entry('D25', 300001.0), 'shown', entry('D104', 127.0), entry('D101', 1.0), 'shown', 'run 0 0', 'shown',
                  entry('D101', 0.0), entry('D104', 65.0), entry('D25', 1000000000001.0), 'run 0 0', 'shown',
                  entry('D25', 300001.0), 'run 0 0', 'shown', 'say S4', 'say S12f']
        driver = calc.DRIVER.read_text('ascii').replace('    Select Case words(0)', '''    If UBound(words) > 0 Then
        If words(1) = "Plan_Inputs" Then words(1) = "Plan Inputs"
    End If
    Select Case words(0)
        Case "shown"
            LogLine "state|" & mDocument.Sheets.getByName("Engine_State").getCellRangeByName("B3").getString() & "|" & _
                mDocument.Sheets.getByName("Summary").getCellRangeByName("B4").getString() & "|" & Said(CallEngine("EngineRunner", "EngineRunner_LastOutcome", none))
        Case "say"
            LogLine "say|" & Said("failed|Calculation stopped. " & words(1))
''', 1) + '''
Private Function Said(ByVal outcome As String) As String
    Dim one(0 To 0) As Variant
    one(0) = Mid(outcome, InStr(outcome, "|") + 1)
    Said = CallEngine("EngineRunner", "DialogText", one)
End Function
'''
        with TemporaryDirectory(prefix='shown-') as scratch:
            folder = Path(scratch).resolve()
            self.assertEqual(parity.create_profile(folder / 'profile').status, 'done')
            (folder / 'state.bas').write_text(driver, encoding='ascii')
            with patch.object(calc, 'DRIVER', folder / 'state.bas'):
                calc_binary.install(folder / 'profile')
            copyfile(os.environ['RISK_FRESH_WORKBOOK'], folder / 'book.xlsm')
            found = calc.run_commands(folder / 'profile', folder / 'book.xlsm', folder / 'run', script, limit=600)
        self.assertEqual(found.outcome.status, 'done', found.outcome)
        lines = [line for line in found.results if line.startswith(('state|', 'say|'))]
        print('\n' + '\n'.join(lines))
        invalid = f'state|{INVALID_BANNER}|{RESULT["invalid"]}|'
        self.assertEqual(lines[0].split('|')[1:3], ['', RESULT['current']])
        self.assertEqual(lines[1].split('|')[1:3], ['Results are out of date. Calculate.', RESULT['stale']])
        self.assertEqual(lines[2].rsplit('|', 1)[0] + '|', invalid)
        self.assertEqual(lines[3], f'{invalid}{STOPPED}{GENERAL} Plan Inputs says: Check healthcare inputs.')
        self.assertEqual(lines[4], f'{invalid}{STOPPED}InputAboveCap: Plan Inputs!{ENTRIES["D25"]} is above the cap.')
        self.assertEqual(lines[5].split('|')[1:3], ['', RESULT['current']])
        self.assertEqual(lines[6:], ['say|' + told('S4'), 'say|' + told('S12f')])


if __name__ == '__main__':
    main()
