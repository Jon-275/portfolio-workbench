"""The workbook without the sheets, tables and columns that nothing uses (v1.8.0, tab cleanup).

- C1. The six yearly sums of the older Medicare surcharge table left both engines. A plan prices the same without the table.
- C2. Summary is the second tab, and Appendix follows the entries. It has a row for each sheet a person can see after it. Start Here stays the first tab and the one a person sees on opening.
- C3. The cells of ``REMOVED`` are gone, each one named and counted, and no other cell of the build at the close of L06 is.
  The empty rows of Tax_Tables are hidden.
- C4. The lists of entries on Engine_State keep every other entry in its order.
- C5. Risk Results gives the code of each of its three paths, and nothing while the batch is not current.
- C6. Six of the 27 sheets are hidden. Each can be shown and read and is protected. No link leads to one, no text a person can see
  names one, and no message of the engine does.

    PYTHONPATH=tools:tests python -m unittest test_tab_cleanup
"""
from __future__ import annotations

import re
from collections import Counter
from collections.abc import Mapping
from dataclasses import replace
from functools import cache
from types import MappingProxyType
from typing import Any
from unittest import TestCase, main
from unittest.mock import patch

from lxml import etree
from openpyxl import Workbook

import base_population
import cp4_gate as gate
import engine_fields
import fund_overlay
import policy_moves as chain
import risk_presentation
import tab_cleanup as cleanup
import test_cp6_scope as scope
from fresh_risk_fixture import published_workbook
from risk_engine import fact_fields, facts, ledger_view, plan_inputs, scenario
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.plan_inputs import PlanInputs
from tab_cleanup import CLEARED_ROWS, REMOVED
from test_plan_inputs_layout import seen_texts
from test_sheet_layers import built
from vba_modules import ENGINE
from workbook_formulas import FormulaView, X

# What other tasks took from its place since L06 closed: three links that moved one column to the left, one note, and the unit "code" of
# the two mixes, which a person now chooses by name.
EARLIER = {'Plan Inputs': ('C11', 'C56:C57'), 'Risk Results': ('K2:K4',)}
HOME = 'Engine_State'
# A hidden sheet by its name. Inputs is not here: the word also means the entries, and the engine turns Inputs! into Plan Inputs!.
NAMED = re.compile(rf"(?<![\w])({'|'.join(sheet for sheet in cleanup.HIDDEN if sheet != 'Inputs')})(?![\w])")
# A row of a list of entries that is about the mix. The funds of the plan took the place of the asset classes there after the cleanup.
OF_THE_MIX = re.compile(r'Asset_Allocation|Fund_List|Engine_State![B-F](2[3-9]|3[0-9]|40)\b|^"(Asset|Mix|Early loss) ')
# The start of a formula the engine compares with. No message holds it.
COMPARED = ('=Engine_State!', "='Engine_State'!")


def priced(inputs: PlanInputs) -> dict[str, object]:
    """Price a plan and return every value its ledgers show."""
    model = NativeAnnualModel.from_facts(inputs, facts.plan_facts(inputs))
    return ledger_view.written_view(model, model.run(model.baseline_returns, audit=True).years).values


def row_of(address: str) -> int:
    """Return the row number of an address."""
    return int(re.sub('[A-Z$]', '', address))


def cells(ranges: tuple[str, ...]) -> set[str]:
    """Return every address of a list of addresses and ranges."""
    return set(gate.addresses(ranges))


@cache
def contents() -> tuple[Mapping[str, set[str]], Mapping[str, set[str]]]:
    """Return the addresses that hold a formula or a value on each sheet: at the close of L06, and now."""
    held, found = chain.chain(), {part: chain.now(part) for part in ('formulas', 'literals')}
    return tuple({sheet: {address for part in ('formulas', 'literals') for address, steps in build[part].get(sheet, {}).items() if steps}
                  for sheet in {*build['formulas'], *build['literals']}} for build in (held, found))


@cache
def sheet_root(sheet: str) -> etree._Element:
    """Return the worksheet part of a sheet of the authored workbook."""
    with FormulaView(gate.authored()) as view:
        return etree.fromstring(view.archive.read(view.parts[sheet]))


class Removed(TestCase):
    """C3."""

    maxDiff = None

    def test_exactly_the_named_cells_are_gone(self) -> None:
        before, now = contents()
        gone = {sheet: before[sheet] - now.get(sheet, set()) for sheet in before}
        named = {sheet: ranges for sheet, (ranges, _) in REMOVED.items()}
        self.assertEqual({sheet: sorted(held) for sheet, held in gone.items() if held and sheet in now and sheet not in (*scope.TEXT_SHEETS, *scope.FUND_SHEETS, HOME)},
                         {sheet: sorted(cells((*named.get(sheet, ()), *EARLIER.get(sheet, ())))) for sheet in {**named, **EARLIER}})
        self.assertEqual({sheet: len(cells(ranges)) for sheet, (ranges, _) in REMOVED.items()}, {sheet: count for sheet, (_, count) in REMOVED.items()})

    def test_no_part_names_a_removed_sheet(self) -> None:
        held = chain.chain()
        self.assertEqual({sheet: (len(held['formulas'][sheet]), len(held['literals'][sheet])) for sheet in cleanup.REMOVED_SHEETS}, cleanup.REMOVED_SHEETS)
        with FormulaView(gate.authored()) as view:
            self.assertEqual(set(cleanup.REMOVED_SHEETS) & set(view.sheetnames), set())
            named = [(part, sheet) for part in view.archive.namelist() for sheet in cleanup.REMOVED_SHEETS
                     if re.search(rf'(?<![A-Za-z_]){sheet}(?![A-Za-z_])', view.archive.read(part).decode('utf-8', 'replace'))]
            broken = [part for part in view.archive.namelist() if b'#REF!' in view.archive.read(part)]
        self.assertEqual((named, broken), ([], []))
        self.assertEqual([(module.name, sheet) for module in ENGINE for sheet in cleanup.REMOVED_SHEETS
                          if sheet in module.path.read_text('ascii')], [])

    def test_the_cleared_rows_of_the_tax_tables_are_empty_and_hidden(self) -> None:
        root = sheet_root('Tax_Tables')
        rows = {int(row.get('r')): row for row in root.find(X + 'sheetData')}
        self.assertEqual([number for number, row in rows.items() if row.get('hidden') == '1'], list(CLEARED_ROWS))
        self.assertEqual({number: len(rows[number]) for number in CLEARED_ROWS}, dict.fromkeys(CLEARED_ROWS, 0))
        over = [node.get('ref') for tag in ('mergeCell', 'hyperlink') for node in root.iter(X + tag)
                if cells((node.get('ref'),)) & cells(tuple(f'A{row}:J{row}' for row in CLEARED_ROWS))]
        self.assertEqual(over, [])
        # The titles of the two tables beside them stay.
        self.assertEqual({row: rows[row].get('hidden') for row in (66, 70, 73, 86, 96, 180, 189)}, dict.fromkeys((66, 70, 73, 86, 96, 180, 189)))


class PathCodes(TestCase):
    """C5."""

    def test_risk_results_shows_the_code_of_each_of_the_three_paths(self) -> None:
        """Row 31 gives what a person types in Path_Ledger!B3, while the plan and the batch are current. The column heads did not move."""
        with FormulaView(gate.authored()) as view:
            page = view.sheet('Risk Results')
            heads = view.sheet('Risk_Data')
        self.assertEqual((page['B31'].value, page['B31'].formula), ('Path code', None))
        self.assertEqual({address: page[address].formula for address in ('F31', 'H31', 'J31')}, {
            address: f'IF(Engine_BaseStatus="current",IF(Risk_Data!$Z$1="current",Risk_Data!AX{row},""),"")'
            for address, row in (('F31', 5), ('H31', 6), ('J31', 7))})
        self.assertEqual([page[address].value for address in ('F12', 'H12', 'J12')], [label for label, _ in risk_presentation.CASES])
        self.assertEqual((heads['AX4'].value, heads['AG4'].value), ('Trial', 'Ending balance, real'))
        merged = {node.get('ref') for node in sheet_root('Risk Results').iter(X + 'mergeCell')}
        self.assertLessEqual({'B31:E31', 'F31:G31', 'H31:I31', 'J31:K31'}, merged)


class Hidden(TestCase):
    """C6."""

    def test_six_sheets_are_hidden_and_twenty_are_not(self) -> None:
        states = built().states
        self.assertEqual((len(states), Counter(states.values())), (27, {'visible': 21, 'hidden': 6}))
        self.assertEqual([sheet for sheet, state in states.items() if state == 'hidden'], list(cleanup.HIDDEN))
        for sheet in cleanup.HIDDEN:
            with self.subTest(sheet=sheet):
                self.assertTrue(built().cells[sheet])
                self.assertEqual(sheet_root(sheet).find(X + 'sheetProtection').get('sheet'), '1')

    def test_no_link_leads_to_a_hidden_sheet(self) -> None:
        links = [(sheet, ref, target) for sheet, own in built().links.items() for ref, (target, _) in own.items()]
        self.assertGreater(len(links), 40)
        self.assertEqual([link for link in links if link[2] in cleanup.HIDDEN], [])

    def test_no_text_a_person_can_see_names_a_hidden_sheet(self) -> None:
        """``test_plan_inputs_layout`` looks for Inputs, a word that also means the entries."""
        with FormulaView(gate.authored()) as view:
            texts = seen_texts(view)
        self.assertEqual({place: text for place, text in texts.items() if NAMED.search(text)}, {})
        for text, named in (('See Risk_Data.', True), ('Risk_Trials row 8', True), ('Engine_Out_Risk_Data', False), ('Risk_Settings', False)):
            self.assertIs(bool(NAMED.search(text)), named, text)

    def test_no_message_names_a_hidden_sheet(self) -> None:
        """The code opens a sheet by its name. In any longer text, and in what a refusal says, the name would reach a person.

        Two texts put a name together and are left as they are, because each means a damaged file: a sheet whose calculation
        was switched off by code (``RefreshSheet``) and an input area with another address (``ReadBaseArea``).
        """
        said, opened = [], Counter[str]()
        for module in ENGINE:
            for number, line in enumerate(module.path.read_text('ascii').splitlines(), 1):
                message = re.search(r'\b(Refuse|Err\.Raise|MarketAmount)\b', line)
                for found in re.finditer('"([^"]*)"', line.split(" '", 1)[0]):
                    text = found[1]
                    if text in cleanup.HIDDEN and (message is None or found.start() < message.start()):
                        opened[text] += 1
                    elif NAMED.search(text) and text not in COMPARED:
                        said.append(f'{module.name} {number}: {line.strip()}')
        self.assertEqual(said, [])
        self.assertEqual(set(opened), set(cleanup.HIDDEN))


class Lists(TestCase):
    """C4."""

    def column(self, build: Mapping[str, Mapping[str, Mapping[str, Any]]], name: str, first: int) -> dict[int, str]:
        """Return the cells of one column of Engine_State by row, with a cell's own row written as ``#``."""
        found = {}
        for part in ('formulas', 'literals'):
            for address, steps in build[part][HOME].items():
                place = re.fullmatch(f'{name}([0-9]+)', address)
                if place and int(place[1]) >= first and steps:
                    found[int(place[1])] = re.sub(rf'(?<![0-9]){place[1]}(?![0-9])', '#', steps['']) if name in ('BC', 'M', 'N') else steps['']
        return dict(sorted(found.items()))

    def beside_the_mix(self, build: Mapping[str, Mapping[str, Mapping[str, Any]]], name: str, first: int, count: int) -> dict[int, str]:
        """Leave out the rows of a list that are about the mix, which are one run of ``count`` rows. ``BA`` says what a row of ``BB`` is."""
        listed = self.column(build, name, first)
        rows = [row for row, text in (self.column(build, 'BA', first) if name == 'BB' else listed).items() if OF_THE_MIX.search(text)]
        self.assertEqual(rows[-1] + 1 - rows[0], count)
        return {row: text for row, text in listed.items() if not rows[0] <= row <= rows[-1]}

    def test_each_list_lost_the_cleared_cells_and_nothing_else(self) -> None:
        """A cleared number leaves the list of entries, the list of input errors and the market list. The order of the rest stays."""
        held, found = chain.chain(), {part: chain.now(part) for part in ('formulas', 'literals')}
        numbers = cells(('B67:B69', 'A89:D94', 'A182:B187'))
        # The rows about the mix, then and now: 105 figures of the classes, or their 90 cells of the block, or 85 figures and choices in the
        # market list. Now 385 entries and 10 watched texts, and in the market list 55 figures of the plan beside them.
        for name, first, gone, mix in (('K', 2, numbers, (105, 395)), ('L', 2, numbers, (105, 395)), ('M', 2, numbers, (90, 395)),
                                       ('BA', 5, numbers | set(cleanup.CLEARED_SUMS), (85, 450)), ('BB', 5, numbers | set(cleanup.CLEARED_SUMS), (85, 450))):
            with self.subTest(column=name):
                before, now = (self.beside_the_mix(build, name, first, count) for build, count in zip((held, found), mix, strict=True))
                left = [text for text in before.values()
                        if not (named := re.search(r'Tax_Tables!([$A-Z0-9]+)|Tax data ([A-E][0-9]+)', text))
                        or (named[1] or named[2]).replace('$', '') not in gone]
                held_rows = list(now.values())
                # The market list then took the 11 entry rows and 98 law figures of v1.8.0, in one run of rows.
                if name in ('BA', 'BB'):
                    start = next(i for i, text in enumerate(held_rows) if ('"Selected input 143"' if name == 'BA' else 'D143:F143') in text)
                    del held_rows[start:start + 109]
                self.assertEqual(held_rows, left)
                self.assertEqual(len(before) - len(held_rows), len(gone))
        self.assertEqual((len(numbers), len(cleanup.CLEARED_SUMS)), (39, 6))
        # Each value is written by one formula, and each joined text takes the whole list in its order.
        self.assertEqual(set(self.column(found, 'BC', 5).values()), set(self.column(held, 'BC', 5).values()))
        # A cell of the Mix block had a list of its own feeds, and the block is gone.
        self.assertLessEqual(set(self.column(found, 'N', 2).values()), set(self.column(held, 'N', 2).values()))
        self.assertEqual(len(self.column(held, 'N', 2)) - len(self.column(found, 'N', 2)), 40)
        joined = [found['formulas'][HOME][f'{name}13'][''] for name in 'BCDEFGHI']
        self.assertEqual(re.findall(r'(?<![A-Z$])L[0-9]+', '&'.join(joined)), [f'L{row}' for row in self.column(found, 'L', 2)])
        groups = self.column(found, 'BD', 5)
        self.assertEqual(re.findall('BC[0-9]+', '&'.join(groups.values())), [f'BC{row}' for row in self.column(found, 'BA', 5)])
        self.assertEqual(re.findall('BD[0-9]+', found['formulas'][HOME]['BB3']['']), [f'BD{row}' for row in groups])

    def test_a_reading_with_the_cleared_cells_put_back_is_the_recorded_one(self) -> None:
        """The digest of the inputs moved for the cleared numbers alone: with them in their places it is the one of the final record."""
        import test_audit_closure as closure

        digest = plan_inputs.reader._digest

        def of_classes(*parts: Any, **named: Any) -> str:
            """The digest of the example's asset classes, which had no early-loss marks. A build holds them as funds."""
            self.assertEqual(named.pop('early_loss'), tuple(flag == 'Y' for flag in fund_overlay.SHOCKED))
            self.assertEqual(named.pop('state_exempt'), (False,) * len(fund_overlay.TICKERS))
            return digest(*parts, **named)

        for name, recorded in closure.final()['readings'].items():
            numbers = {field.removeprefix('inputs.law.'): float.fromhex(value) if isinstance(value := steps[''], str) else value for field, steps in recorded.items()
                       if field.startswith('inputs.law.') and field.removeprefix('inputs.law.') in cells(REMOVED['Tax_Tables'][0])}
            self.assertEqual(len(numbers), 39)
            read = plan_inputs._law
            with patch.object(plan_inputs, '_law', lambda book: {**read(book), **numbers}), patch.object(plan_inputs.reader, '_digest', of_classes):
                self.assertEqual(gate.read_example(gate.authored(), name).inputs.digest, recorded['inputs.digest.text'][''], name)


class LawCells(TestCase):
    """C1."""

    def test_both_engines_compute_the_38_rate_steps_and_nothing_else(self) -> None:
        """The computed law cells are the steps of the six bracket tables."""
        steps = [f'D{row}' for start, length in facts.BRACKET_TABLES for row in range(start, start + length)]
        self.assertEqual(len(steps), 38)
        inputs = base_population.recorded_inputs('texas-example')
        self.assertEqual(sorted(facts.law_cells(inputs).keys() - inputs.law.keys()), sorted(steps))
        self.assertEqual([field.name for field in engine_fields.load().group('law').fields], steps)
        self.assertEqual(list(fact_fields.VALUES['law']), steps)
        sources = {module.name: module.path.read_text('ascii') for module in ENGINE}
        self.assertIn('Public Const LAW_TOTAL As Long = 38', sources['EngineFactFields'])
        law = sources['EnginePolicy'].split('Public Sub EnginePolicy_LawCells()', 1)[1].split('End Sub', 1)[0]
        self.assertEqual(re.findall(r'^    RateSteps (\d+), (\d+), place$', law, re.M),
                         [(str(start), str(length)) for start, length in facts.BRACKET_TABLES])
        self.assertNotIn('COLUMN_C', law)

    def test_a_plan_prices_the_same_without_the_cleared_rows(self) -> None:
        """Each of the 13 recorded plans gives the same ledger, to the last bit, when no cell of the cleared rows is there."""
        for name in base_population.cases():
            with self.subTest(plan=name):
                full: PlanInputs = base_population.recorded_inputs(name)
                older = {**full.law, **{f'{column}{row}': 1.0 for column in 'ABCD' for row in range(89, 95)}}
                bare = {cell: value for cell, value in full.law.items() if row_of(cell) not in CLEARED_ROWS}
                self.assertGreaterEqual(len(older) - len(bare), 24)
                held, found = (priced(replace(full, law=MappingProxyType(law))) for law in (older, bare))
                self.assertEqual(found, held)

    def test_the_older_reader_takes_a_workbook_with_or_without_the_table(self) -> None:
        """A workbook that has the table must have all of it. One without its title needs none of its cells."""
        books = (Workbook(), Workbook())
        with FormulaView(published_workbook()) as view:
            for book in books:
                sheet = book.create_sheet('Tax_Tables')
                for address, cell in view.sheet('Tax_Tables').items():
                    sheet[address] = f'={cell.formula}' if book is books[0] and cell.is_formula else cell.value
        whole, literals = scenario._tax_tables(*books)
        for book in books:
            book['Tax_Tables']['C93'] = None
        with self.assertRaisesRegex(scenario.ScenarioError, 'Tax_Tables!C93'):
            scenario._tax_tables(*books)
        for book in books:
            for row in CLEARED_ROWS:
                for column in 'ABCDE':
                    book['Tax_Tables'][f'{column}{row}'] = None
        left, numbers = scenario._tax_tables(*books)
        self.assertEqual((left, numbers), tuple({cell: value for cell, value in held.items() if row_of(cell) not in CLEARED_ROWS}
                                                for held in (whole, literals)))
        # 8 cells in rows 67 to 69, 37 in the joint table and 13 in the single one, counted by hand.
        self.assertEqual(len(whole) - len(left), 8 + 37 + 13)


class Order(TestCase):
    """C2."""

    FIRST = ('Start Here', 'Summary', 'Plan Inputs', 'Inputs', 'Appendix', 'Planning Metrics', 'Asset_Allocation')
    # The names each sheet had before the move. RiskPath names reach Funding_Path_Data and belong to Risk_Trials.
    SCOPED = {'Summary': ['_xlnm.Print_Area'], 'Annual Detail': ['_xlnm.Print_Area', '_xlnm.Print_Titles'],
              'Conversion Detail': [f'RMChartConversion{column}' for column in 'ALSU'],
              'Report_Data': ['RMChartPortfolioAge', 'RMChartPortfolioBalance', 'RMChartRiskBand', 'RMChartRiskFloor', 'RMChartRiskMedian'],
              'Risk_Trials': ['RiskPathResults', 'RiskPathTrials', 'RiskTrialIDs', 'RiskTrialResults']}

    def test_summary_and_appendix_stand_first_and_start_here_is_shown(self) -> None:
        with FormulaView(gate.authored()) as view:
            book = etree.fromstring(view.archive.read('xl/workbook.xml'))
            selected = [sheet for sheet, part in view.parts.items()
                        if etree.fromstring(view.archive.read(part)).find(f'{X}sheetViews/{X}sheetView').get('tabSelected') == '1']
        tabs = [node.get('name') for node in book.find(X + 'sheets')]
        self.assertEqual(tuple(tabs[:len(self.FIRST)]), self.FIRST)
        self.assertEqual([(node.get('activeTab', '0'), node.get('firstSheet', '0')) for node in book.find(X + 'bookViews')], [('0', '0')])
        self.assertEqual(selected, ['Start Here'])
        # A name of one sheet is held by the sheet's place, so a move that forgets one gives it to another sheet.
        scoped = {(tabs[int(node.get('localSheetId'))], node.get('name')): node.text
                  for node in book.find(X + 'definedNames') if node.get('localSheetId') is not None}
        self.assertEqual({sheet: sorted(name for home, name in scoped if home == sheet) for sheet, _ in scoped}, self.SCOPED)

    def test_appendix_has_one_row_for_each_sheet_that_follows(self) -> None:
        """A sheet a person can see after Appendix and that has no row fails here, and so does a row for any other sheet."""
        tabs = list(built().states.items())
        follows = [sheet for sheet, state in tabs[list(built().states).index('Appendix') + 1:] if state == 'visible']
        rows = sorted((int(ref[1:]), target) for ref, (target, _) in built().links['Appendix'].items())
        self.assertEqual([target for _, target in rows], [*follows, 'Summary'])
        self.assertEqual(len(follows), 17)
        page = built().cells['Appendix']
        self.assertEqual([row for row, _ in rows[:-1] if not (page.get(f'B{row}') and page.get(f'E{row}'))], [])


if __name__ == '__main__':
    main()
