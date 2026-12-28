"""The workbook without the sheets, tables and columns that nothing uses (v1.8.0, tab cleanup).

- C1. The six yearly sums of the older Medicare surcharge table left both engines. A plan prices the same without the table.
- C2. Summary is the second tab. Start Here stays the first tab and the one a person sees on opening.

    PYTHONPATH=tools:tests python -m unittest test_tab_cleanup
"""
from __future__ import annotations

import re
from dataclasses import replace
from types import MappingProxyType
from unittest import TestCase, main

from lxml import etree
from openpyxl import Workbook

import base_population
import cp4_gate as gate
import engine_fields
from fresh_risk_fixture import published_workbook
from risk_engine import fact_fields, facts, ledger_view, scenario
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.plan_inputs import PlanInputs
from vba_modules import ENGINE
from workbook_formulas import FormulaView, X

# The rows of Tax_Tables that were cleared: two amounts of the poverty guidelines with their notes, and the two halves of the 2026
# Medicare surcharge table that no plan year used.
CLEARED_ROWS = (*range(67, 70), *range(87, 96), *range(181, 188))


def priced(inputs: PlanInputs) -> dict[str, object]:
    """Price a plan and return every value its ledgers show."""
    model = NativeAnnualModel.from_facts(inputs, facts.plan_facts(inputs))
    return ledger_view.written_view(model, model.run(model.baseline_returns, audit=True).years).values


def row_of(address: str) -> int:
    """Return the row number of an address."""
    return int(re.sub('[A-Z$]', '', address))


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

    FIRST = ('Start Here', 'Summary', 'Plan Inputs', 'Inputs', 'Planning Metrics', 'Asset_Allocation')
    # The names each sheet had before the move. RiskPath names reach Funding_Path_Data and belong to Risk_Trials.
    SCOPED = {'Summary': ['_xlnm.Print_Area'], 'Annual Detail': ['_xlnm.Print_Area', '_xlnm.Print_Titles'],
              'Conversion Detail': [f'RMChartConversion{column}' for column in 'ALSU'],
              'Report_Data': ['RMChartPortfolioAge', 'RMChartPortfolioBalance', 'RMChartRiskBand', 'RMChartRiskFloor', 'RMChartRiskMedian'],
              'Risk_Trials': ['RiskPathResults', 'RiskPathTrials', 'RiskTrialIDs', 'RiskTrialResults']}

    def test_summary_is_the_second_tab_and_start_here_is_shown_first(self) -> None:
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


if __name__ == '__main__':
    main()
