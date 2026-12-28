"""The tabs of the workbook say what each sheet is for, and Appendix is the map to the detail behind the plan (cp6-u3).

- L1. Every sheet is in one group, and its tab has the colour of that group. The table below is typed by hand.
- L2. The tabs stand in the order typed below: the one of before, but for two that the tab cleanup of v1.8.0
  moved: Summary is second, and Appendix stands before the sheets it links to.
- L3. Every sheet a person can see has a link on Start Here, Appendix or Summary, and Appendix links to each of those
  that stands after it, once, in the order of the tabs. A link lands on a cell that holds something.
- L4. The two pages of text say what the product does: the names of buttons, rows and colours are the built ones.
- L5. What a person reads is not cut or out of scale: a row height is kept by Excel, a note and a link have room, and the title of
  an axis is as large as its labels (cp6-look-fixes).

The tests read the workbook this tree authors (``cp4_gate.authored``). They start no spreadsheet program.
"""
from __future__ import annotations

import re
from collections import Counter
from functools import cache
from typing import Any, NamedTuple
from unittest import TestCase, main

from lxml import etree
from openpyxl.utils import column_index_from_string, get_column_letter

import cp4_gate as gate
import engine_candidate
import start_here
from workbook_formulas import FormulaView, X

# Each group: its colour, and its sheets in the order of the tabs.
GROUPS: dict[str, tuple[str, tuple[str, ...]]] = {
    'start': ('126761', ('Start Here',)),
    'enter': ('135A9C', ('Plan Inputs', 'Inputs', 'Asset_Allocation', 'Income_Targeting', 'Risk_Settings')),
    'results': ('182C42', ('Summary', 'Planning Metrics', 'Annual Detail', 'Risk Results')),
    'law': ('7A5C1E', ('Tax_Tables',)),
    'map': ('718090', ('Appendix',)),
    'year by year': ('48617A', ('Cash_Flow', 'Projection', 'Roth_Access', 'Healthcare', 'Checks', 'Year_Policy', 'Funding_Detail')),
    'supporting data': ('B8C2CC', ('Conversion Detail', 'Report_Data', 'Risk_Data', 'Funding_Path_Data',
                                   'Risk_Trials', 'Engine_State', 'Path_Ledger')),
}
ORDER = ('Start Here', 'Summary', 'Plan Inputs', 'Inputs', 'Appendix', 'Planning Metrics', 'Asset_Allocation',
         'Income_Targeting',
         'Risk_Settings', 'Tax_Tables', 'Annual Detail', 'Risk Results', 'Cash_Flow', 'Projection', 'Roth_Access',
         'Healthcare', 'Checks', 'Conversion Detail', 'Report_Data', 'Risk_Data', 'Funding_Path_Data',
         'Risk_Trials', 'Year_Policy', 'Funding_Detail', 'Engine_State', 'Path_Ledger')
# Nobody has to look at these. test_tab_cleanup holds what a hidden sheet must be.
HIDDEN = ('Inputs', 'Report_Data', 'Risk_Data', 'Funding_Path_Data', 'Risk_Trials', 'Engine_State')
# Two tables of the engine take the height Excel gives a row.
NO_HEIGHTS = {'Year_Policy', 'Funding_Detail'}
CHART = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
DRAWING = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
# What a sheet's properties hold beside the tab colour: how it prints, and where its outline has its totals.
PROPERTIES = {
    'Inputs': {'outlinePr': {'summaryBelow': '0', 'showOutlineSymbols': '1'}},
    'Summary': {'pageSetUpPr': {'fitToPage': '0', 'autoPageBreaks': '0'}},
    'Annual Detail': {'pageSetUpPr': {'fitToPage': '1', 'autoPageBreaks': '0'}},
}
MAPS = ('Start Here', 'Appendix', 'Summary')
# The links this task adds to Appendix.
ADDED = {'Year_Policy': 'A4', 'Funding_Detail': 'A4', 'Path_Ledger': 'A1'}
# The colour words of Appendix!B6, in its order.
WORDS = {'Blue: your entries.': 'enter', 'Navy: results.': 'results', 'Brown: tax rules.': 'law',
         'Slate: year by year.': 'year by year', 'Gray: supporting data.': 'supporting data'}


class Built(NamedTuple):
    """What the tests read of the authored workbook."""

    states: dict[str, str]
    properties: dict[str, dict[str, dict[str, str]]]
    links: dict[str, dict[str, tuple[str, str]]]
    cells: dict[str, dict[str, Any]]
    calculation: dict[str, str]


@cache
def built() -> Built:
    """Read the tabs, sheet properties, links and cells once. Callers never change them."""
    with FormulaView(gate.authored()) as view:
        book = etree.fromstring(view.archive.read('xl/workbook.xml'))
        roots = {sheet: etree.fromstring(view.archive.read(part)) for sheet, part in view.parts.items()}
        links: dict[str, dict[str, tuple[str, str]]] = {}
        for sheet, root in roots.items():
            held = [(node.get('ref'), *node.get('location').rsplit('!', 1)) for node in root.iter(X + 'hyperlink')]
            links[sheet] = {ref: (target.strip("'"), address) for ref, target, address in held}
        return Built(
            {node.get('name'): node.get('state', 'visible') for node in book.find(X + 'sheets')},
            {sheet: {etree.QName(node).localname: dict(node.attrib) for node in root.iterfind(f'{X}sheetPr/*')}
             for sheet, root in roots.items()},
            links,
            {sheet: {address: cell.formula or cell.value for address, cell in view.sheet(sheet).items()
                     if cell.formula is not None or cell.value not in (None, '')} for sheet in view.sheetnames},
            dict(book.find(X + 'calcPr').attrib))


class Tabs(TestCase):
    """L1 and L2."""

    def test_every_sheet_is_in_one_group_and_has_its_colour(self) -> None:
        grouped = Counter(sheet for _, sheets in GROUPS.values() for sheet in sheets)
        self.assertEqual(grouped, Counter(ORDER))
        self.assertEqual(len({colour for colour, _ in GROUPS.values()}), len(GROUPS))
        found = {sheet: held.get('tabColor') for sheet, held in built().properties.items()}
        self.assertEqual(found, {sheet: {'rgb': 'FF' + colour} for colour, sheets in GROUPS.values() for sheet in sheets})

    def test_the_order_and_the_names_are_those_typed_here(self) -> None:
        self.assertEqual(list(built().states.items()), [(sheet, 'hidden' if sheet in HIDDEN else 'visible') for sheet in ORDER])

    def test_nothing_else_in_the_sheet_properties_moved(self) -> None:
        """``test_cp6_scope`` lets this part of every sheet change for the colour, so what else it holds is typed here."""
        others = {sheet: {name: held for name, held in own.items() if name != 'tabColor'} for sheet, own in built().properties.items()}
        self.assertEqual({sheet: own for sheet, own in others.items() if own}, PROPERTIES)


    def test_the_workbook_calculates_as_before(self) -> None:
        """The build record holds no calculation mode. A manual one would leave each banner and check as it was saved."""
        self.assertEqual(built().calculation, {'calcId': '191029', 'calcMode': 'auto', 'fullCalcOnLoad': '1', 'iterateDelta': '1E-4'})


class Map(TestCase):
    """L3."""

    def test_every_sheet_can_be_reached(self) -> None:
        links = built().links
        linked = {target for sheet in MAPS for target, _ in links[sheet].values()}
        self.assertEqual(set(ORDER) - linked - set(HIDDEN), {'Start Here'})
        after = [sheet for sheet in ORDER[ORDER.index('Appendix') + 1:] if sheet not in HIDDEN]
        rows = sorted(links['Appendix'].items(), key=lambda item: int(item[0][1:]))
        self.assertEqual([target for _, (target, _) in rows], [*after, 'Summary'])
        self.assertEqual({target: address for target, address in links['Appendix'].values() if target in ADDED}, ADDED)

    def test_no_link_is_dead(self) -> None:
        """A link of the three pages goes to a sheet a person can see and to a cell that holds something."""
        for sheet in MAPS:
            for ref, (target, address) in built().links[sheet].items():
                with self.subTest(sheet=sheet, link=ref):
                    self.assertEqual(built().states[target], 'visible')
                    self.assertIn(address, built().cells[target])
                    self.assertIn(ref, built().cells[sheet])


class Texts(TestCase):
    """L4."""

    def test_start_here_shows_each_text_of_its_list(self) -> None:
        """The list holds what a person reads. A text the build writes over would be a dead one."""
        self.assertEqual(built().cells['Start Here'], {address: text for address, (text, _) in start_here.CONTENT.items()})

    def test_start_here_names_what_the_workbook_has(self) -> None:
        page, entries, summary = (built().cells[sheet] for sheet in ('Start Here', 'Plan Inputs', 'Summary'))
        labels = [label for _, label, _, _ in engine_candidate.ACTIONS]
        for address, named in (('B11', ['Calculate plan']), ('B15', ['Calculate plan', 'Run market risk'])):
            self.assertEqual([label for label in labels if label in page[address]], named)
        self.assertIn('The buttons are on the right of Summary.', page['B15'])
        self.assertEqual(summary['M4'], 'These buttons require macros.')
        self.assertEqual(summary['M9'], 'Requires a current plan.')
        # The example: retirement at 60 in the first scenario, and no market results.
        row = next(address[1:] for address, text in entries.items() if text == 'Retirement age' and address[0] == 'A')
        self.assertEqual((entries['B4'], entries['D11'], entries[f'D{row}']), (1, 'Example plan', 60))
        # The first result is kept before the plan is calculated again.
        self.assertIn('Save a copy first. Open Summary and note the result for retirement at 60.', page['B8'])
        self.assertIn('change only Retirement age in Example plan to 65', page['B11'])
        self.assertIn('On Summary, choose Calculate plan, on the right.', page['B11'])
        self.assertIn('The number of paths is on Risk_Settings', page['B15'])
        settings = built().cells['Risk_Settings']
        self.assertEqual((settings['A29'], settings['B29']), ('Paired market paths', 1000))
        self.assertIn('The download has no market results.', page['B15'])
        # After the edit the banner says what the page says it does.
        self.assertIn('"Results are out of date. Calculate."', built().cells['Engine_State']['B3'])
        self.assertEqual(summary['B1'], 'Engine_Banner')

    def test_appendix_explains_each_colour(self) -> None:
        said = built().cells['Appendix']['B6']
        self.assertEqual(re.findall(r'[A-Z][a-z]+: [a-z ]+\.', said), list(WORDS))
        self.assertEqual(set(GROUPS) - set(WORDS.values()), {'start', 'map'})
        self.assertIn('explains the tab colors', built().cells['Start Here']['B19'])


class Looks(TestCase):
    """L5: three faults that only Excel showed."""

    def test_each_row_height_is_kept(self) -> None:
        """Excel sets the height of a row again unless the file marks it as fixed, and gives merged text one line."""
        with FormulaView(gate.authored()) as view:
            rows = {(sheet, int(row.get('r'))): (float(row.get('ht')), row.get('customHeight')) for sheet, part in view.parts.items()
                    if sheet not in HIDDEN for row in etree.fromstring(view.archive.read(part)).iter(X + 'row') if row.get('ht')}
            notes = {int(address[1:]): cell.value for address, cell in view.sheet('Tax_Tables').items()
                     if re.fullmatch('A[0-9]+', address) and isinstance(cell.value, str) and len(cell.value) > 145}
        self.assertEqual([place for place, (_, fixed) in rows.items() if fixed not in ('1', 'true')], [])
        self.assertEqual({sheet for sheet, _ in rows}, set(ORDER) - set(HIDDEN) - NO_HEIGHTS)
        # A line of a note across A:E holds at least 170 characters and takes 14 points.
        self.assertTrue({426, 468, 490, 514} <= set(notes))
        self.assertEqual([row for row, text in notes.items() if rows['Tax_Tables', row][0] < 14 * -(-len(text) // 170)], [])

    def test_the_links_of_risk_results_have_room(self) -> None:
        """A link runs on over the empty cells to its right, up to the next text."""
        with FormulaView(gate.authored()) as view:
            root = etree.fromstring(view.archive.read(view.parts['Risk Results']))
        widths = {int(column.get('min')): float(column.get('width')) for column in root.iter(X + 'col')}
        cells = built().cells['Risk Results']
        for link in built().links['Risk Results']:
            first, row = column_index_from_string(link[0]), link[1:]
            end = next(column for column in range(first + 1, 15) if cells.get(f'{get_column_letter(column)}{row}') not in (None, ''))
            with self.subTest(link=link, text=cells[link]):
                self.assertGreater(sum(widths[column] for column in range(first, end)), 1.2 * len(cells[link]))

    def test_the_title_of_the_age_axis_is_as_large_as_its_labels(self) -> None:
        with FormulaView(gate.authored()) as view:
            chart = etree.fromstring(view.archive.read('xl/charts/chart1.xml'))
        axis = chart.find(f'.//{CHART}catAx')
        title, labels = ([node.get('sz') for node in axis.find(CHART + part).iter(DRAWING + 'rPr', DRAWING + 'defRPr')] for part in ('title', 'txPr'))
        self.assertEqual((title, labels), (['900'], ['900']))


if __name__ == '__main__':
    main()
