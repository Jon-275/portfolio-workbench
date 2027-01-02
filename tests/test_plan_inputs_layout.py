"""Plan Inputs gives each number a unit, the age behind a birth year and the first year's savings limits, in rows of normal height (cp6-u1).

- P1. Every row with a number has a unit from one short list. A row with a text entry has none, and is named here.
- P2. The age beside a birth year is that of the scenario in use. It is empty, and never an error, where an entry it needs is blank
  or not valid.
- P3. The savings limits show only when the base result is current. The year in the text and the limits come from one row of
  ``Year_Policy``, its first, and no amount is typed in a formula.
- P4. The notes column holds each note in at most four lines, so no row is taller than 58 points. Nothing on the page is hidden.
- P5. Nothing in the build reads column H, so no figure can depend on what it says.

The formulas run here in the package's own interpreter. Excel and LibreOffice are not started.
"""
from __future__ import annotations

import re
from collections.abc import Mapping
from functools import cache
from typing import Any, NamedTuple
from unittest import TestCase, main

from lxml import etree

import cp4_gate as gate
import input_order
from vba_modules import ENGINE, sources
from workbook_formulas import FormulaView, X, references

PLAN, YEARS = input_order.SHEET, 'Year_Policy'
# The unit of each row of Plan Inputs that takes a number.
UNITS: dict[str, tuple[int, ...]] = {
    '$': (28, 29, 30, 31, 38, 39, 49, 52, 77, 78, 96, 97),
    "today's $": (20, 21, 23, 32, 33, 34, 35, 41, 42, 43, 44, 64, 68, 89, 90, *range(104, 114), 116, 117, 118, 119, 127),
    '$ per year': (70,),
    '%': (45, 46, 58, 59, 60, 61, 62, 65, 69, 73, 80, 81, 94, 95, 123, 124, 125, 129),
    'years': (128,),
    'age': (16, 17, 22, 24, 66, 67, 85, 86, 91, 92, 102, 103, 120, 122, 126),
    'year': (8, 12, 14, 48, 51, 71, 76, 82, 83, 84),
    'month': (13, 15),
    'months': (72,),
    '1 or 2': (19, 25, 26, 36, 37, 75, 79, 88),
    '0 or 1': (87, 93, 99, 114, 115),
    'code': (100, 101),
}
# State, filing profile, scenario name, the filing status of two returns and the two mixes: a person enters a text there.
TEXT_ROWS = (9, 10, 11, 47, 50, 56, 57)
SHARED_ROWS = (8, 60, 61)
LIMIT_CELLS = ('H32', 'H34')
AGE_CELLS = ('H12', 'H14')
SAVINGS = ('2027 limit for each person: $25,500, plus $8,500 from age 50 or $11,750 at ages 60 to 63. '
           'This plan makes no catch-up for a person whose 2026 wages from this employer were above $155,000.')
HSA = '2027 limit: $4,500 for self-only coverage or $9,000 for family, plus $1,000 from age 55. None from the year Medicare starts.'
# Example amounts of the first plan year by the heading of their column on Year_Policy. The formulas read them from there.
FIRST_YEAR = {'Year': 2027, 'Deferral limit': 25500, 'Catch-up limit': 8500, 'Catch-up 60-63 limit': 11750,
              'Roth catch-up wage threshold': 155000, 'HSA self-only limit': 4500, 'HSA family limit': 9000, 'HSA catch-up limit': 1000}
# What the cells of the two people say for the entries given: the opening year, the profile, the scenario and three birth years each.
AGES: tuple[tuple[dict[str, Any], str, str], ...] = (
    ({}, 'Age 35 in 2026', 'Age 33 in 2026'),
    ({'B4': 2}, 'Age 65 in 2026', 'Age 60 in 2026'),
    ({'B4': 3}, '', ''),
    ({'B4': 7}, '', ''),
    ({'B4': ''}, '', ''),
    ({'B4': 0, 'E12': '', 'E14': ''}, '', ''),    # 0 would take the row as a whole
    ({'B4': 1.5}, '', ''),
    ({'B4': 'x'}, '', ''),
    ({'B8': 2030}, 'Age 39 in 2030', 'Age 37 in 2030'),
    ({'D12': 2026, 'D14': 1901}, 'Age 0 in 2026', 'Age 125 in 2026'),
    ({'D12': 2027, 'D14': 1900}, '', ''),
    ({'D12': 1991.5, 'D14': 'x'}, '', ''),
    ({'D12': '', 'D14': 35}, '', ''),
    ({'B10': 'Single'}, 'Age 35 in 2026', ''),
    ({'B10': ''}, 'Age 35 in 2026', ''),
    ({'B8': ''}, '', ''),
    ({'B8': 'x'}, '', ''),
    ({'B8': 2026.5}, '', ''),
    ({'B8': 2025}, '', ''),
    ({'D12': '=1/0'}, '', 'Age 33 in 2026'),
    ({'B10': '=1/0'}, 'Age 35 in 2026', ''),
    ({'B8': '=1/0'}, '', ''),
    ({'B8': 9875, 'D12': 9800, 'D14': 9800}, '', ''),
)
ENTERED = {'B4': 1, 'B8': 2026, 'B10': 'Joint', 'D12': 1991, 'E12': 1961, 'F12': '', 'D14': 1993, 'E14': 1966, 'F14': ''}
# The rows with a note of three lines have 44 points and the one of four has 58. The others keep 31.
THREE_LINES = (13, 15, 19, 21, 23, 24, 25, 26, 33, 37, 39, *range(47, 53), 60)
FOUR_LINES = (22,)
WIDTHS = [39, 16, 13, 15, 15, 16, 60, 90, 3, 31]


# The sentences, on this page and others, that send a person to a sheet, a button or a guide. Each names what they can see.
SENT = {
    'Path_Ledger': {'A4': ('These results are stale. Refresh the plan and market results, then choose View path.',
                           'Choose View path after calculating market results.')},
    'Planning Metrics': {'A2': ('Check Plan Inputs',), 'C30': ('Uses the tax rate you enter on Plan Inputs.',)},
    'Income_Targeting': {'B7': ('Check Plan Inputs',)},
    'Annual Detail': {'B3': ('Review tax and filing on Plan Inputs.',)},
    'Tax_Tables': {'D76': ('Qualified dividends, including reinvested amounts, count for NIIT. Your own yield for a fund goes on Fund_List, column L.',),
                   'D25': ('The plan includes this deduction. It reads the amounts from the table further down this sheet.',)},
    PLAN: {**dict.fromkeys(('G100', 'G101'), ('0 None, 1 Marketplace, 2 Other, 3 COBRA. See the Input reference for 4.',)),
           **dict.fromkeys(('G106', 'G107'), ('Enter yearly basic Medicare premiums. See the Input reference.',)),
           **dict.fromkeys(('G114', 'G115'), ('Use 1 if eligible or 0 otherwise. See the Input reference.',))},
}

# "Inputs" alone is the hidden sheet: not after "Plan", and not a reference to one of its cells.
HIDDEN_SHEET = re.compile(r'(?<!Plan )(?<![\w!])Inputs\b(?!!)')
# The one text that means the entries themselves and sends nobody anywhere.
MEANS_ENTRIES = {'Planning Metrics!A50': 'Inputs that differ across scenarios'}
SEEN_ATTRIBUTES = ('error', 'errorTitle', 'prompt', 'promptTitle', 'tooltip', 'display', 'descr', 'title')


class Page(NamedTuple):
    """What the tests read of the authored workbook."""

    formulas: dict[str, str]
    values: dict[str, Any]
    root: Any
    styles: dict[str, str]
    columns: dict[str, str]
    readers: tuple[str, ...]


@cache
def page() -> Page:
    """Read the authored workbook once: Plan Inputs, the headings of Year_Policy and every place that reads column H."""
    with FormulaView(gate.authored()) as view:
        cells = view.sheet(PLAN)
        root = etree.fromstring(view.archive.read(view.parts[PLAN]))
        columns = {cell.value: address[:-1] for address, cell in view.sheet(YEARS).items()
                   if re.fullmatch('[A-Z]+4', address) and isinstance(cell.value, str)}
        readers = [f'{sheet}!{address}' for sheet in view.sheetnames for address, cell in view.sheet(sheet).items()
                   if cell.formula is not None and reads_status(cell.formula, sheet, view)]
        readers += [f'name {name}' for name, text in {**view.names, **view.local_names}.items() if reads_status(text, '', view)]
        for sheet, part in view.parts.items():    # the rules of a sheet: highlights and entry checks
            readers += [f'{sheet} rule {node.text}' for node in etree.fromstring(view.archive.read(part)).iter(
                *(X + name for name in ('formula', 'formula1', 'formula2'))) if node.text and reads_status(node.text, sheet, view)]
    return Page({address: cell.formula for address, cell in cells.items() if cell.formula is not None},
                {address: cell.value for address, cell in cells.items() if cell.formula is None}, root,
                {node.get('r'): node.get('s', '0') for node in root.iter(X + 'c')}, columns, tuple(readers))


def reads_status(formula: str, sheet: str, view: FormulaView | None = None) -> bool:
    """Say whether a formula on a sheet reads a cell of column H of Plan Inputs. Each defined name is looked at by itself."""
    return (sheet == PLAN or PLAN in formula) and any(area.sheet == PLAN and area.min_col <= 8 <= area.max_col
                                                      for area in references(formula, sheet, view))


@cache
def excel() -> Any:
    """Open an Excel instance in memory with the cells of the ages and the limits, and the first two years of Year_Policy."""
    from pyopenvba.apps.excel import ExcelApplication

    app = ExcelApplication()
    book = app.add_workbook()
    for sheet in (PLAN, YEARS):
        book.vba_get('Worksheets').vba_call('Add').vba_set('Name', sheet)
    held = page().formulas
    for address in (*AGE_CELLS, *LIMIT_CELLS):
        app.sheet(PLAN).set_value(address, '=' + held[address].replace('Engine_BaseStatus', '$A$1'))
    return app


def ages(changes: Mapping[str, Any]) -> tuple[Any, ...]:
    """Return what the two age cells show for some entries."""
    sheet = excel().sheet(PLAN)
    for address, value in {**ENTERED, **changes}.items():
        sheet.set_value(address, value)
    return tuple(sheet.value(cell) for cell in AGE_CELLS)


def limits(status: str, **changes: Any) -> tuple[Any, ...]:
    """Return what the two limit cells show in a state of the result, with an amount of the first plan year changed."""
    book = excel()
    for heading, value in {**FIRST_YEAR, **changes}.items():
        book.sheet(YEARS).set_value(f'{page().columns[heading]}5', value)
        book.sheet(YEARS).set_value(f'{page().columns[heading]}6', 1 if value == '' else value + 1)
    book.sheet(PLAN).set_value('A1', status)
    return tuple(book.sheet(PLAN).value(cell) for cell in LIMIT_CELLS)


class Units(TestCase):
    """P1."""

    def test_each_row_has_its_unit(self) -> None:
        self.assertEqual(sorted([*TEXT_ROWS, *(row for rows in UNITS.values() for row in rows)]), sorted(input_order.ROWS.values()))
        self.assertEqual({row: page().values.get(f'C{row}') or '' for row in input_order.ROWS.values()},
                         {**dict.fromkeys(TEXT_ROWS, ''), **{row: unit for unit, rows in UNITS.items() for row in rows}})

    def test_a_shared_entry_says_so(self) -> None:
        said = {row for row in input_order.ROWS.values() if str(page().values.get(f'G{row}')).endswith('. Shared by all scenarios.')}
        self.assertEqual(said, set(SHARED_ROWS))


class Status(TestCase):
    """P2, P3 and P5."""

    def test_the_age_is_that_of_the_scenario_in_use(self) -> None:
        for changes, *expected in AGES:
            with self.subTest(changes=changes):
                self.assertEqual(list(ages(changes)), expected)

    def test_the_limits_of_the_first_plan_year(self) -> None:
        self.assertEqual(limits('current'), (SAVINGS, HSA))
        # Two lines of the status column, which every entry row has room for, hold 200 characters.
        self.assertLessEqual(max(map(len, limits('current'))), 200)
        for status in ('stale', 'none', 'invalid', 'review', ''):
            with self.subTest(status=status):
                self.assertEqual(limits(status), ('', ''))
        for heading in FIRST_YEAR:
            with self.subTest(empty=heading):
                shown = limits('current', **{heading: ''})
                self.assertEqual([not text for text in shown], [not heading.startswith('HSA'), heading == 'Year' or heading.startswith('HSA')])

    def test_the_limits_read_one_row_and_the_status_first(self) -> None:
        for cell in LIMIT_CELLS:
            with self.subTest(cell=cell):
                formula = page().formulas[cell]
                self.assertTrue(formula.startswith('IF(Engine_BaseStatus="current",'))
                self.assertEqual(set(re.findall(rf'{YEARS}!\$?[A-Z]+\$?(\d+)', formula)), {'5'})
                self.assertNotRegex(re.sub(r'"[$]#,##0"', '', formula), r'\d{3}')

    def test_the_status_cells_have_the_look_of_a_notice(self) -> None:
        self.assertEqual({page().styles[cell] for cell in (*AGE_CELLS, *LIMIT_CELLS)}, {page().styles['H22']})

    def test_nothing_reads_the_status_column(self) -> None:
        self.assertTrue(reads_status("1+'Plan Inputs'!$H$12", 'Summary') and reads_status('SUM(G8:J9)', PLAN))
        self.assertEqual(page().readers, ())
        self.assertEqual([name for name, text in sources(ENGINE).items() if re.search(r"Plan Inputs'?!\$?H\$?\d", text)], [])


def seen_texts(view: FormulaView) -> dict[str, str]:
    """Return every text a person can meet on a sheet that is not hidden, by its place.

    These are cells, the texts in formulas, entry messages, links, headers and footers, and drawings.
    """
    texts: dict[str, str] = {}
    book = etree.fromstring(view.archive.read('xl/workbook.xml'))
    hidden = {node.get('name') for node in book.iter(X + 'sheet') if node.get('state', 'visible') != 'visible'}
    for sheet in (name for name in view.sheetnames if name not in hidden):
        for address, cell in view.sheet(sheet).items():
            said = re.findall('"((?:[^"]|"")*)"', cell.formula) if cell.formula is not None else [cell.value]
            texts[f'{sheet}!{address}'] = ' | '.join(text for text in said if isinstance(text, str))
        for number, node in enumerate(etree.fromstring(view.archive.read(view.parts[sheet])).iter(etree.Element)):
            said = [node.get(name, '') for name in SEEN_ATTRIBUTES]
            said += [node.text or ''] if node.tag in (X + 'oddHeader', X + 'oddFooter') else []
            texts[f'{sheet} part {number}'] = ' | '.join(filter(None, said))
    for part in view.archive.namelist():
        if part.endswith('.xml') and part.startswith(('xl/drawings/', 'xl/charts/', 'xl/comments')):
            for number, node in enumerate(etree.fromstring(view.archive.read(part)).iter(etree.Element)):
                said = [node.text or '', *(node.get(name, '') for name in SEEN_ATTRIBUTES)] if not node.tag.endswith('}f') else []
                texts[f'{part} {number}'] = ' | '.join(filter(None, said))
    return {place: text for place, text in texts.items() if text.strip()}


class Sentences(TestCase):
    """Where a text sends a person."""

    def test_no_visible_text_sends_to_the_hidden_sheet(self) -> None:
        with FormulaView(gate.authored()) as view:
            texts = seen_texts(view)
        self.assertEqual({place: text for place, text in texts.items() if HIDDEN_SHEET.search(text)}, MEANS_ENTRIES)
        # The reader meets each kind of text, and the pattern tells the two sheets apart.
        self.assertIn('Plan Inputs!G8', texts)
        self.assertTrue(any(place.startswith('xl/drawings/') for place in texts))
        self.assertTrue(any(place.startswith('Plan Inputs part ') for place in texts))
        for text, sent in (('Change it on Inputs.', True), ('Inputs row 44', True), ('Check Plan Inputs', False), ('Inputs!B4 fed by', False)):
            self.assertIs(bool(HIDDEN_SHEET.search(text)), sent, text)

    def test_no_visible_text_denies_a_rule_the_plan_has(self) -> None:
        """A note once said that the deduction from age 65 was left out and to add it by hand. The plan has it, so that would count it twice."""
        with FormulaView(gate.authored()) as view:
            texts = seen_texts(view)
        denied = re.compile(r'not modell?ed|excluded from the model|add manually|\bREADME\b', re.IGNORECASE)
        self.assertEqual({place: text for place, text in texts.items() if denied.search(text)}, {})
        self.assertIn('Tax_Tables!D25', texts)

    def test_each_names_what_a_person_can_see(self) -> None:
        with FormulaView(gate.authored()) as view:
            for sheet, own in SENT.items():
                for address, texts in own.items():
                    cell = view.sheet(sheet)[address]
                    said = re.findall('"([^"]*)"', cell.formula) if cell.formula is not None else [cell.value]
                    with self.subTest(sheet=sheet, address=address):
                        self.assertLessEqual(set(texts), set(said))
                        self.assertNotRegex(' '.join(map(str, said)), r'(?<!Plan )\bInputs\b|ViewPath|Model guide')


class Layout(TestCase):
    """P4."""

    def test_rows_are_of_normal_height(self) -> None:
        heights = {int(row.get('r')): float(row.get('ht')) for row in page().root.iter(X + 'row')}
        self.assertEqual({row: heights[row] for row in input_order.ROWS.values()},
                         {row: 58. if row in FOUR_LINES else 44. if row in THREE_LINES else 31. for row in input_order.ROWS.values()})
        self.assertLessEqual(max(heights.values()), 60)

    def test_only_the_notes_column_is_wider(self) -> None:
        self.assertEqual([float(column.get('width')) for column in page().root.iter(X + 'col')], WIDTHS)

    def test_no_row_or_column_is_hidden(self) -> None:
        root = page().root
        for node in (*root.iter(X + 'row'), *root.iter(X + 'col'), *root.iter(X + 'sheetFormatPr')):
            with self.subTest(node=dict(node.attrib)):
                self.assertFalse({'hidden', 'zeroHeight', 'collapsed', 'outlineLevel'} & set(node.attrib))
                self.assertNotIn(0, [float(node.get(size)) for size in ('ht', 'width') if node.get(size)])


if __name__ == '__main__':
    main()
