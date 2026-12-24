"""Exercise input layout on small in-memory worksheet trees, with no workbook or host."""
from collections import defaultdict
import re
from unittest import TestCase

from lxml import etree as ET
from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import get_column_letter, range_boundaries

import input_order
import ordered_input_layout
import report_layout
from report_layout import X


def _sheet(addresses: set[str], *, relay: bool = False) -> ET._Element:
    """Create input cells plus one unrelated conditional format."""
    root = ET.Element(X + 'worksheet')
    view = ET.SubElement(ET.SubElement(root, X + 'sheetViews'), X + 'sheetView')
    ET.SubElement(view, X + 'pane')
    ET.SubElement(view, X + 'selection')
    data = ET.SubElement(root, X + 'sheetData')
    for row in sorted({int(a[1:]) for a in addresses}):
        group = ET.SubElement(data, X + 'row', r=str(row))
        for address in sorted(a for a in addresses if int(a[1:]) == row):
            cell = ET.SubElement(group, X + 'c', r=address)
            if relay:
                ET.SubElement(cell, X + 'f').text = input_order.relay(address)[1:]
            elif address[0] in 'DEF' and address[1:] not in ('8', '10', '53'):
                ET.SubElement(cell, X + 'v').text = '1'
    other = ET.SubElement(root, X + 'conditionalFormatting', sqref='H3')
    rule = ET.SubElement(other, X + 'cfRule', type='expression', priority='1', dxfId='3')
    ET.SubElement(rule, X + 'formula').text = 'H3<0'
    ET.SubElement(root, X + 'dataValidations', count='0')
    return root


def _rules(root: ET._Element) -> list[tuple[int, str, str, str]]:
    """Read priority, target, formula and fill for every conditional format."""
    return sorted((int(rule.get('priority')), block.get('sqref'),
                   rule.findtext(X + 'formula'), rule.get('dxfId'))
                  for block in root.findall(X + 'conditionalFormatting') for rule in block)


class InputHighlights(TestCase):
    """Only the editable grid owns the two scenario formats."""

    def test_relay(self) -> None:
        """No empty target, inert blank check or unrelated change on formula relays."""
        model = _sheet(set(input_order.ENTRIES), relay=True)
        report_layout._style_inputs(model, defaultdict(lambda: '0'), ['0'], 7)
        self.assertEqual(_rules(model), [(1, 'H3', 'H3<0', '3')])

    def test_plain_editor(self) -> None:
        """Literal Inputs still gets both rules at its own coordinates."""
        entries = {f'{column}{row}' for column in 'DEF' for row in (8, 10, 53)}
        plain = _sheet(entries)
        report_layout._style_inputs(plain, defaultdict(lambda: '0'), ['0'], 7)
        warning, active, existing = _rules(plain)
        self.assertEqual(warning, (1, 'D8:F8 D10:F10 D53:F53', 'AND($B$4=COLUMN()-3,ISBLANK(D8))', '8'))
        self.assertEqual(set(active[1].split()), entries)
        self.assertEqual(existing, (3, 'H3', 'H3<0', '3'))

    def test_ordered_editor(self) -> None:
        """Only active scenario entries are highlighted, with missing ages taking precedence."""
        model = _sheet(set(input_order.ENTRIES) | {f'B{r}' for r in input_order.ROWS})
        editor = _sheet(set(input_order.ENTRIES.values()) |
                        {f'{col}{r}' for col in 'AB' for r in input_order.ROWS.values()})
        ordered_input_layout.apply(editor, model, defaultdict(lambda: '0'), ['0'], 7)
        warning, active, existing = _rules(editor)
        self.assertEqual(existing, (3, 'H3', 'H3<0', '3'))
        self.assertEqual(warning, (1, 'D12:F12 D16:F16 D17:F17',
                                   'AND($B$4=COLUMN()-3,ISBLANK(D12))', '8'))
        self.assertEqual((active[0], active[2], active[3]), (2, '$B$4=COLUMN()-3', '7'))
        targets = active[1].split()
        self.assertEqual(len(targets), 327)
        self.assertEqual(set(targets), {dest for src, dest in input_order.ENTRIES.items()
                                       if src[0] in 'DEF'})
        formula = Translator('=' + warning[2], origin='D12')
        for slot, selected in enumerate('DEF', 1):
            self.assertEqual(sum(a.startswith(selected) for a in targets), 109)
            for area in warning[1].split():
                left, row, right, _ = range_boundaries(area)
                for column in range(left, right + 1):
                    address = f'{get_column_letter(column)}{row}'
                    self.assertIn(address, targets)
                    translated = formula.translate_formula(address)
                    condition = re.fullmatch(
                        r'=AND\(\$B\$4=COLUMN\(\)-(\d+),ISBLANK\(([A-Z]\d+)\)\)', translated)
                    self.assertIsNotNone(condition)
                    # Evaluate the two emitted predicates with all other scenario fields blank.
                    fills = []
                    for value in (55, None, 0, None, 55):
                        blank = {address: value}.get(condition[2]) is None
                        if slot == column - int(condition[1]) and blank:
                            fills.append(warning[3])
                        elif slot == column - int(active[2].split('-')[-1]):
                            fills.append(active[3])
                        else:
                            fills.append(None)
                    expected = ['7', '8', '7', '8', '7'] if address[0] == selected else [None] * 5
                    self.assertEqual(fills, expected)
