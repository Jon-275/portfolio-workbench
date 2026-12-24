"""Guard two divided report fields only in the ordered engine candidate."""
from __future__ import annotations

from lxml import etree

import input_order
from workbook_formulas import X

SHEETS = ('Inputs', 'Plan Inputs', 'Planning Metrics')
# The visible rows of the two entries a report divides by, and of what says whether a retired year is shown.
_RATE_ROW, _REFERENCE_ROW = input_order.ROWS[41], input_order.ROWS[62]
_OPENING, _BIRTH, _RETIREMENT, _LAST = (input_order.ROWS[row] for row in (130, 8, 10, 53))
_RATE = f'Enter a positive safe withdrawal rate on Plan Inputs row {_RATE_ROW}.'
_REFERENCE = f'Enter a positive legacy Marketplace income reference on Plan Inputs row {_REFERENCE_ROW} for retirement.'
_TARGET = '(MAX(0,Inputs!$B$37-Inputs!$B$38)+Inputs!$B$42)/Inputs!$B$41'


def formula(sheet: str, address: str, original: str) -> str:
    """Keep preceding readiness diagnostics, the dated Medicare check and the original FI expression."""
    from engine_candidate import gate

    if (sheet, address) == ('Inputs', 'B71'):
        # The existing readiness chain has already checked both entries for type and sign.
        if (original.count(',B142)') == 1 and 'B41>=0' in original and 'B62>=0' in original
                and 'B41<=0' not in original):
            check = f'IF(B41<=0,"{_RATE}",IF(AND(B53>=MAX(B10,B8+1),B62<=0),"{_REFERENCE}",B142))'
            revised = original.replace(',B142)', ',' + check + ')')
            if len(revised) <= 8192:
                return revised
    elif (sheet, address) == ('Planning Metrics', 'B8') and original in (_TARGET, gate(_TARGET)):
        # Only the posted ledger certifies that even a very small positive divisor produced a finite target.
        return gate(f'IF(Inputs!$B$41>0,{_TARGET},"")')
    raise ValueError(f'Unexpected denominator formula at {sheet}!{address}.')


def _validation(root: etree._Element) -> None:
    """Keep validation local to each scenario, including edits while another one is selected."""
    for column in 'DEF':
        for row in (_RATE_ROW, _REFERENCE_ROW):
            address = f'{column}{row}'
            found = [node for node in root.iter(X + 'dataValidation') if node.get('sqref') == address]
            if len(found) != 1:
                raise ValueError(f'Expected one Plan Inputs validation at {address}.')
            item = found[0]
            if (item.get('type') != 'decimal' or item.get('operator') != 'greaterThanOrEqual'
                    or item.get('allowBlank') != '0' or item.get('showErrorMessage') != '1'
                    or item.findtext(X + 'formula1') != '0'):
                raise ValueError(f'Unexpected Plan Inputs validation at {address}.')
            if row == _RATE_ROW:
                item.set('operator', 'greaterThan')
                item.set('error', _RATE)
            else:
                item.set('type', 'custom')
                del item.attrib['operator']
                item.set('error', 'Use zero or a positive amount. A projected retirement year requires a positive amount.')
                item.find(X + 'formula1').text = (
                    f'AND(ISNUMBER({address}),{address}>=0,OR({address}>0,'
                    f'{column}{_LAST}<MAX({column}{_RETIREMENT},$B${_OPENING}-{column}{_BIRTH}+1)))')


def apply(root: etree._Element, sheet: str) -> None:
    """Amend only the two affected formulas and six entry checks before report banners."""
    if sheet not in SHEETS:
        return
    if sheet == 'Plan Inputs':
        _validation(root)
        return
    from engine_candidate import _set_formula

    address = 'B71' if sheet == 'Inputs' else 'B8'
    cells = {node.get('r'): node for node in root.iter(X + 'c')}
    original = cells[address].findtext(X + 'f') if address in cells else None
    if not original:
        raise ValueError(f'Missing denominator formula at {sheet}!{address}.')
    _set_formula(root, cells, address, formula(sheet, address, original))
