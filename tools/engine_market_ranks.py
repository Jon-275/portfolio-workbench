"""Candidate-only fixed-path selectors. A saved balance cannot reconstruct a raw M14 tie."""

from __future__ import annotations

import re

from lxml import etree

from native_results import _rank_position
from workbook_formulas import X


def _check(row: int) -> str:
    """Require a literal whole ID, its fixed trial and the separately written audit."""
    code = f'$Z${row}'
    trial = f'INDEX(Risk_Trials!$A$8:$A$1007,{code})'
    audit = f'Funding_Path_Data!$A${row-4}'
    terms = [f'ISNUMBER({code})', f'NOT(_xlfn.ISFORMULA({code}))',
             f'SIGN({code}-INT({code}))=0', f'{code}>=1', f'{code}<=$Z$10',
             f'ISNUMBER({trial})', f'NOT(_xlfn.ISFORMULA({trial}))', f'SIGN({trial}-{code})=0',
             f'ISNUMBER({audit})', f'NOT(_xlfn.ISFORMULA({audit}))', f'SIGN({audit}-{code})=0']
    return f'IFERROR(AND({",".join(terms)}),FALSE())'


def rank_checks() -> tuple[str, str, str]:
    """The candidate's three independent validity tests, permitting repeated selections."""
    return _check(12), _check(13), _check(14)


def apply(root: etree._Element) -> None:
    """After replacing Z1, redirect the sixty Risk_Data selectors and reserve three locked cells."""
    from engine_candidate import _new_cell, _set_formula

    cells = {node.get('r'): node for node in root.iter(X + 'c')}
    if root.find(X + 'sheetProtection') is None or 'Z11' not in cells:
        raise ValueError('Expected protected Risk_Data metadata.')
    for row, percentile in enumerate((.1, .5, .9), 5):
        destination = f'Z{row+7}'
        if destination in cells:
            raise ValueError(f'Rank destination occupied at Risk_Data!{destination}.')
        _new_cell(root, destination).set('s', cells['Z11'].get('s', '0'))
        position = _rank_position(percentile)
        for col in 'GHIJKLMNOPQRSTUVWXYZ':
            address = f'A{col}{row}'
            original = cells[address].findtext(X + 'f') if address in cells else None
            if not original or original.count(position) != 2:
                raise ValueError(f'Expected two rank lookups at Risk_Data!{address}.')
            _set_formula(root, cells, address, original.replace(position, f'$Z${row+7}'))
    if any(re.search(r"Risk_Trials'?!\$?K[AB]\$?\d", f.text or '', re.I) for f in root.iter(X + 'f')):
        raise ValueError('A live candidate report still ranks saved balances.')
