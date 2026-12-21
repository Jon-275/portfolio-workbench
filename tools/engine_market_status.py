"""Keep the candidate market display contingent on a usable base and valid live assumptions."""
from __future__ import annotations

from collections.abc import Sequence

import engine_context
import engine_market_layout
import native_funding_paths as funding
import native_results


def _literal(row: int) -> str:
    """Match ReadMarketValues on the kind, formula flag and precision of each entered number."""
    entry = f'Risk_Settings!$B${row}'
    # Calc can expose spreadsheet errors to VBA as ordinary numbers.
    return (f'IF(ISERROR({entry}),"B{row}",'
            f'IFERROR(AND(ISNUMBER({entry}),NOT(_xlfn.ISFORMULA({entry})),'
            f'SIGN({entry}-TEXT({entry},"{engine_context.NUMBER_FORMAT}"))=0),FALSE()))')


def _complete() -> str:
    """Check the active trial and audit records independently from the user-editable inputs."""
    start, end = funding.FIRST_ROW, funding.LAST_ROW
    tests = ['Z5="current"', 'COUNTIF(Z41:Z43,TRUE)=3']
    for col in ('B', funding.SIGNATURE):
        area = f'{funding.DATA_SHEET}!${col}${start}:${col}${end}'
        tests.append(f'SUMPRODUCT(--EXACT({area},{native_results.CONTEXT}))=3')
    tests.append(f'COUNTIF({funding.DATA_SHEET}!$C${start}:$C${end},1)=3')
    return 'IFERROR(AND(' + ','.join(tests) + '),FALSE())'


def formulas(original: str, ranks: Sequence[str]) -> dict[str, str]:
    """Replace only the reviewed release decision. Z5 remains an independent trial check."""
    release: dict[str, str] = {}
    native_results._status(lambda addr, rule, style: release.update({addr: rule[1:]}))
    if original != release['Z1']:
        raise ValueError('Unexpected release market status at Risk_Data!Z1.')
    rows = engine_market_layout.SETTING_ROWS
    if len(set(rows)) != 26 or len(rows) != 26 or len(ranks) != 3:
        raise ValueError('Expected 26 settings and three audit rank checks.')
    output = {f'Z{index}': _literal(row) for index, row in enumerate(rows, 15)}
    output.update({f'Z{index}': rule for index, rule in enumerate(ranks, 41)})
    output['Z44'] = _complete()
    stresses = 'SUMPRODUCT(--(Risk_Settings!$B$15:$B$26>Risk_Settings!$B$14:$B$25))=12'
    output['Z1'] = (
        'IFERROR(IF(OR(Z6="running",Z6="cancelled",Z6="failed"),Z6,'
        'IF(OR(Engine_BaseStatus="invalid",Market_Paths!AL3<>"OK",'
        f'COUNTIF(Z15:Z40,TRUE)<>26,NOT({stresses})),"invalid",'
        'IF(Z6<>"complete","missing",'
        f'IF(OR(NOT(EXACT(Engine_BaseStatus,"current")),NOT(EXACT(Z8,{native_results.CONTEXT})),'
        'Z10<>Risk_Settings!B29,Z11<>Risk_Settings!B30),"stale",'
        'IF(Z44,"current","incomplete"))))),"invalid")')
    if any(not text or text.startswith('=') or len(text) > 800 for text in output.values()):
        raise ValueError('Missing or oversized market freshness formula.')
    return output
