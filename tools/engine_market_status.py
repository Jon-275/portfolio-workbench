"""Keep the candidate market display contingent on a usable base and valid live assumptions."""
from __future__ import annotations

from collections.abc import Sequence

import engine_context
import engine_market_layout
from risk_engine.market_layout import funding_paths as funding, trial as market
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
        tests.append(f'SUMPRODUCT(--EXACT({area},{market.CONTEXT}))=3')
    tests.append(f'COUNTIF({funding.DATA_SHEET}!$C${start}:$C${end},1)=3')
    return 'IFERROR(AND(' + ','.join(tests) + '),FALSE())'


HELPERS = {'Engine_MarketEmpty': 'Risk_Data!$Z$45', 'Engine_PairIDsValid': 'Risk_Data!$Z$46',
           'Engine_StressIDsValid': 'Risk_Data!$Z$47'}


def _unrun(trial: str) -> dict[str, str]:
    """Separate completeness of the trial IDs from the absence of all market and view data."""
    areas = [f'Engine_Out_Market{key}' for key in engine_market_layout.OUTPUTS]
    areas.extend(('Engine_MarketContext', 'Engine_Out_Path_Ledger', 'Engine_ViewContext'))
    rules = {'Z45': 'COUNTA(' + ','.join(areas) + ')=0'}
    checks = native_results._batch_id_checks()
    for name, group in [('Engine_PairIDsValid', checks[:3]), ('Engine_StressIDsValid', checks[3:])]:
        section = ','.join(group)
        if not section or trial.count(section) != 1:
            raise ValueError('Unexpected trial ID checks.')
        cell = HELPERS[name].split('!')[1].replace('$', '')
        rules[cell] = f'IFERROR(AND({section}),FALSE())'
        trial = trial.replace(section, name + '=TRUE')
    rules['Z5'] = trial
    return rules


def formulas(original: str, ranks: Sequence[str], *, trial_status: str | None = None) -> dict[str, str]:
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
    absent = '"missing"'
    if trial_status is not None:
        if trial_status != release['Z5']:
            raise ValueError('Unexpected release trial status at Risk_Data!Z5.')
        output.update(_unrun(trial_status))
        absent = 'IF(Engine_MarketEmpty,"none","missing")'
    stresses = 'SUMPRODUCT(--(Risk_Settings!$B$15:$B$26>Risk_Settings!$B$14:$B$25))=12'
    output['Z1'] = (
        'IFERROR(IF(OR(Z6="running",Z6="cancelled",Z6="failed"),Z6,'
        f'IF(OR(Engine_BaseStatus="invalid",{engine_market_layout.READY}<>"OK",'
        f'COUNTIF(Z15:Z40,TRUE)<>26,NOT({stresses})),"invalid",'
        f'IF(Z6<>"complete",{absent},'
        f'IF(OR(NOT(EXACT(Engine_BaseStatus,"current")),NOT(EXACT(Z8,{market.CONTEXT})),'
        'Z10<>Risk_Settings!B29,Z11<>Risk_Settings!B30),"stale",'
        'IF(Z44,"current","incomplete"))))),"invalid")')
    if any(not text or text.startswith('=') or len(text) > 800 for text in output.values()):
        raise ValueError('Missing or oversized market freshness formula.')
    return output
