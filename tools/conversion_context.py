"""Additional candidate-only identifiers for Income_Targeting, independent of the base and market inputs."""

from __future__ import annotations

from dataclasses import replace

import engine_context as base

INPUTS = ('B5', 'B21', 'B36')
NAMES = {
    'Engine_ConversionStatus': 'Engine_State!$B$101',
    'Engine_ConversionBanner': 'Engine_State!$B$102',
    'Engine_ConversionLiveContext': 'Engine_State!$B$104:$H$104',
    'Engine_ConversionContext': 'Engine_State!$B$105:$H$105',
    'Engine_Out_Conversion_Detail': "'Conversion Detail'!$A$5:$V$59",
}


def status_formula() -> str:
    """Errors dominate absence and staleness. A reviewed plan cannot have a current comparison."""
    live, stored = 'Engine_ConversionLiveContext', 'Engine_ConversionContext'
    return (f'IFERROR(IF(OR(Engine_BaseStatus="invalid",SUMPRODUCT(--ISERROR({live}))>0,'
            f'LEN($H$104)>{base.MAX_CHUNK_TEXT}),"invalid",'
            f'IF(SUMPRODUCT(--(LEN({stored})>0))=0,"none",'
            f'IF(OR(Engine_BaseStatus<>"current",SUMPRODUCT(--EXACT({live},{stored}))<>7),'
            f'"stale","current"))),"invalid")')


def banner_formula() -> str:
    """Explain the first bad entry on the comparison itself, preserving any earlier base warning."""
    warning = '"Check the comparison inputs."'
    for col, address in reversed(tuple(zip('BCD', INPUTS, strict=True))):
        warning = f'IF(ISERROR(${col}$103),"Check Income_Targeting!{address}.",{warning})'
    return (f'IFERROR(IF(Engine_BaseStatus<>"current",Engine_Banner,'
            f'IF(Engine_ConversionStatus="invalid",{warning},'
            'IF(Engine_ConversionStatus="none","Calculate the plan.",'
            'IF(Engine_ConversionStatus="current","","Comparison out of date. Calculate.")))),'
            '"Check the comparison inputs.")')


def extend(layout: base.StateLayout) -> base.StateLayout:
    """Append the comparison to a six-chunk base without changing any base cells, names or counts."""
    if (layout.chunks != 6 or layout.names.get('Engine_LiveContext') != 'Engine_State!$B$13:$G$13'
            or layout.names.get('Engine_BaseContext') != 'Engine_State!$B$14:$G$14'):
        raise ValueError('Expected the six base chunks on rows 13 and 14.')
    if set(map(str.casefold, NAMES)) & set(map(str.casefold, layout.names)):
        raise ValueError('An existing name overlaps the conversion comparison.')
    if any(f'{col}{row}' in layout.cells for row in range(101, 106) for col in 'ABCDEFGH'):
        raise ValueError('An existing cell overlaps the conversion comparison.')
    cells: dict[str, object] = {
        'A101': 'Conversion status', 'B101': '=' + status_formula(),
        'A102': 'Conversion banner', 'B102': '=' + banner_formula(),
        'A103': 'Comparison settings', 'A104': 'Live comparison', 'A105': 'Stored comparison',
        'H104': '=$B$103&$C$103&$D$103',
    }
    for col in 'BCDEFG':
        cells[f'{col}104'] = f'=${col}$13'
    for col, address in zip('BCD', INPUTS, strict=True):
        cells[f'{col}103'] = '=' + base.segment_formula(base.ref('Income_Targeting', address))
    if any(len(str(text)) - 1 > base.MAX_FORMULA for text in cells.values()):
        raise ValueError('A conversion context formula exceeds the candidate limit.')
    return replace(layout, cells={**layout.cells, **cells}, names={**layout.names, **NAMES})
