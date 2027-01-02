"""Additional candidate-only identifiers for Income_Targeting, independent of the base and market inputs."""

from __future__ import annotations

from dataclasses import replace

import engine_context as base

INPUTS = ('B5', 'B21', 'B36')
# The chunks of the base context, and the column after the last of them, which holds the settings of the comparison.
# ``EngineCompare.bas`` names both.
BASE_CHUNKS = 8
LAST, EXTRA = base.column_letter(1 + BASE_CHUNKS), base.column_letter(2 + BASE_CHUNKS)
NAMES = {
    'Engine_ConversionStatus': 'Engine_State!$B$101',
    'Engine_ConversionBanner': 'Engine_State!$B$102',
    'Engine_ConversionLiveContext': f'Engine_State!$B$104:${EXTRA}$104',
    'Engine_ConversionContext': f'Engine_State!$B$105:${EXTRA}$105',
    'Engine_Out_Conversion_Detail': "'Conversion Detail'!$A$5:$V$59",
}


def status_formula() -> str:
    """Errors dominate absence and staleness. A reviewed plan cannot have a current comparison."""
    live, stored = 'Engine_ConversionLiveContext', 'Engine_ConversionContext'
    return (f'IFERROR(IF(OR(Engine_BaseStatus="invalid",SUMPRODUCT(--ISERROR({live}))>0,'
            f'LEN(${EXTRA}$104)>{base.MAX_CHUNK_TEXT}),"invalid",'
            f'IF(SUMPRODUCT(--(LEN({stored})>0))=0,"none",'
            f'IF(OR(Engine_BaseStatus<>"current",SUMPRODUCT(--EXACT({live},{stored}))<>{BASE_CHUNKS + 1}),'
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
    """Append the comparison to the base without changing any base cells, names or counts."""
    if (layout.chunks != BASE_CHUNKS or layout.names.get('Engine_LiveContext') != f'Engine_State!$B$13:${LAST}$13'
            or layout.names.get('Engine_BaseContext') != f'Engine_State!$B$14:${LAST}$14'):
        raise ValueError(f'Expected the {BASE_CHUNKS} base chunks on rows 13 and 14, not {layout.chunks}.')
    if set(map(str.casefold, NAMES)) & set(map(str.casefold, layout.names)):
        raise ValueError('An existing name overlaps the conversion comparison.')
    if any(f'{col}{row}' in layout.cells for row in range(101, 106) for col in map(base.column_letter, range(1, 3 + BASE_CHUNKS))):
        raise ValueError('An existing cell overlaps the conversion comparison.')
    cells: dict[str, object] = {
        'A101': 'Conversion status', 'B101': '=' + status_formula(),
        'A102': 'Conversion banner', 'B102': '=' + banner_formula(),
        'A103': 'Comparison settings', 'A104': 'Live comparison', 'A105': 'Stored comparison',
        f'{EXTRA}104': '=$B$103&$C$103&$D$103',
    }
    for col in map(base.column_letter, range(2, 2 + BASE_CHUNKS)):
        cells[f'{col}104'] = f'=${col}$13'
    for col, address in zip('BCD', INPUTS, strict=True):
        cells[f'{col}103'] = '=' + base.segment_formula(base.ref('Income_Targeting', address))
    if any(len(str(text)) - 1 > base.MAX_FORMULA for text in cells.values()):
        raise ValueError('A conversion context formula exceeds the candidate limit.')
    return replace(layout, cells={**layout.cells, **cells}, names={**layout.names, **NAMES})
