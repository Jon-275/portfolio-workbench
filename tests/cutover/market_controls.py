"""C0 baseline of the scalar market key, settings, overrides and cached control cells."""
from __future__ import annotations

from collections.abc import Callable, Mapping
import re

from filing_profile import SINGLE_DORMANT_INPUTS
from input_order import STAGED
from workbook_formulas import Cell, FormulaView

# Risk_Settings has three physically separate editable areas. The native input
# block reads the run controls before the stresses. The scalar key does not.
CONTROLS = range(5, 10)
STRESSES = range(14, 27)
RUN = range(29, 37)
# The sheet that holds the assumption record and the readiness cells since cutover unit K9-3m.
HOME = 'Engine_State'


def bind_settings(live: dict[str, str], guards: dict[str, str]) -> dict[str, dict[str, str]]:
    """Bind the physical source of each setting to its gate and its live context position."""
    expected = {f'BB{i}': f'Risk_Settings!B{row}'
                for i, row in enumerate((*CONTROLS, *STRESSES, *RUN), 582)}
    order = {f'Z{i}': f'B{row}' for i, row in enumerate((*CONTROLS, *RUN, *STRESSES), 15)}
    if live != expected or guards != order:
        raise ValueError('Expected the 26 original settings in both physical orders.')
    positions = {source.split('!')[1]: address for address, source in live.items()}
    return {source: dict(guard=address, live=positions[source]) for address, source in guards.items()}


def _guard(formula: str, address: str) -> str:
    """Require error label, type, formula and precision checks to name the same input."""
    match = re.fullmatch(
        r'IF\(ISERROR\(Risk_Settings!\$B\$(\d+)\),"B\1",IFERROR\(AND\(ISNUMBER\(Risk_Settings!\$B\$\1\),'
        r'NOT\(_xlfn.ISFORMULA\(Risk_Settings!\$B\$\1\)\),SIGN\(Risk_Settings!\$B\$\1-TEXT\('
        r'Risk_Settings!\$B\$\1,"0\.00000000000000E\+00"\)\)=0\),FALSE\(\)\)\)', formula)
    if match is None:
        raise ValueError(f'Inconsistent market input check at Risk_Data!{address}.')
    return 'B' + match[1]


def filing_policy() -> dict[int, int | str]:
    """What a Single plan stands for in each dormant row; an optional entry is blank there."""
    staged = {row.row: '""' if row.optional else row.carry for row in STAGED if row.joint_only}
    return {**SINGLE_DORMANT_INPUTS, **staged}


def filing_overrides(records: dict[str, str], policy: Mapping[int, int | str]) -> dict[str, str]:
    """Match the Single substitute and the original joint source of each dormant row."""
    found = {key: value for key, value in records.items() if 'IF(EXACT(Inputs!$B$137,' in value}
    expected = {f'IF(EXACT(Inputs!$B$137,"Single"),{value},INDEX(Inputs!D{row}:F{row},1,Inputs!B4))'
                for row, value in policy.items()}
    if len(found) != len(expected) or set(found.values()) != expected:
        raise ValueError('The live key does not apply the exact filing overrides.')
    return found


def inventory(view: FormulaView, control: Callable[[Cell], dict]) -> dict:
    """Preserve the full ordering before the scalar is replaced by independent chunks."""
    def market(address: str) -> str:
        """Read actual authored formulas, never cached values in place of formulas."""
        formula = view.cell(HOME, address).formula
        if not formula:
            raise ValueError(f'Missing {HOME}!{address}.')
        return formula

    chunks: dict[str, list[str]] = {}
    records = {}
    # 676 rows until the 11 entry rows and 98 law figures of v1.8.0 joined them, and 785 until the entries and figures of the
    # funds took the place of those of the five asset classes, and 1,122 until the 40 Treasury answers joined them. Then 1,162
    # until VXF, BNDX and VGIT brought 15 entries and the 32 texts of the listed figures became 5.
    for i in range(5, 1155):
        key = f'BB{i}'
        value = re.fullmatch(r'IF\(ISBLANK\((.+)\),"",\1\)', market(key))
        encoded = (f'IF(ISNUMBER({key}),"n"&TEXT({key},"0.00000000000000E+00"),'
                   f'IF({key}="","b","t"&{key}))&"|"')
        if not value or market(f'BC{i}') != encoded:
            raise ValueError(f'Missing or shifted market segment at {key}.')
        records[key] = value[1]
        chunks.setdefault(f'BD{5 + (i - 5) // 16}', []).append(f'BC{i}')
    if len(set(records.values())) != len(records):
        raise ValueError(f'Repeated context input in {HOME}.')
    for address, refs in chunks.items():
        if market(address) != '&'.join(refs):
            raise ValueError(f'Unexpected market segment order in {address}.')
    if market('BB3') != '"native-risk-v6|"&' + '&'.join(chunks):
        raise ValueError(f'{HOME}!BB3 must join all 72 chunks in order.')
    live = {ref: source for ref, source in records.items() if 'Risk_Settings!' in source}
    guards = {f'Z{i}': _guard(view.cell('Risk_Data', f'Z{i}').formula or '', f'Z{i}') for i in range(15, 41)}
    settings = bind_settings(live, guards)
    for ref, item in settings.items():
        item['input'] = control(view.cell('Risk_Settings', ref))
    cells = {}
    for sheet, refs in (
        (HOME, ['BB3', 'AL3', 'AL4', 'AL5', 'AL6']),
        ('Risk_Data', ['BB20', *(f'Z{i}' for i in range(1, 48))]),
        ('Path_Ledger', ['H3', 'K3', 'L3', 'M3', 'N3']),
        ('Risk_Trials', ['B7', 'JZ7']),
        ('Funding_Path_Data', ['B7', 'GBH7']),
    ):
        for ref in refs:
            cells[f'{sheet}!{ref}'] = control(view.cell(sheet, ref))
    return dict(cells=cells, settings=settings, sources=records, chunks=chunks,
                filing_overrides=filing_overrides(records, filing_policy()))
