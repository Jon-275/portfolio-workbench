"""Author the market assumption record and the headers and names of the saved trial rows.

The engine writes each saved row; nothing on the sheet calculates a trial (cutover unit K9-4).
"""
from collections.abc import Callable
from types import ModuleType

from openpyxl import Workbook
from openpyxl.utils.cell import absolute_coordinate, get_column_letter as L

from filing_risk_identity import FILING_CONTEXT_REFS, FILING_NATIVE_CONTEXT
from filing_profile import PROFILE_ROW, SINGLE_DORMANT_INPUTS
import fund_layout
import input_order
import investment_results
import law_sources
import state_catalog
from risk_engine.market_layout import (
    ANNUAL_CAPACITY, FIRST_CAPTURE_ROW as FIRST, TRIAL_ANNUAL_FIRST as ANNUAL_FIRST,
    TRIAL_RECORD_COLUMN as SIGNATURE_COLUMN, trial,
)
from risk_engine.scenario import SCENARIO_INPUT_ROWS, TAX_TABLE_LAST_ROW
from state_filing import NATIVE_CONTEXT as STATE_FILING_NATIVE_CONTEXT
from state_policy import (
    MULTI_STATE_NATIVE_CONTEXT, WORKBOOK_CA_POLICY_VERSION_CELL, WORKBOOK_FLORIDA_POLICY_VERSION_CELL,
    WORKBOOK_FLORIDA_POLICY_VERSION_LABEL, WORKBOOK_JURISDICTION_LABEL, WORKBOOK_JURISDICTION_ROW,
    WORKBOOK_STATE_POLICY_NATIVE_CONTEXT, WORKBOOK_STATE_POLICY_SCHEMA_CELL,
)

SHEET='Risk_Trials'
MARKET='Market_Paths'
CAPACITY=1000
LAST=FIRST+2*CAPACITY+33-1
SIGNATURE=L(SIGNATURE_COLUMN)
# The shared General schedule style shows the start of the raw record on one line.
ASSUMPTION_STYLE = ('schedule', '0')
StyleKey = str | tuple[str, str]
COLUMN_STYLES: dict[int, StyleKey] = {
    1:'whole', 2:ASSUMPTION_STYLE, 3:'whole', 4:'whole', 5:'whole',
    9:'whole', 11:'whole', 12:'decimal', 28:'report_date', 31:'decimal', 33:'whole',
    SIGNATURE_COLUMN:ASSUMPTION_STYLE, SIGNATURE_COLUMN+1:'whole', SIGNATURE_COLUMN+2:'whole',
}
RANK=L(SIGNATURE_COLUMN+1)
FAILURE_RANK=L(SIGNATURE_COLUMN+2)
CONTEXT=f'{MARKET}!$BB$3'
CONTEXT_PREFIX='native-risk-v1|'

FIELDS=trial.FIELDS


def write_context(put: Callable[[str, str, str], None], tax_value: Callable[[str], object], *,
                  with_state_policy: bool = False, with_filing_identity: bool = False,
                  with_multi_state_runtime: bool = False, with_state_filing_runtime: bool = False,
                  with_state_catalog: bool = False) -> int:
    """Write the complete authored formula graph for the market assumption record."""
    if with_multi_state_runtime and (not with_state_policy or with_filing_identity):
        raise ValueError('The multi-state risk runtime requires the state policy without a filing identity.')
    if with_filing_identity and not with_state_policy:
        raise ValueError('Native filing identity requires the explicit California policy.')
    if with_state_filing_runtime and (not with_state_policy or with_filing_identity or with_multi_state_runtime):
        raise ValueError('Use the dedicated combined filing and state risk context.')
    if with_state_catalog and not with_state_filing_runtime:
        raise ValueError('The native state catalog requires the combined filing and state risk context.')
    refs=[('Active scenario','Inputs!B4')]
    for row in SCENARIO_INPUT_ROWS:
        if row == 7:
            continue
        ref = f'INDEX(Inputs!D{row}:F{row},1,Inputs!B4)'
        if (with_multi_state_runtime or with_state_filing_runtime) and row == 128:
            # Florida keeps the entered California loss for a later state switch.
            ref = 'Inputs!$B$128'
        if with_state_filing_runtime and row in SINGLE_DORMANT_INPUTS:
            ref = f'IF(EXACT(Inputs!$B${PROFILE_ROW},"Single"),{SINGLE_DORMANT_INPUTS[row]},{ref})'
        refs.append((f'Selected input {row}', ref))
    for row in (*range(17,25), *range(63,67), 130, 131, 132, 134, 135):
        if row in investment_results.CELLS:
            refs.append((investment_results.LABELS[row], investment_results.reference(row)))
        else:
            refs.append((f'Effective input {row}', f'Inputs!B{row}'))
    refs.extend((f'Expense {col}{row}',f'Inputs!{col}{row}')
                for row in range(75,84) for col in 'BC')
    # Every fund and mix entry, the listed figures and starter mixes as texts, and what the plan makes of its funds.
    refs.extend((f'{sheet} {address}', f'{sheet}!{address}')
                for sheet, address in (*fund_layout.context_cells(), *fund_layout.watch_cells()))
    refs.extend((f'Correlation {row + 1} and {column + 1}', f'{fund_layout.ASSET_SHEET}!{fund_layout.shown_correlation(row, column)}')
                for row in range(fund_layout.PLAN_FUNDS) for column in range(row))
    refs.extend((f'Early loss {row}', f'{fund_layout.ASSET_SHEET}!{fund_layout.PLAN_USED["early"]}{row}') for row in fund_layout.PLAN_ROWS)
    refs.extend((f'Risk input {row}',f'Risk_Settings!B{row}')
                for row in (*range(5,10),*range(14,27),*range(29,37)))
    for row in range(1,TAX_TABLE_LAST_ROW+1):
        for col in 'ABCDEFGH':
            address=f'{col}{row}'
            value=tax_value(address)
            if type(value) in (int,float) or isinstance(value,str) and value.startswith('='):
                refs.append((f'Tax data {address}',f'Tax_Tables!{address}'))
    if with_state_catalog:
        # The entry rows and law figures of v1.8.0. A Single plan stands for the carry value in a Joint-only row.
        # They come before the household and state rows, which scenario.py reads at the end of the record.
        for staged in input_order.STAGED:
            ref = f'INDEX(Inputs!D{staged.row}:F{staged.row},1,Inputs!B4)'
            if staged.joint_only:
                carry = '""' if staged.optional else staged.carry
                ref = f'IF(EXACT(Inputs!$B${PROFILE_ROW},"Single"),{carry},{ref})'
            refs.append((f'Selected input {staged.row}', ref))
        refs.extend((f'Tax data {address}', f'{law_sources.SHEET}!{address}') for address in law_sources.FIGURES)
    if with_filing_identity or with_state_filing_runtime:
        refs.extend(FILING_CONTEXT_REFS)
    if with_state_policy:
        row = WORKBOOK_JURISDICTION_ROW
        refs.extend((
            (WORKBOOK_JURISDICTION_LABEL, f'Inputs!$B${row}'),
            ('State tax workbook schema', f'Tax_Tables!{absolute_coordinate(WORKBOOK_STATE_POLICY_SCHEMA_CELL)}'),
        ))
        if not with_state_catalog:
            refs.append(('State tax policy version', f'Tax_Tables!{absolute_coordinate(WORKBOOK_CA_POLICY_VERSION_CELL)}'))
    if with_state_catalog:
        refs.extend((
            ('State policy catalog', 'Tax_Tables!$B$270'),
            ('State policy count', 'Tax_Tables!$B$271'),
        ))
        # Each state's code and version are read from the shared state tax table.
        for policy, code_cell, version_cell in zip(state_catalog.POLICIES, state_catalog.TABLE_CODE_CELLS,
                                                   state_catalog.TABLE_VERSION_CELLS, strict=True):
            code = policy.jurisdiction
            refs.extend(((f'State code {code}', f'Tax_Tables!{absolute_coordinate(code_cell)}'),
                         (f'State policy {code}', f'Tax_Tables!{absolute_coordinate(version_cell)}')))
    elif with_multi_state_runtime or with_state_filing_runtime:
        refs.append((WORKBOOK_FLORIDA_POLICY_VERSION_LABEL,
                     f'Tax_Tables!{absolute_coordinate(WORKBOOK_FLORIDA_POLICY_VERSION_CELL)}'))
    put('BA1','Assumptions used by the simulation','detail_title')
    put('BA2','Current typed values are compared with the completed run and its captured trials.','report_caption')
    for col,label in zip(('BA','BB','BC','BD'),('Financial driver','Current value','Typed value','Context segment')):
        put(f'{col}4',label,'header')
    for row,(label,ref) in enumerate(refs,5):
        put(f'BA{row}',label,'report_caption')
        put(f'BB{row}',f'=IF(ISBLANK({ref}),"",{ref})','report_caption')
        # Scientific notation keeps units and small rates. Type prefixes distinguish
        # a missing input, a valid zero, and text that happens to look numeric.
        put(f'BC{row}',f'=IF(ISNUMBER(BB{row}),"n"&TEXT(BB{row},"0.00000000000000E+00"),'
            f'IF(BB{row}="","b","t"&BB{row}))&"|"','report_caption')
    chunks=[]
    for row,start in enumerate(range(5,5+len(refs),16),5):
        stop=min(start+16,5+len(refs))
        put(f'BD{row}','='+'&'.join(f'BC{i}' for i in range(start,stop)),'report_caption')
        chunks.append(f'BD{row}')
    put('BA3','Current assumption record','label')
    prefix = WORKBOOK_STATE_POLICY_NATIVE_CONTEXT if with_state_policy else CONTEXT_PREFIX
    if with_filing_identity:
        prefix = FILING_NATIVE_CONTEXT
    if with_multi_state_runtime:
        prefix = MULTI_STATE_NATIVE_CONTEXT
    if with_state_filing_runtime:
        prefix = state_catalog.NATIVE_CONTEXT if with_state_catalog else STATE_FILING_NATIVE_CONTEXT
    put('BB3', f'="{prefix}"&' + '&'.join(chunks),'report_caption')
    return len(refs)


def _context(m: ModuleType, baseline: Workbook, *, with_state_policy: bool = False,
             with_filing_identity: bool = False, with_multi_state_runtime: bool = False,
             with_state_filing_runtime: bool = False, with_state_catalog: bool = False) -> int:
    """Bind the shared context formulas to the workbook compiler's effective tax cells."""
    def tax_value(address: str) -> object:
        """Use an authored override before reading the baseline."""
        authored = m.cells['Tax_Tables']
        return authored[address] if address in authored else baseline['Tax_Tables'][address].value

    return write_context(lambda address, value, style: m.put(MARKET, address, value, style),
                         tax_value,
                         with_state_policy=with_state_policy, with_filing_identity=with_filing_identity,
                         with_multi_state_runtime=with_multi_state_runtime,
                         with_state_filing_runtime=with_state_filing_runtime, with_state_catalog=with_state_catalog)


def _outputs(m: ModuleType) -> None:
    """Head each column of a saved trial row."""
    put=lambda a,v,s='report_money':m.put(SHEET,a,v,s)
    assert len(FIELDS)==32
    put('A6','Trial','header')
    for column,label in enumerate(FIELDS,2):
        put(f'{L(column)}6',label,'header')
    for offset in range(ANNUAL_CAPACITY):
        for nominal in (False,True):
            column=ANNUAL_FIRST+offset+int(nominal)*ANNUAL_CAPACITY
            put(f'{L(column)}6',f'Year {offset} balance, {"future" if nominal else "today’s"} dollars','header')
    put(f'{SIGNATURE}6','Assumptions after capture','header')


def configure(m: ModuleType, baseline: Workbook, *, with_state_policy: bool = False,
              with_filing_identity: bool = False, with_multi_state_runtime: bool = False,
              with_state_filing_runtime: bool = False, with_state_catalog: bool = False) -> None:
    """Author the selected assumption record format and the layout of the saved trial rows."""
    _context(m, baseline, with_state_policy=with_state_policy, with_filing_identity=with_filing_identity,
             with_multi_state_runtime=with_multi_state_runtime, with_state_filing_runtime=with_state_filing_runtime,
             with_state_catalog=with_state_catalog)
    _outputs(m)
    # The engine writes a contiguous batch: fixed, flexible, early-loss and
    # required stresses. Unused capacity remains genuinely blank.
    m.native_names={SHEET:capture_names()}


def capture_names() -> dict[str, str]:
    """Return the local names of the contiguous saved block."""
    return {
        'RiskTrialResults':f'$B${FIRST}:${SIGNATURE}${LAST}',
        'RiskTrialIDs':f'$A${FIRST}:$A${LAST}',
    }
