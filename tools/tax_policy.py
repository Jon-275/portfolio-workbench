"""Tax inputs, the tax tables' published rows and the state selector's gate.

The engine prices federal and state tax. This module authors what it reads: the tax and taxable
account inputs, the published rows on ``Tax_Tables``, the state selector with its check on
``Inputs!B129``, and the headers of the tax columns on ``Projection``.
"""

from collections.abc import Callable
from types import ModuleType

from openpyxl.utils.cell import absolute_coordinate

import decision_layout
from input_validation import WORKBOOK_HOUSEHOLD_PROFILE_ROW
import law_sources
import state_catalog
import state_filing
import state_tax_table
from filing_risk_identity import WORKBOOK_FILING_SCHEMA_CELL, WORKBOOK_FILING_SCHEMA_LABEL, WORKBOOK_FILING_SCHEMA_LABEL_CELL
from state_policy import (
    CALIFORNIA_POLICY,
    WORKBOOK_CA_POLICY_VERSION_CELL, WORKBOOK_JURISDICTION_ERROR,
    FLORIDA_POLICY, MULTI_STATE_WORKBOOK_SCHEMA, WORKBOOK_FLORIDA_POLICY_VERSION_CELL,
    WORKBOOK_FLORIDA_POLICY_VERSION_LABEL,
    WORKBOOK_JURISDICTION_LABEL, WORKBOOK_JURISDICTION_NOTE, WORKBOOK_JURISDICTION_ROW, WORKBOOK_STATE_POLICY_SCHEMA,
    WORKBOOK_STATE_POLICY_SCHEMA_CELL, WORKBOOK_STATE_POLICY_SELECTION, WORKBOOK_STATE_POLICY_SELECTOR_FORMULA,
    WORKBOOK_STATE_POLICY_TABLE_LABELS,
)

# The headers of the tax columns the engine posts on Projection, by the engine's name for each.
EXTRA_HEADERS = {
    "FedCapitalIncome": "Federal capital income in AGI",
    "ClosingFedLoss": "Federal capital loss carryforward",
    "CaCapitalIncome": "California capital income in AGI",
    "ClosingCaLoss": "California capital loss carryforward",
    "AmtTaxable": "AMT taxable after exemption",
    "AmtPreferential": "AMT income eligible for gain rates",
    "AmtTentative": "Tentative minimum tax",
    "CaAgi": "State adjusted gross income",
    "CaExemptionCredit": "State exemption credit",
}
PROJECTION_EXTRA = {'FedCapitalIncome': 'BV', 'ClosingFedLoss': 'BW', 'CaCapitalIncome': 'BX',
                    'ClosingCaLoss': 'BY', 'AmtTaxable': 'BZ', 'AmtPreferential': 'CA',
                    'AmtTentative': 'CB', 'CaAgi': 'CC', 'CaExemptionCredit': 'CD'}
_STATE = f'Inputs!$B${WORKBOOK_JURISDICTION_ROW}'
_CALIFORNIA_ACTIVE = f'EXACT({_STATE},"{CALIFORNIA_POLICY.jurisdiction}")'

def _tax_input_check(*, with_single_filing_profile=False, with_multi_state_policy=False):
    joint_pay = 'COUNT(INDEX(D126:F128,0,B4))=3,B126>=0,B126<=1'
    single_pay = 'COUNT(INDEX(D127:F128,0,B4))=2'
    if with_multi_state_policy:
        needs_ca_loss = f'IF({_CALIFORNIA_ACTIVE},COUNT(INDEX(D128:F128,1,B4))=1,TRUE())'
        joint_pay = f'COUNT(INDEX(D126:F127,0,B4))=2,B126>=0,B126<=1,{needs_ca_loss}'
        single_pay = f'AND(COUNT(INDEX(D127:F127,1,B4))=1,{needs_ca_loss})'
    earner_count = 'OR(B11=1,B11=2)'
    if with_single_filing_profile:
        solo = f'EXACT(B{WORKBOOK_HOUSEHOLD_PROFILE_ROW},"Single")'
        joint_pay = f'IF({solo},{single_pay},AND({joint_pay}))'
        earner_count = f'IF({solo},TRUE(),{earner_count})'
    return (f'IFERROR(IF(AND({joint_pay},MIN(B127:B128)>=0,{earner_count},'
            'ISNUMBER(B51),B51>=0,OR(B25>0,B51=0)),'
            '"OK","Check tax inputs"),"Check tax inputs")')


def configure_workbook_state_policy(put: Callable[[str, str, str, str], None],
                                    *, with_single_filing_profile: bool = False, with_multi_state_policy: bool = False,
                                    with_state_filing: bool = False, with_state_catalog: bool = False) -> None:
    """Author the state selector and verify the policy before annual calculations run."""
    # A catalog build prices every state from the shared table, so it admits every state the table lists.
    table_states = with_state_catalog
    if with_state_filing and not (with_single_filing_profile and with_multi_state_policy):
        raise ValueError('The combined tax gate requires both state and household filing inputs.')
    if with_state_catalog and not with_state_filing:
        raise ValueError('The state catalog requires the combined filing controls.')
    row = WORKBOOK_JURISDICTION_ROW
    code = CALIFORNIA_POLICY.jurisdiction
    selected = WORKBOOK_STATE_POLICY_SELECTION
    put('Inputs', f'A{row}', WORKBOOK_JURISDICTION_LABEL, 'label')
    put('Inputs', f'B{row}', '=' + WORKBOOK_STATE_POLICY_SELECTOR_FORMULA, 'input_active')
    for column in 'DEF':
        put('Inputs', f'{column}{row}', code, 'input')
    note = 'Use CA for California or FL for Florida. The household must live there all year.'
    if with_state_catalog:
        note = 'Choose California, Florida or Texas for a full-year resident.'
    if table_states:
        note = state_tax_table.admission_note()
    put('Inputs', f'G{row}', note if with_multi_state_policy else WORKBOOK_JURISDICTION_NOTE, 'note')

    schema_ref = f'Tax_Tables!{absolute_coordinate(WORKBOOK_STATE_POLICY_SCHEMA_CELL)}'
    version_ref = f'Tax_Tables!{absolute_coordinate(WORKBOOK_CA_POLICY_VERSION_CELL)}'
    schema = MULTI_STATE_WORKBOOK_SCHEMA if with_multi_state_policy else WORKBOOK_STATE_POLICY_SCHEMA
    if with_state_catalog:
        schema = state_catalog.WORKBOOK_SCHEMA
    put('Tax_Tables', WORKBOOK_STATE_POLICY_SCHEMA_CELL, schema, 'note')
    put('Tax_Tables', WORKBOOK_CA_POLICY_VERSION_CELL, CALIFORNIA_POLICY.version, 'note')
    for cell, label in WORKBOOK_STATE_POLICY_TABLE_LABELS:
        put('Tax_Tables', cell, label, 'label')

    scenario_formulas = ','.join(f'_xlfn.ISFORMULA(${column}${row})' for column in 'DEF')
    admitted = f'EXACT($B${row},"{code}")'
    expected_selection = f'"{code}"'
    if with_multi_state_policy:
        policies = state_catalog.POLICIES if with_state_catalog else (CALIFORNIA_POLICY, FLORIDA_POLICY)
        admitted = 'OR(' + ','.join(f'EXACT($B${row},"{policy.jurisdiction}")' for policy in policies) + ')'
        if table_states:
            admitted = state_tax_table.admitted(f'$B${row}')
        expected_selection = f'$B${row}'
    checks = (f'EXACT($A${row},"{WORKBOOK_JURISDICTION_LABEL}"),_xlfn.ISFORMULA($B${row}),'
              f'{admitted},EXACT({selected},{expected_selection}),'
              f'NOT(CHOOSE($B$4,{scenario_formulas})),'
              f'NOT(_xlfn.ISFORMULA({schema_ref})),EXACT({schema_ref},"{schema}"),'
              f'NOT(_xlfn.ISFORMULA({version_ref})),EXACT({version_ref},"{CALIFORNIA_POLICY.version}")')
    if with_multi_state_policy:
        florida_ref = f'Tax_Tables!{absolute_coordinate(WORKBOOK_FLORIDA_POLICY_VERSION_CELL)}'
        label_cell = f'A{WORKBOOK_FLORIDA_POLICY_VERSION_CELL[1:]}'
        put('Tax_Tables', label_cell, WORKBOOK_FLORIDA_POLICY_VERSION_LABEL, 'label')
        put('Tax_Tables', WORKBOOK_FLORIDA_POLICY_VERSION_CELL, FLORIDA_POLICY.version, 'note')
        checks += (f',NOT(_xlfn.ISFORMULA({florida_ref})),'
                   f'EXACT({florida_ref},"{FLORIDA_POLICY.version}")')
    if with_state_catalog:
        for cell, value in state_catalog.MARKERS:
            put('Tax_Tables', cell, value, 'label' if cell.startswith('A') else 'note')
            reference = f'Tax_Tables!{absolute_coordinate(cell)}'
            match = (f'EXACT({reference},"{value}")' if isinstance(value, str)
                     else f'AND(ISNUMBER({reference}),{reference}={value})')
            checks += f',NOT(_xlfn.ISFORMULA({reference})),{match}'
        if table_states:
            # The catalog's state list and count are the table's header, so neither can drift from it.
            joined = '&","&'.join(f'Tax_Tables!${cell[0]}${cell[1:]}' for cell in state_catalog.TABLE_CODE_CELLS)
            states, count = (f'Tax_Tables!{absolute_coordinate(cell)}'
                             for cell in (state_catalog.STATES_CELL, state_catalog.COUNT_CELL))
            checks += f',EXACT({states},{joined}),{count}=COUNTA({state_tax_table.state_codes()})'
    if with_multi_state_policy:
        # The dispatched state slots read the shared table, so every multi-state build has it.
        state_tax_table.configure(put)
    if with_state_catalog:
        decision_layout.clear_tax_rows(put)
        law_sources.configure(put)
    error = f'"{WORKBOOK_JURISDICTION_ERROR}"'
    tax_inputs = _tax_input_check(with_single_filing_profile=with_single_filing_profile,
                                  with_multi_state_policy=with_multi_state_policy)
    if with_state_filing:
        filing_label = f'Tax_Tables!{absolute_coordinate(WORKBOOK_FILING_SCHEMA_LABEL_CELL)}'
        filing_version = f'Tax_Tables!{absolute_coordinate(WORKBOOK_FILING_SCHEMA_CELL)}'
        filing_checks = (f'NOT(_xlfn.ISFORMULA({filing_label})),EXACT({filing_label},"{WORKBOOK_FILING_SCHEMA_LABEL}"),'
                         f'NOT(_xlfn.ISFORMULA({filing_version})),EXACT({filing_version},"{state_filing.FILING_SCHEMA}")')
        tax_inputs = f'IF(AND({filing_checks}),{tax_inputs},"Check household filing setup on Inputs")'
    if table_states:
        tax_inputs = (f'IF({state_tax_table.unpriced_plan("$B$130")},{state_tax_table.unpriced_message()},'
                      f'{tax_inputs})')
    put('Inputs', 'B129', f'=IFERROR(IF(AND({checks}),{tax_inputs},{error}),{error})', 'note')


def configure(m: ModuleType, wb: object, *, with_single_filing_profile: bool = False,
              with_multi_state_policy: bool = False, with_state_table: bool = False) -> None:
    """Write the tax inputs, the published rows they cite and the headers of the tax columns on Projection.

    ``with_state_table`` names Projection AU for every state's payroll tax; the build's own draft sets it.
    """
    del wb  # Nothing is read from the template here.
    s = 'Inputs'
    m.put(s,'A125','TAX AND TAXABLE ACCOUNT','band')
    for r,label,default,note in (
        (126,'Primary share of combined wages',0.5,'Used in joint years with two earners. One earner or a single filer uses all modeled wages.'),
        (127,'Opening federal capital loss carryforward',0,'Enter the unused loss from the prior federal return as a positive amount.'),
        (128,'Opening California capital loss carryforward',0,'Enter the unused loss from the prior California return as a positive amount.'),
    ):
        m.put(s,f'A{r}',label,'label')
        m.put(s,f'B{r}',f'=INDEX($D{r}:$F{r},1,$B$4)','percent_active' if r==126 else 'input_active')
        for col in 'DEF':
            m.put(s,f'{col}{r}',default,'percent_input' if r==126 else 'input')
        m.put(s,f'G{r}',note,'note')
        m.put(s,f'H{r}',f'=IF(AND(D{r}=E{r},E{r}=F{r}),"","VARIES")','note')
    if with_multi_state_policy:
        m.put(s, 'B128', f'=IF({_CALIFORNIA_ACTIVE},INDEX($D128:$F128,1,$B$4),0)', 'input_active')
        m.put(s, 'G128', 'For California, enter the unused loss from the prior state return. Florida does not use this amount.',
              'note')
    m.put(s,'A129','Tax inputs','label')
    m.put(s,'B129','='+_tax_input_check(with_single_filing_profile=with_single_filing_profile,
                                       with_multi_state_policy=with_multi_state_policy),'note')
    m.put(s,'G129','A positive opening cost basis requires a positive opening taxable balance.','note')
    m.put(s,'G51','Enter adjusted basis. It may exceed market value. Sales release basis in proportion to the amount sold.','note')

    tax = 'Tax_Tables'
    for r,label,value,note in (
        (190,'Annual net capital loss deduction limit (MFJ or single)',3000,'IRS Topic 409; California Schedule D (540), line 9. Nominal limit.'),
        (191,'Additional Medicare tax threshold (Single)',200000,'IRS Topic 560. Nominal threshold. Household liability uses filing status.'),
        (192,'California exemption credit phaseout start (MFJ, 2025)',504411,'FTB 2025 Form 540, AGI Limitation Worksheet. Forecast indexes this threshold.'),
        (193,'California exemption credit phaseout start (Single, 2025)',252203,'FTB 2025 Form 540, AGI Limitation Worksheet. Forecast indexes this threshold.'),
        (194,'California exemption credit AGI phaseout increment',2500,'FTB 2025 Form 540. Each increment or part of one reduces the credit.'),
        (195,'California exemption credit reduction per exemption and increment',6,'FTB 2025 Form 540. Applied per exemption for each increment or part of one.'),
    ):
        m.put(tax,f'A{r}',label,'label')
        m.put(tax,f'B{r}',value,'money')
        m.put(tax,f'D{r}',note,'note')
    m.put(tax,'A20','Source: IRS Rev. Proc. 2025-32. Gains and qualified dividends stack above ordinary taxable income. The model includes NIIT.')
    m.put(tax,'A26','AMT exemption (MFJ) — see section 10 for modeled rules')
    m.put(tax,'D51','SSA contribution and benefit base; capped per earner. Future bases use the tax index proxy.')
    m.put(tax,'D80','IRS Rev. Proc. 2025-32; Form 6251 ordinary and preferential tax computations.')

    s='Projection'
    for col,label in {'AB':'Basis per taxable dollar','AE':'Realized gain or loss','AQ':'Additional federal AMT',
                      'AR':'Payroll tax by earner','BT':'Primary wages','BU':'Spouse wages',
                      **{col:EXTRA_HEADERS[key] for key,col in PROJECTION_EXTRA.items()},
                      'CE':'Taxable basis removed','CF':'Basis added to retained investments'}.items():
        m.put(s,f'{col}4',label,'header')
    if with_state_table:
        m.put(s,'AU4','State payroll tax','header')
