"""Compile the plan of the workbook draft: its inputs, its report formulas and the frames of the engine's ledgers.

The engine prices the plan. The five ledgers are authored with their titles and headers, and rows 5 to 130
as blank cells that keep each column's number format; the engine build makes them the engine's output.
"""
import argparse
from collections import defaultdict
from collections.abc import Mapping, Sequence
from pathlib import Path
import sys
from workbook_plan import plan_digest, write_plan
from openpyxl import Workbook, load_workbook
from openpyxl.utils.cell import column_index_from_string, get_column_letter as L
import candidate_layout
import dashboard
import filing_profile
import state_filing
from filing_risk_identity import (
    WORKBOOK_FILING_SCHEMA_CELL, WORKBOOK_FILING_SCHEMA_LABEL, WORKBOOK_FILING_SCHEMA_LABEL_CELL,
)
import plan_notices
import plan_report
import input_order
import input_record
import input_validation
import investment_results
import start_here
import risk_cleanup
import risk_presentation
import risk_workbook
import roth_contributions
import workbook_layout
import workbook_guide
import native_risk
import healthcare
import irmaa_history
import published_tax
import state_tax_table
import tax_policy
import targeting
from example_inputs import example_asset_cells

END = 130
OPTION = '--test-ordered-state-catalog-runtime'
MODULES = ['Cash_Flow', 'Roth_Access', 'Checks','Healthcare','Risk_Settings',risk_presentation.SHEET,risk_workbook.SHEET,dashboard.SHEET,plan_report.METRICS,plan_report.APPENDIX,plan_report.INDEX]
cells = defaultdict(dict)
styles = defaultdict(dict)
shared = defaultdict(dict)

def put(sheet, address, value, style=None):
    cells[sheet][address] = value
    if style: styles[sheet][address] = style


def row(sheet, r, values, style=None):
    for i,value in enumerate(values,1):
        put(sheet,f'{L(i)}{r}',value,style)


def blank_rows(sheet: str, columns: Mapping[str, str | None]) -> None:
    """Author rows 5 to END of an engine ledger as blank cells, each with its column's number format."""
    for r in range(5, END + 1):
        for column, style in columns.items():
            put(sheet, f'{column}{r}', '', style)


def _cash_input_checks(*, primary_only=False):
    if primary_only:
        numeric = ('COUNT(INDEX(D86:F89,0,B4),INDEX(D93:F93,0,B4),'
                   'INDEX(D95:F95,0,B4),INDEX(D97:F98,0,B4))=8')
        splits = ('MIN(B86,B89)>=0', 'MAX(B86,B89)<=1')
        owner_check = 'B97=1'
    else:
        numeric = 'COUNT(INDEX(D86:F98,0,B4))=13'
        splits = ('MIN(B86,B89:B91)>=0', 'MAX(B86,B89:B91)<=1')
        owner_check = 'OR(B97=1,B97=2)'
    age_limits = ((29, 'B130'), (87, 125), (88, 125), (92, 'B130'), (93, 'B130'),
                  (94, 'B130'), (95, 126), (96, 126))
    ages = ','.join(f'B{r}=INT(B{r}),B{r}>=0,B{r}<={limit}' for r,limit in age_limits
                    if not primary_only or r not in (92,94,96))
    survivor = (() if primary_only else
                ('ISNUMBER(CHOOSE(B4,D55,E55,F55))','CHOOSE(B4,D55,E55,F55)>=0','CHOOSE(B4,D55,E55,F55)<=1'))
    return ','.join((numeric,ages,'B87<=B88',*splits,owner_check,'OR(B98=0,B98=1)','OR(B28=1,B28=2)',
                     'MIN(B25:B27,B30:B38,B42:B44,B46:B47,B52,B59)>=0',*survivor,
                     'OR(B28=2,B30<=B27)','B13>=-1','B14>-1','MIN(Asset_Allocation!B99:C102)>-1'))


def inputs(wb: Workbook, *, with_single_filing_profile: bool = False, with_irmaa_history: bool = False,
           with_state_filing: bool = False, with_ordered_inputs: bool = False) -> None:
    rows = [
        ('Cash share of other taxable income',1,'0 to 1. The full amount is taxable during its active years.'),
        ('Other taxable income starts at age',0,'Age of the primary person. 0 includes all years from today.'),
        ('Other taxable income ends at age',125,'Last year included. Use the same age for a one-year receipt.'),
        ('Cash share of tax-exempt interest',1,'External cash only. Do not also include this interest in brokerage returns.'),
        ('Primary share of opening Roth',0.5,'Allocate the opening balance and accessible IRA basis by owner. Confirm the split.'),
        ('Primary share of Roth IRA savings',0.5,'Remaining savings go to the spouse. Use 100% for the primary person only.'),
        ('Spouse first Roth IRA tax year',0,'0 means unknown. Confirm before relying on access to earnings.'),
        ('Primary workplace Roth first tax year',0,'0 excludes this balance from withdrawals until the plan is confirmed.'),
        ('Spouse workplace Roth first tax year',0,'0 excludes this balance from withdrawals until the plan is confirmed.'),
        ('Primary first workplace distribution age',126,'Access unconfirmed excludes withdrawals. Enter the distribution age confirmed by the plan.'),
        ('Spouse first workplace distribution age',126,'Access unconfirmed excludes withdrawals. Enter the distribution age confirmed by the plan.'),
        ('Traditional account owner',1,'1 = primary, 2 = spouse. One owner for withdrawals, conversions and RMDs.'),
        ('Include eligible Roth IRA savings?',1,'1 applies the direct Roth IRA limit. 0 leaves new Roth IRA savings out.'),
    ]
    put('Inputs','A85','CASH AND ACCOUNT ACCESS','band')
    for r,(label,value,note) in enumerate(rows,86):
        put('Inputs',f'A{r}',label,'label')
        put('Inputs',f'B{r}',f'=INDEX($D{r}:$F{r},1,$B$4)','percent_active' if r in (86,89,90,91) else 'input_active')
        for col in 'DEF': put('Inputs',f'{col}{r}',value,'percent_input' if r in (86,89,90,91) else 'input')
        put('Inputs',f'G{r}',note,'note')
        put('Inputs',f'H{r}',f'=IF(AND(D{r}=E{r},E{r}=F{r}),"","VARIES")','note')
    for r in (95, 96):
        styles['Inputs'][f'B{r}'] = 'access_active'
        styles['Inputs'].update({f'{column}{r}': 'access_input' for column in 'DEF'})
    put('Inputs','A99','Cash and account input check','label')
    cash_ready = f'AND({_cash_input_checks()})'
    profile_conditions = []
    solo = None
    if with_single_filing_profile:
        profile_row = input_validation.WORKBOOK_HOUSEHOLD_PROFILE_ROW
        solo = f'EXACT(B{profile_row},"Single")'
        label = state_filing.PROFILE_LABEL if with_state_filing else filing_profile.PROFILE_LABEL
        put('Inputs', f'A{profile_row}', label, 'label')
        put('Inputs', f'B{profile_row}', filing_profile.PROFILE_ACTIVE_FORMULA, 'input_active')
        for col in 'DEF':
            put('Inputs', f'{col}{profile_row}', 'Joint', 'input')
        profile_note = ('Joint uses married filing jointly. Single models one person.' if with_state_filing else
                        'Joint uses the survivor assumptions. Single models one person. Market risk is disabled.')
        put('Inputs', f'G{profile_row}', profile_note, 'note')
        put('Inputs', f'H{profile_row}',
            f'=IF(AND(D{profile_row}=E{profile_row},E{profile_row}=F{profile_row}),"","VARIES")', 'note')
        entered_formulas = ','.join(f'_xlfn.ISFORMULA({col}{profile_row})' for col in 'DEF')
        profile_conditions = [
            (f'OR(CHOOSE(B4,{entered_formulas}),NOT(OR(EXACT(B{profile_row},"Joint"),{solo})))',
             'Enter Joint or Single in the selected household profile'),
            (f'AND({solo},IFERROR(B97<>1,TRUE()))', 'For Single, assign the traditional account to the primary person'),
            (f'AND({solo},IFERROR(B121<>1,TRUE()))', 'For Single, assign the HSA to the primary person'),
        ]
        cash_ready = f'IF({solo},AND({_cash_input_checks(primary_only=True)}),{cash_ready})'
    put('Inputs','B99',f'=IFERROR(IF({cash_ready},"OK","Check cash and Roth inputs"),"Check cash and Roth inputs")','note')
    put('Inputs','A83',"Use today's dollars. Shared by all scenarios.", 'note')
    if with_ordered_inputs:
        for staged in input_order.STAGED:
            entry, active = f'{staged.style}_input'.removeprefix('input_'), f'{staged.style}_active'
            put('Inputs', f'A{staged.row}', staged.label, 'label')
            put('Inputs', f'B{staged.row}', f'=INDEX($D{staged.row}:$F{staged.row},1,$B$4)', active)
            put('Inputs', f'C{staged.row}', staged.unit, 'label')
            for col in 'DEF':
                put('Inputs', f'{col}{staged.row}', input_order.EXAMPLE_STAGED[f'{col}{staged.row}'], entry)
            put('Inputs', f'G{staged.row}', staged.note, 'note')
            put('Inputs', f'H{staged.row}', f'=IF(AND(D{staged.row}=E{staged.row},E{staged.row}=F{staged.row}),"","VARIES")', 'note')
        for staged in (*input_order.HSA_CHECKS, *input_order.STAGED):
            put('Inputs', f'I{staged.row}', input_validation.staged_check(staged), 'note')
        put('Inputs', f'A{input_order.STAGED_STATUS_ROW}', 'Check of input rows 121, 124 and 143 to 153', 'label')
        put('Inputs', f'B{input_order.STAGED_STATUS_ROW}', input_validation.staged_status(), 'note')
        for address, content in plan_notices.cells().items():
            put('Inputs', address, content, 'note')
    put('Inputs','A84','One-time expense check','label')
    put('Inputs','B84',input_validation.expense_check(),'note')
    put('Inputs','A130','Opening year for plan and balances','label')
    put('Inputs','B130',2026,'input')
    put('Inputs','A131','Annual investment fee','label')
    put('Inputs','B131',0,'percent_input')
    put('Inputs','A132','Annual healthcare inflation','label')
    put('Inputs','B132','','percent_input')
    put('Inputs','A133','Year, fee and healthcare check','label')
    put('Inputs','B133','=IFERROR(IF(AND(ISNUMBER(B130),B130=INT(B130),B130>=2026,B130<=9999-125,ISNUMBER(B131),B131>=0,B131<1,OR(B132="",AND(ISNUMBER(B132),B132>-1))),"OK","Check opening year, fees and healthcare inflation"),"Check opening year, fees and healthcare inflation")','note')
    selector = 'AND(ISNUMBER(B4),B4=INT(B4),B4>=1,B4<=3)'
    age_checks = []
    whole_ages = ((8, 'your current age'), (10, 'your retirement age'), (53, 'the last age to show'))
    if with_ordered_inputs:
        # The ages come from birth years, so a bad opening year is named before them.
        whole_ages = whole_ages[1:]
        for wrong in ('COUNT(B130)<>1', 'OR(B130<>INT(B130),B130<2026,B130>9999-125)'):
            age_checks.append((wrong, 'Enter the opening year on Inputs row 130 as a whole year from 2026 to 9874'))
        joint = f'EXACT(B{input_validation.WORKBOOK_HOUSEHOLD_PROFILE_ROW},"Joint")'
        for number, whose, applies in ((8, 'your birth year', ''), (9, 'your spouse’s birth year', f'{joint},')):
            age_checks.append((f'AND({applies}COUNT(INDEX(D{number}:F{number},1,B4))<>1)', f'Enter {whose} on Inputs row {number}'))
            age_checks.append((f'AND({applies}OR(B{number}<>INT(B{number}),B{number}<0,B{number}>{input_order.OLDEST_AGE}))',
                               f'Check {whose} on Inputs row {number}. It must give an age from 0 to {input_order.OLDEST_AGE} '
                               'in the opening year'))
    for number, label in whole_ages:
        source = f'INDEX(D{number}:F{number},1,B4)'
        age_checks.append((f'COUNT({source})<>1', f'Enter {label} on Inputs'))
        age_checks.append((f'OR(B{number}<>INT(B{number}),B{number}<0,B{number}>125)',
                           f'Enter {label} as a whole number from 0 to 125'))
    working = 'AND(B53>B8,B10>B8+1)'
    retired = 'B53>=MAX(B10,B8+1)'
    required = [
        ('B53<B8', 'The last age to show must be at least the age you reach in the opening year'),
        (f'AND({working},COUNT(INDEX(D12:F12,1,B4))<>1)', 'Enter annual pay on Inputs'),
        (f'AND({working},COUNT(INDEX(D36:F36,1,B4))<>1)', 'Enter annual spending now on Inputs'),
        (f'AND({retired},COUNT(INDEX(D37:F37,1,B4))<>1)', 'Enter retirement spending on Inputs'),
        ('OR(Asset_Allocation!B94<>"OK",Asset_Allocation!B95<>"OK")', 'Check the selected mixes on Asset_Allocation'),
        ('IFERROR(OR(COUNT(Asset_Allocation!B6:E10)<>20,MIN(Asset_Allocation!B6:B10)<=-1,'
         'MIN(Asset_Allocation!C6:E10)<0),TRUE())', 'Check asset returns, volatility and income on Asset_Allocation'),
    ]
    readiness = f'B{irmaa_history.HISTORY_CHECK_ROW}' if with_irmaa_history else '"OK"'
    for condition, message in reversed(profile_conditions + age_checks + required +
                                       input_validation.core_input_checks(single_profile=solo)):
        readiness = f'IF({condition},"{message}",{readiness})'
    put('Inputs', 'B71', f'=IFERROR(IF({selector},{readiness},"Choose scenario 1, 2 or 3"),"Check scenario and ages")')
    checks = [71, 84, 99, 125, 129, 133, *([input_order.STAGED_STATUS_ROW] if with_ordered_inputs else [])]
    ready = ','.join(f'B{row}="OK"' for row in checks)
    put('Inputs', 'B70', f'=IF(AND({ready}),B53-B8+1,0)')
    investment_results.configure(put)
    for col in 'DEF':
        styles['Inputs'][f'{col}55'] = 'percent_input'
    styles['Inputs']['B55'] = 'percent_active'
    put('Inputs','A55','Survivor’s share of combined Social Security','label')
    survivor_share = 'CHOOSE(B4,D55,E55,F55)'
    if solo is not None:
        survivor_share = f'IF({solo},0,{survivor_share})'
    put('Inputs','B55','='+survivor_share)
    put('Inputs','C55','%','label')
    for addr, val in {'A13':'Annual wage growth',
                      'A26':'Opening pre-tax IRA or 401(k) balance','A27':'Opening Roth balance',
                      'A28':'Opening Roth type: 1 = Roth IRA, 2 = workplace Roth',
                      'A29':'Primary first Roth IRA tax year','A30':'Opening Roth IRA basis accessible today',
                      'A35':'Annual Roth IRA savings target (combined)','A50':'Last conversion age (traditional owner)',
                      'A44':'Your Social Security, annual benefit',
                     }.items():
        put('Inputs',addr,val)

CASH_HEADERS = ['Year','Age','Cash income','Required spending','HSA paid','Opening tax payable',
                'Roth target','Taxable available','Traditional available','Roth available','Gross draw capacity',
                'Funding status','Current tax','Tax paid','Ending tax payable','Spending paid','Unpaid spending',
                'Roth contribution','Unfunded Roth target','Taxable deposit','Cash residual','Essential shortfall',
                'Net cash need before tax','Eligible Roth savings cap','Cash before payments','Draw search width',
                'Eligible assets before draws','Cash income before premium credit','ACA premium credit']
ROTH_HEADERS = ['Year','Primary age','Spouse age','Primary IRA opening','Spouse IRA opening',
                'Primary workplace opening','Spouse workplace opening','Primary eligible opening basis','Spouse eligible opening basis',
                'Primary conversion basis','Spouse conversion basis','Primary seasoned basis','Spouse seasoned basis',
                'Primary IRA first year','Spouse IRA first year','Primary IRA accessible','Spouse IRA accessible',
                'Primary workplace accessible','Spouse workplace accessible','Roth accessible','Primary IRA draw',
                'Spouse IRA draw','Primary workplace draw','Spouse workplace draw','Primary savings','Spouse savings',
                'Primary conversion','Spouse conversion','Primary basis remaining','Spouse basis remaining',
                'Primary conversion basis remaining','Spouse conversion basis remaining','Primary seasoned basis remaining',
                'Spouse seasoned basis remaining','Primary IRA closing','Spouse IRA closing','Primary workplace closing',
                'Spouse workplace closing','Roth closing','Primary savings capacity','Spouse savings capacity','Roth net transfer']

def cash_ledger() -> None:
    """Author the cash ledger's titles and headers; the engine writes its rows."""
    s='Cash_Flow'
    put(s,'A1','Annual cash flow','title')
    put(s,'A2','Future dollars. Income and draws pay taxes, prior unpaid bills and current costs in that order. Income sources start in AN; unpaid bills start in AR.','report_caption')
    put(s,'A3','Open income sources','report_link')
    put(s,'AN1','Cash income sources','detail_title')
    put(s,'AN2','These amounts total cash income before any Marketplace credit.','report_caption')
    put(s,'AN3','Back to cash flow','report_link')
    row(s,4,CASH_HEADERS,'header')
    for col, label in zip(('AN','AO','AP','AQ'), ('Pay after pre-tax savings','Social Security',
                                                'Other spendable income','Outside cash interest')):
        put(s,f'{col}4',label,'report_table_head')
    put(s, 'AR1', 'Unpaid required spending', 'detail_title')
    put(s, 'AR2', 'Prior unpaid bills are paid before current spending. Financing interest is zero.', 'report_caption')
    for column, label in zip(('AR', 'AS', 'AT', 'AU', 'AV', 'AW'), (
        'Opening unpaid spending', 'Prior spending repaid', 'Current spending paid',
        'Newly unpaid spending', 'Cumulative newly unpaid spending', 'Spending obligation reconciliation',
    )):
        put(s, f'{column}4', label, 'header')
    blank_rows(s, {**{L(i): 'money' for i in range(1, len(CASH_HEADERS) + 1)}, **dict.fromkeys(('AN', 'AO', 'AP', 'AQ'), 'money'),
                   **dict.fromkeys(('AR', 'AS', 'AT', 'AU', 'AV', 'AW'), 'cents')})


def roth() -> None:
    """Author the Roth ledger's titles and headers; the engine writes its rows."""
    s='Roth_Access'; put(s,'A1','Roth balances and access','title')
    put(s,'A2','Future dollars. Roth IRA and workplace Roth (such as a Roth 401(k)) each have their own access limits.','report_caption')
    put(s,'A3','See Projection for pre-tax IRA and 401(k) balances.','report_caption')
    row(s,4,[label.replace(' IRA', ' Roth IRA').replace(' workplace', ' workplace Roth')
             for label in ROTH_HEADERS],'header')
    blank_rows(s, {L(i): 'money' for i in range(1, len(ROTH_HEADERS) + 1)})


def projection(wb: Workbook) -> None:
    """Rename the template's headers and author every row the engine writes as blank cells."""
    s='Projection'
    for a,label in {'M4':'Roth IRA savings funded','Q4':'Cash need before current tax','X4':'Accessible Roth at year start',
                    'Z4':'Essential funding shortfall','AV4':'Current-year tax','BB4':'Taxable savings deposited',
                    'CG4':'Social Security price index'}.items(): put(s,a,label)
    put(s,'CG3','The primary’s index','report_caption')
    put(s,'CH4',filing_profile.HOUSEHOLD_LABEL,'header')
    # The template holds the formula model's rows; a blank written here keeps each cell's own format.
    for cells_of_row in wb[s].iter_rows(min_row=5, max_row=END):
        for cell in cells_of_row:
            if cell.value is not None:
                put(s, cell.coordinate, '')
    first, last = (column_index_from_string(column) for column in ('BT', 'CF'))
    blank_rows(s, {**{L(i): 'money' for i in range(first, last + 1)}, 'CG': 'decimal', 'CH': 'label'})


def reporting() -> None:
    """Write the base-plan metrics consumed by the Summary."""
    s='Summary'; h='Inputs!$B$70'; first='MAX(2,Inputs!$B$10-Inputs!$B$8+1)'
    shortfalls = 'Projection!$BR$5:$BR$130'
    eligible=f'AND({h}>={first},MAX(Inputs!$B$8+1,Inputs!$B$10)<60)'
    target=f'INDEX(Cash_Flow!$H$5:$H$130,{first})+INDEX(Roth_Access!$T$5:$T$130,{first})'
    # Tax over wages in the final working year: 0 with no wages, and an error in either figure shows as one.
    final = 'MAX(1,Inputs!$B$10-Inputs!$B$8)'
    tax, wages = (f'INDEX({candidate_layout.column_range(field)},{final})'
                  for field in ('projection.current_year_tax', 'projection.gross_wages'))
    tax_share = investment_results.quotient(tax, wages, '0')
    for a,x in {'B5':'=COUNTIF(Inputs!$H$8:$H$69,"VARIES")+COUNTIF(Inputs!$H$86:$H$98,"VARIES")',
        'A12':'First-year savings rate','C12':'Actual savings, including employer contributions, divided by gross household cash receipts plus employer contributions.',
        'B12':'=IF(AND(Inputs!$B$70>=2,Projection!E6="Working",SUM(Cash_Flow!C6,Projection!J6:L6)>0),(SUM(Projection!J6:M6)+MAX(0,Projection!BB6-Projection!V6))/SUM(Cash_Flow!C6,Projection!J6:L6),"")',
        'A19':'Available bridge assets at retirement','B19':f'=IF({eligible},{target},"")',
        'C19':'Opening brokerage balance plus Roth funds available in the first bridge year. See Roth_Access.',
        'B25':'=IF(Inputs!$B$70=0,IF(Inputs!$B$71<>"OK",Inputs!$B$71,IF(Inputs!$B$84<>"OK",Inputs!$B$84,IF(Inputs!$B$99<>"OK",Inputs!$B$99,IF(Inputs!$B$125<>"OK","Check healthcare inputs",IF(Inputs!$B$129<>"OK",Inputs!$B$129,IF(Inputs!$B$133<>"OK",Inputs!$B$133,Inputs!$B$154)))))),IF(COUNTIF(Healthcare!$T$6:$T$130,"Missing*")+COUNTIF(Healthcare!$T$6:$T$130,"Confirm*")>0,"Check healthcare inputs",IF(COUNTIF(Cash_Flow!$AM$5:$AM$130,"OK")<>Inputs!$B$70,"Check funding calculation",IF(MAX(Projection!$BR$5:$BR$130)<0.01,"YES","NO - cash shortfall"))))',
        # No IF over the range: Excel would intersect it with this row in an ordinary formula.
        # ISNUMBER keeps blanks and text out; INDEX(...,0) makes Excel evaluate the whole range.
        'B26':('=IF(B25="YES","None",IF(B25="NO - cash shortfall",'
               f'INDEX(Projection!$B$5:$B$130,MATCH(1,INDEX(ISNUMBER({shortfalls})*'
               f'({shortfalls}>=0.01),0),0)),""))'),
        'C25':'Checks required spending and tax in each working and retirement year.',
        'A33':'Opening Roth account type','B33':'=IF(Inputs!$B$70=0,"",IF(Inputs!$B$28=2,"Workplace Roth","Roth IRA"))',
        'C33':'New Roth IRA savings and conversions are tracked separately by owner.',
        'A34':'First-year Roth savings below target','B34':'=IF(Inputs!$B$70>=2,Cash_Flow!S6,"")',
        'C34':'An unfunded savings target is separate from a spending or tax shortfall.',
        'B39':f'=IF(OR({h}=0,Inputs!$B$10>Inputs!$B$53),"",IF((Inputs!$B$10<=Inputs!$B$8),"n/a - no working years",{tax_share}))',
        }.items(): put(s,a,x)


def reconciliation() -> None:
    """Author the headers of the reconciliation columns on Cash_Flow and of Checks; the engine writes their rows."""
    sheet = 'Checks'
    put(sheet, 'A1', 'Model checks', 'title')
    put(sheet, 'A2', 'Review flags a difference above one cent or a funding calculation that needs checking.', 'report_caption')
    put(sheet, 'A3', 'A year can pass these checks and still have unpaid spending or taxes.', 'report_caption')
    diagnostics = {
        'C': 'Cash balance error', 'D': 'Tax balance error', 'E': 'Roth balance error',
        'F': 'Portfolio flow error', 'G': 'Roth draw over access', 'H': 'Negative account balance',
        'K': 'ACA credit reconciliation', 'L': 'HSA over eligible costs', 'M': 'Taxable basis reconciliation',
    }
    row(sheet, 4, ['Year', 'Age', *(diagnostics[col] for col in 'CDEFGH'),
                   'Funding calculation', 'Reconciliation', *(diagnostics[col] for col in 'KLM')], 'header')
    ledger_columns = {col: L(index) for index, col in enumerate(diagnostics, len(CASH_HEADERS) + 1)}
    for col, label in diagnostics.items():
        put('Cash_Flow', f'{ledger_columns[col]}4', label, 'header')
    put('Cash_Flow', 'AM4', 'Reconciliation', 'header')
    blank_rows('Cash_Flow', {**dict.fromkeys(ledger_columns.values(), 'cents'), 'AM': None})
    blank_rows(sheet, {**dict.fromkeys('ABIJ', 'money'), **dict.fromkeys('CDEFGHKLM', 'cents')})


def guidance(start_sheet):
    """Replace the template's long introduction and explain editable inputs."""
    for address, (value, style) in start_here.CONTENT.items():
        put('README', address, value, style)
    for row in start_sheet.iter_rows():
        for cell in row:
            if cell.value is not None and cell.coordinate not in start_here.CONTENT:
                put('README', cell.coordinate, '')

    styles['Inputs'].update({f'G{row}': 'note' for row in (14, 55, 130, 131, 132)})
    notes = {
        'Inputs': {
            'A1': 'Set up your plan',
            'A2': 'Try the fictional Example plan first. Open Summary to see whether it pays spending and taxes through age 95.',
            'A3': ('=IF(B71<>"OK",B71,IF(B70=0,\'Planning Metrics\'!$B$25,'
                   '"For the example, choose 2 in B4 to compare retirement at 65. Edit shaded inputs for your own plan."))'),
            'A4': 'Scenario to view or edit (1–3)',
            'C4': '=IFERROR(B7,"Choose a scenario")',
            'G4': 'Open Summary',
            'G7': 'Rename the scenario if you change its purpose.',
            'G8': 'Your age in the opening year. Plan Inputs asks for your birth year.',
            'G9': 'Your spouse’s age in the opening year. Plan Inputs asks for the birth year.',
            'G10': 'Enter the age when wages stop.',
            'G11': 'Enter how many people earn wages.',
            'G12': 'Enter total yearly pay before taxes and deductions.',
            'G13': 'Enter the full annual pay increase, including inflation.',
            'G14': 'Enter expected yearly inflation for general expenses.',
            'A15': 'Investment profile during working years',
            'A16': 'Investment profile in retirement',
            'G15': 'Choose 1, 2 or 3. Compare profiles on Asset_Allocation.',
            'G16': 'Choose 1, 2 or 3. See returns for both profiles on Asset_Allocation.',
            'G25': 'Enter the current value of investments in taxable accounts.',
            'G26': 'Enter the pre-tax IRA and 401(k) balance for the owner in row 97.',
            'G27': 'Enter the combined Roth balance today.',
            'G28': 'Use 1 for Roth IRA or 2 for a Roth 401(k) or other workplace Roth.',
            'G29': 'Enter your first Roth IRA tax year. Use 0 if unknown.',
            'G30': 'Enter Roth IRA contributions and conversions available today.',
            'G31': 'Enter your current health savings account (HSA) balance.',
            'G32': 'Enter combined annual pre-tax 401(k) contributions.',
            'G33': 'Enter what your employer adds each year.',
            'G34': 'Enter your annual health savings account contribution.',
            'G35': 'Enter the annual Roth IRA savings goal for both people.',
            'G36': 'Enter what you spend now, including healthcare.',
            'G37': 'Enter retirement spending. Enter healthcare separately below.',
            'G38': 'Enter mortgage principal and interest included above.',
            'G39': 'Enter the calendar year of your last payment.',
            'G40': 'Enter months paid in that year. January counts as 1.',
            'G41': 'Enter the rate used to estimate your savings target.',
            'G42': 'Enter yearly premiums and care costs before Medicare.',
            'G43': 'Enter yearly Medicare, supplemental and out-of-pocket costs.',
            'G44': 'Enter your own yearly benefit. Row 148 says which age it is for.',
            'G45': 'Enter the claim age used for the benefit in row 44, from 62 to 70.',
            'G46': 'Enter yearly tax-exempt interest. See cash share in row 89.',
            'G47': 'Enter the yearly amount to move from traditional savings to Roth.',
            'G48': 'Use 1 for taxable first or 2 for traditional up to row 49.',
            'G49': 'Enter the income limit after the standard deduction.',
            'G50': 'Enter the account owner’s last age for Roth conversions.',
            'G51': 'Enter your cost basis from your brokerage records.',
            'G52': 'Enter annual taxable income apart from wages. See rows 86–88.',
            'G53': 'Enter the last age to show, up to 125.',
            'G54': 'Enter your age at first death. Use 999 for a two-person plan.',
            'G55': 'Enter the share of both benefits together that a survivor receives.',
            'G56': 'Enter the share of the couple’s spending the survivor needs.',
            'G57': 'Enter the survivor’s share of the couple’s healthcare budget.',
            'G58': 'Enter the age care starts. Use 999 to leave it out.',
            'G59': 'Enter the yearly cost of care in today’s dollars.',
            'G60': 'Enter how many years you expect to pay for long-term care.',
            'G61': 'Enter the tax rate for estimating after-tax net worth.',
            'A62': 'Legacy Marketplace income reference',
            'G62': 'This value supplies the reference ratio on Projection.',
            'G67': 'Leave blank for the age the law sets. Enter an age from 72 to 120 only to test another start age.',
            'G68': 'Use 1 for fixed early withdrawals or 0 to leave them out.',
            'G69': 'Enter the annual rate used to set the fixed payment.',
            'A73': 'ONE-TIME EXPENSES',
            'G86': 'Enter 100% if you can spend all of the other taxable income in row 52.',
            'G87': 'Enter your age when the income starts. Use 0 for the first year.',
            'G88': 'Enter the last age you receive it. Match row 87 for one year.',
            'G89': 'Enter the share paid out in cash. Count the interest once.',
            'G90': 'Enter your share of the opening Roth balance and available basis.',
            'G91': 'Enter your share of planned Roth IRA savings.',
            'G92': 'Enter your spouse’s first Roth IRA tax year. Use 0 if unknown.',
            'G93': 'Enter the first workplace Roth tax year. Use 0 if unknown.',
            'G94': 'Enter the first workplace Roth tax year. Use 0 if unknown.',
            'G95': 'Enter the first withdrawal age. Use 126 to exclude the account.',
            'G96': 'Enter the first withdrawal age. Use 126 to exclude the account.',
            'G97': 'Use 1 for your account or 2 for your spouse’s.',
            'G98': 'Use 1 to include eligible Roth IRA savings or 0 to skip.',
            'G126': 'Enter your share of wages when both people work.',
            'G130': 'Enter the year your opening ages and balances apply to.',
            'G131': 'Enter 0 if your investment returns already include fees.',
            'G132': 'Enter a rate for medical costs or leave blank to use general inflation.',
        },
        'Summary': {
            'A25': 'Can the plan cover its costs?',
            'C25': 'YES means the plan covers spending, healthcare and tax through the selected end age.',
            'A26': 'First year the plan falls short',
            'C26': 'Find this year in Cash_Flow to see what went unpaid.',
            'A27': 'Largest amount unpaid in one year',
            'C27': 'Includes unpaid required spending and taxes.',
            'A30': 'Estimated tax on traditional savings today',
            'C30': 'Uses the tax rate you enter on Plan Inputs.',
            'C34': 'This is the gap in planned savings. Required costs are checked above.',
            'C42': 'Total moved from traditional savings to Roth, in the dollars of each year.',
        },
        'Income_Targeting': {
            'A2': 'Enter an age and a conversion amount to compare costs for one retirement year.',
        },
    }
    for address, value in {
        'J4': 'Jump to',
        'J5': 'Ages and pay',
        'J6': 'Savings and contributions',
        'J7': 'Spending and healthcare',
        'J8': 'Social Security and income',
        'J9': 'End age and later-life costs',
        'J10': 'One-time expenses · all scenarios',
        'J11': 'Account access and taxes',
        'J12': 'Healthcare details',
        'J13': 'Settings for all scenarios',
        'J15': 'Review your result',
        'J16': 'View input decisions',
    }.items():
        put('Inputs', address, value, 'report_section' if address == 'J4' else 'report_link')
    for sheet, cells_by_address in notes.items():
        for address, text in cells_by_address.items():
            put(sheet, address, text)


def _arguments(argv: Sequence[str] | None = None) -> argparse.Namespace:
    """Read the template, the destination and the option that names the one draft this compiler writes."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument(OPTION, action='store_true', required=True,
                        help='Author the ordered draft with the state table. tools/build_model.sh builds the workbook from it.')
    return parser.parse_args(argv)


def main() -> None:
    """Compile a plan for the workbook packager."""
    options = _arguments()
    template_sha256 = plan_digest(options.source)
    wb=load_workbook(options.source,data_only=False)
    if any(s in wb.sheetnames for s in MODULES): raise SystemExit('Use the pre-phase-1 horizon workbook as the build baseline.')
    m=sys.modules[__name__]
    inputs(wb, with_single_filing_profile=True, with_irmaa_history=True, with_state_filing=True, with_ordered_inputs=True)
    cash_ledger()
    roth()
    projection(wb)
    reporting()
    risk_cleanup.configure(m, wb)
    reconciliation()
    tax_policy.configure(m, wb, with_single_filing_profile=True, with_multi_state_policy=True, with_state_table=True)
    tax_policy.configure_workbook_state_policy(put, with_single_filing_profile=True, with_multi_state_policy=True,
                                              with_state_filing=True, with_state_catalog=True)
    put('Tax_Tables', WORKBOOK_FILING_SCHEMA_LABEL_CELL, WORKBOOK_FILING_SCHEMA_LABEL, 'note')
    put('Tax_Tables', WORKBOOK_FILING_SCHEMA_CELL, state_filing.FILING_SCHEMA, 'note')
    published_tax.configure(m)
    roth_contributions.configure(m)
    # The workbook admits several taxing states, so the state columns are named for no one state.
    put('Projection', 'AS4', 'State taxable income', 'header')
    put('Projection', 'AT4', 'State income tax', 'header')
    healthcare.configure(m, with_single_filing_profile=True, with_irmaa_history=True)
    targeting.configure(m)
    for address, value in example_asset_cells().items():
        put('Asset_Allocation', address, value)
    put('Asset_Allocation','A22','Market risk uses these correlations. Keep the diagonal at 1.00 and matching values on either side equal.')
    put('Asset_Allocation','A91','The early-loss tests apply to stocks. Other assets keep their assumed returns.')
    put('Summary','B5','=COUNTIF(Inputs!$H$8:$H$69,"VARIES")+COUNTIF(Inputs!$H$86:$H$98,"VARIES")+COUNTIF(Inputs!$H$101:$H$124,"VARIES")+COUNTIF(Inputs!$H$126:$H$128,"VARIES")')
    put('Summary','A41','Marketplace MAGI as % of poverty guideline')
    rr='MAX(2,Inputs!$B$10-Inputs!$B$8+1)'
    guard=f'AND(Inputs!$B$70>={rr},Inputs!$B$101=1,INDEX(Healthcare!$O$5:$O$130,MIN(126,{rr}))>0)'
    put('Summary','B41',f'=IF({guard},INDEX(Healthcare!$AD$5:$AD$130,{rr}),"")')
    put('Summary','C41','Shown for the first retirement year when an eligible Marketplace quote is modeled.')
    put('Summary','C38','Federal income tax and any modeled state income tax, payroll taxes, and any applicable AMT or investment income tax.')
    put('Summary','C40','Tax liability from the first year without modeled wages.')
    put('Summary','A44','HEALTHCARE AT RETIREMENT','band')
    for r, title, col in [(45,'Gross annual healthcare','P'),(46,'Marketplace premium credit','R'),(47,'Net annual healthcare','S')]:
        put('Summary',f'A{r}',title,'label')
        put('Summary',f'B{r}',f'=IF(Inputs!$B$70>={rr},INDEX(Healthcare!${col}$5:${col}$130,{rr}),"")','summary_money')
    put('Summary','C47','After Marketplace credit, before HSA reimbursement. See Healthcare for coverage by person.','note')
    put('Income_Targeting','C38','Counts sweep rows that fully fund the requested conversion.','note')
    put('Income_Targeting','C39','Counts requests limited by cash, balances or the withdrawal policy.','note')
    guidance(wb['README'])
    for row in investment_results.RETIRED_ROWS:
        for cell in wb['Inputs'][row]:
            if cell.value is not None or cell.coordinate in cells['Inputs']:
                put('Inputs', cell.coordinate, '')
    dashboard.configure(put)
    plan_report.move_metrics(wb['Summary'], cells['Summary'], styles['Summary'], put)
    plan_report.configure(put, with_single_filing_profile=True, with_state_filing=True)
    risk_presentation.configure(put, plan_report.display_dollars, plan_report.price_index_at,
                                plan_report.FUTURE_VIEW)
    plan_report.configure_policy_scope(put, with_single_filing_profile=True, with_multi_state_policy=True,
                                       with_state_filing=True, with_state_catalog=True)
    def is_tax_formula(address):
        value = cells['Tax_Tables'].get(address, wb['Tax_Tables'][address].value)
        return isinstance(value, str) and value.startswith('=')
    risk_workbook.configure_freshness(put, is_tax_formula=is_tax_formula)
    native_risk.configure(m, wb, with_state_policy=True, with_single_native_profile=True, with_irmaa_history=True,
                          with_state_filing_runtime=True, with_state_catalog=True)
    plan_report.configure_index(put)
    input_record.configure(put, with_single_filing_profile=True, with_state_filing=True, with_state_catalog=True,
                           with_ordered_inputs=True)
    workbook_guide.configure(put, with_state_filing=True, with_state_catalog=True)
    workbook_layout.write_scenarios(put)
    put('Inputs', 'D136', 'TX')
    put('Inputs', 'G128', 'California only. Other states ignore this amount.')
    put('Inputs', 'D137', 'Single')
    put('Inputs', 'D11', 1)
    input_order.configure(put, cells['Inputs'], lambda address: wb['Inputs'][address].value,
                          ready=plan_notices.ready(), beside=plan_notices.beside())
    for address, value in cells['Market_Paths'].items():
        if isinstance(value, str) and 'ISFORMULA(Inputs!' in value:
            put('Market_Paths', address, input_order.visible_rows(input_order.entry_checks(value)))
    for sheet in ('Market_Paths', 'Summary', 'Asset_Allocation', 'Risk_Settings'):
        for address, value in cells[sheet].items():
            if isinstance(value, str) and (visible := input_order.editor_instructions(value)) != value:
                put(sheet, address, visible)
    for address, text in input_order.START_HERE.items():
        put('README', address, text)
    put('Summary', f'B{input_record.SECOND_ROW + 5}',
        'Input amounts use opening-year prices. See Plan Inputs for detailed healthcare settings.')
    put('Asset_Allocation', 'A2', 'Review the assumptions and choose both investment profiles on Plan Inputs.')
    put('Tax_Tables', 'D68', 'Filing profile on Plan Inputs sets household size. See rows 213–215. Alaska and Hawaii are higher.')
    put('Tax_Tables', 'D76', 'Qualified dividends, including reinvested amounts, count for NIIT. '
        'Change their yields on Asset_Allocation, column E.')
    order = workbook_layout.sheet_order(
        [s for s in wb.sheetnames if s not in risk_cleanup.LEGACY_SHEETS] + MODULES + [input_order.SHEET],
    )
    # A missing table cell reads as 0, so a state priced from it would be taxed at 0.
    state_tax_table.require(cells)
    if plan_digest(options.source) != template_sha256:
        raise ValueError('The workbook template changed while the plan was compiling.')
    numbers = write_plan(options.output, {'order': order, 'cells': cells, 'styles': styles, 'shared': shared,
                                          'native_names': getattr(m, 'native_names', {})}, template_sha256)
    print(numbers.report(), flush=True)
    print('Authored cells by module:',{s:len(c) for s,c in cells.items()})

if __name__=='__main__': main()
