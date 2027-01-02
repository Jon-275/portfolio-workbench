"""Lay out the printable record of the assumptions used by the active scenario."""

from collections.abc import Callable

from openpyxl.formula.tokenizer import Tokenizer

import fund_layout
import plan_notices
import state_tax_table
from filing_profile import PROFILE_ROW
from plan_report import opening_filing_label
from risk_presentation import short_scenario_name
from state_policy import WORKBOOK_JURISDICTION_ROW

FIRST_ROW = 129
SECOND_ROW = 161
# The funds of the plan, at the foot of the first page.
FUNDS_ROW = 158
LAST_ROW = 192
# The last lines of the last page: what the figures of the report are, and what they leave out.
READING_ROW = 189
READING = (
    ('Withdrawals', 'Before tax. The year’s taxes are paid from income and withdrawals.'),
    ('Returns', 'The base plan earns your investment mix’s expected return every year, after the yearly fee and before inflation.'),
    ('Not included', 'Local, property and sales taxes, moves between states, life insurance and changes in state law. The plan never '
                     'takes a taxed HSA withdrawal to cover a shortfall. The model guide has the full list.'),
)
PAGE_BREAKS = (FIRST_ROW - 1, SECOND_ROW - 1)
FIRST_HEADERS = FIRST_ROW + 7
SECOND_HEADERS = SECOND_ROW + 7
SINGLE_FILING = 'EXACT($B$137,"Single")'
JOINT_PROFILE_VALUES = {'E138', 'E141', 'I154', 'I155', 'I156', 'E178', 'I179', 'I180', 'E181'}
# The last line of the second page. Three cells of the notice row of Inputs say when required withdrawals start and why.
START_AGE_LINE = SECOND_HEADERS + 13
_BIRTH, _START, _BASIS = (f'{column}{plan_notices.START_AGE_NOTICE}' for column in 'DFG')
STARTS = (f'IF({_START}="","",IF(B130-{_BIRTH}>={_START},"Already started","Age "&{_START}'
          f'&IF({_BASIS}="{plan_notices.PROVISIONAL}"," (estimate)",IF({_BASIS}="{plan_notices.HYPOTHETICAL}"," (entered)",""))))')
# A benefit is printed as it is entered, so its label says when it is the one for full retirement age. COUNTIF passes
# over an error in the row.
YOUR_BENEFIT = '=IF(COUNTIF(B148,2)=1,"Your full retirement benefit","Your annual Social Security")'
SPOUSE_BENEFIT = '=IF(COUNTIF(B149,2)=1,"Spouse’s full retirement benefit","Spouse’s Social Security")'
EACH_PAGE = (
    (FIRST_HEADERS, 'Timeline and income', 'Savings and investments', (
        ('Current age', 8, 'row', 'Taxable account balance', 25, 'money'),
        ('Spouse’s current age', 9, 'row', 'Traditional account balance', 26, 'money'),
        ('Retirement age', 10, 'row', 'Roth balance', 27, 'money'),
        ('Last age shown', 53, 'row', 'Health savings balance', 31, 'money'),
        ('Number of wage earners', 11, 'row', 'Annual 401(k) contributions', 32, 'money'),
        ('Annual household pay', 12, 'money', 'Annual employer contributions', 33, 'money'),
        ('Annual pay increase¹', 13, 'percent', 'Annual health savings contribution', 34, 'money'),
        ('Annual inflation', 14, 'percent', 'Annual Roth IRA savings goal', 35, 'money'),
        (YOUR_BENEFIT, 44, 'money', 'Mix for working years', 15, 'row'),
        ('Your Social Security claim age', 45, 'row', 'Mix for retirement', 16, 'row'),
        ('Other taxable income', 52, 'money', 'Adviser or account fee²', 131, 'percent'),
        ('Tax-exempt interest', 46, 'money', 'Savings benchmark withdrawal rate', 41, 'percent'),
    )),
    (SECOND_HEADERS, 'Spending and healthcare', 'Account and tax choices', (
        ('Annual spending now', 36, 'money', 'Opening Roth type', 'IF(B28=1,"Roth IRA","Workplace Roth")', 'body'),
        ('Annual retirement spending', 37, 'money', 'Roth IRA funds available today', 'IF(B28=1,B30,"")', 'money'),
        ('Annual fixed mortgage payment', 38, 'money', 'Withdrawal order', 'IF(B48=1,"Taxable first","Tax target")', 'body'),
        ('Final mortgage payment year', 'IF(B39>0,B39,"")', 'row', 'Annual Roth conversion', 47, 'money'),
        ('Mortgage months in final year', 'IF(B39>0,B40,"")', 'row', 'Last age for conversions', 'IF(B47>0,B50,"")', 'row'),
        ('Healthcare approach', 'IF(B101=1,"By person","Budget")', 'body', 'Traditional account owner', 'IF(B97=1,"You","Spouse")', 'body'),
        ('Annual healthcare before Medicare', 'IF(B101=0,B42,"")', 'money', 'Taxable account cost basis', 51, 'money'),
        ('Annual healthcare with Medicare', 'IF(B101=0,B43,"")', 'money', 'Cash share of other income', 86, 'percent'),
        ('Your Medicare start age', 'IF(B101=1,IF(B104=126,"None",B104),"")', 'row', 'Cash share of tax-exempt interest', 89, 'percent'),
        ('Spouse’s Medicare start age', 'IF(B101=1,IF(B105=126,"None",B105),"")', 'row', 'Traditional balance tax estimate', 61, 'percent'),
        ('Long-term care start age', 'IF(B58=999,"",B58)', 'row', 'Survivor’s Social Security share', 'IF(B54=999,"",INDEX(D55:F55,1,B4))', 'percent'),
        ('Annual long-term care cost', 'IF(B58=999,"",B59)', 'money', 'Age at first death', 'IF(B54=999,"",B54)', 'row'),
        (SPOUSE_BENEFIT, 'IF(B146=0,"None",TEXT(B146,"$#,##0")&IF(B149=2,", from age "," at age ")&B147)', 'body', 'Required withdrawals start', STARTS, 'body'),
    )),
)


def _on_inputs(expression: str) -> str:
    """Point every unqualified cell reference in ``expression`` at Inputs."""
    formula = Tokenizer('=' + expression)
    for token in formula.items:
        if token.type == 'OPERAND' and token.subtype == 'RANGE' and '!' not in token.value:
            token.value = 'Inputs!' + token.value
    return formula.render()


def configure(put: Callable[[str, str, str, str], None], *, with_single_filing_profile: bool = False,
              with_state_filing: bool = False, with_state_catalog: bool = False,
              with_ordered_inputs: bool = False) -> None:
    """Author the two printable input decision pages."""
    def display(address: str, value: str, style: str = 'report_body') -> None:
        """Write a cell to the printed summary."""
        put('Summary', address, value, style)

    valid = 'IF(ISNUMBER(B4),AND(B4>=1,B4<=3,B4=INT(B4)),FALSE())'
    scenario = short_scenario_name('B7')

    def display_field(label_col: str, value_col: str, row: int, label: str, source: str, style: str) -> None:
        """Write a decision record entry and omit joint-plan fields for Single."""
        address = f'{value_col}{row}'
        worded = label[1:] if label.startswith('=') else f'"{label}"'
        if label.startswith('='):
            label = _on_inputs(worded)
        if with_single_filing_profile or with_state_filing:
            if address in JOINT_PROFILE_VALUES:
                label = _on_inputs(f'IF({valid},IF({SINGLE_FILING},"",{worded}),{worded})')
                source = f'IF({SINGLE_FILING},"",{source})'
            elif label == 'Traditional account owner':
                source = 'IF(B97=1,"You",IF(' + SINGLE_FILING + ',"","Spouse"))'
        display(f'{label_col}{row}', label, 'report_caption_gutter' if label_col == 'F' else 'report_caption')
        display(address, _on_inputs(f'IF({valid},{source},"")'), 'report_' + style)

    if with_state_filing:
        filing = opening_filing_label(f'B{PROFILE_ROW}')
        jurisdiction = f'B{WORKBOOK_JURISDICTION_ROW}'
        admitted = ['CA', 'FL', *(['TX'] if with_state_catalog else [])]
        admitted_state = 'OR(' + ','.join(f'EXACT({jurisdiction},"{state}")' for state in admitted) + ')'
        if with_state_catalog:
            # The plain engine admits every state the shared table lists, as the input check does.
            admitted_state = state_tax_table.admitted(jurisdiction)
        state = f'IF({admitted_state},{state_tax_table.selected("State name")},"")'
        context = (f'IF(AND({valid},{filing}<>"",{state}<>""),'
                   f'"Opening year "&B130&" • "&{filing}&" • "&{state},'
                   '"Review filing and state on Inputs.")')
    else:
        profile = f'&IF({SINGLE_FILING},"   •   Single filer (diagnostic)","")' if with_single_filing_profile else ''
        context = f'IF({valid},"Opening year "&B130&"   •   "&{scenario}{profile},"Choose a scenario on Inputs.")'
    for start, kicker, title in (
        (FIRST_ROW, '5 / Input decisions', 'Input decisions'),
        (SECOND_ROW, '6 / Spending decisions', 'Spending and account decisions'),
    ):
        display(f'B{start}', _on_inputs(f'IF({valid},"{kicker}   •   "&{scenario},"{kicker}")'), 'report_kicker')
        display(f'B{start + 1}', title, 'report_title')
        display(f'B{start + 3}', _on_inputs(context), 'report_caption')
    display(f'B{FIRST_ROW + 5}', 'These are your input amounts. Dollars use the opening year’s prices.', 'report_caption')
    display(f'B{SECOND_ROW + 5}', 'Input amounts use opening-year prices. See Inputs for detailed healthcare settings.', 'report_caption')
    for row, left, right, entries in EACH_PAGE:
        display(f'B{row}', left, 'report_section')
        display(f'F{row}', right, 'report_section_gutter')
        for index, pair in enumerate(entries, row + 1):
            for label_col, value_col, (label, source, style) in (
                ('B', 'E', pair[:3]), ('F', 'I', pair[3:]),
            ):
                if isinstance(source, int):
                    if source >= 130:
                        source = f'B{source}'
                    else:
                        selected = f'INDEX(D{source}:F{source},1,B4)'
                        missing = f'{selected}=""' if with_ordered_inputs else f'ISBLANK({selected})'
                        source = f'IF({missing},"",B{source})'
                display_field(label_col, value_col, index, label, source, style)
    mixes = [f'"{number}: "&{fund_layout.ASSET_SHEET}!{cell}' for number, cell in enumerate(fund_layout.MIX_NAME_CELLS, 1)]
    display(f'B{FIRST_ROW + 21}', '="My mixes   "&' + '&"   •   "&'.join(mixes), 'report_caption')
    display(f'B{FIRST_ROW + 22}', '¹ Includes inflation.  ² The fee applies to all scenarios.', 'report_caption')
    display(f'B{FIRST_ROW + 24}','Roth account access','report_section')
    access=(
        ('Your IRA first tax year','IF(B29>0,B29,"Unknown")',
         'Spouse’s IRA first tax year','IF(B92>0,B92,"Unknown")'),
        ('Your workplace Roth first year','IF(B28=2,IF(B93>0,B93,"Unknown"),"Not used")',
         'Spouse’s workplace Roth first year','IF(B28=2,IF(B94>0,B94,"Unknown"),"Not used")'),
        ('Your first workplace withdrawal age','IF(B28=2,IF(B95=126,"Access unconfirmed",B95),"Not used")',
         'Spouse’s first workplace withdrawal age','IF(B28=2,IF(B96=126,"Access unconfirmed",B96),"Not used")'),
    )
    for row,entries in enumerate(access,FIRST_ROW+25):
        for label_column,value_column,label,formula in (
            ('B','E',*entries[:2]),('F','I',*entries[2:])):
            display_field(label_column, value_column, row, label, formula, 'body')
    display(f'B{FUNDS_ROW}', 'Funds in this plan', 'report_section')
    display(f'B{FUNDS_ROW + 1}', f'={fund_layout.printed_funds()}', 'report_caption')
    display(f'B{FUNDS_ROW + 2}', 'After each fund: its return after the fund fee, its volatility and any figure to note.', 'report_caption')
    display(f'B{SECOND_ROW + 21}', 'One-time expenses for all scenarios', 'report_section')
    for index, source in enumerate(range(75, 83)):
        row = SECOND_ROW + 23 + index % 4
        col = 'B' if index < 4 else 'F'
        no_costs = 'IF(COUNT(B75:B82)=0,"None entered","")' if index == 0 else '""'
        display(f'{col}{row}', _on_inputs(
            f'IF(N(B{source})>0,"Year "&TEXT(B{source},"0")&"    "&TEXT(C{source},"$#,##0"),{no_costs})'
        ))


    display(f'B{READING_ROW}', 'How to read these results', 'report_section')
    for row, (label, text) in enumerate(READING, READING_ROW + 1):
        display(f'B{row}', label, 'report_caption')
        display(f'D{row}', text, 'report_caption')


def merges():
    ranges = [f'B{row}:I{row}' for row in (
        FIRST_ROW,FIRST_ROW+1,FIRST_ROW+3,FIRST_ROW+5,FIRST_ROW+21,FIRST_ROW+22,FIRST_ROW+24,FUNDS_ROW,FUNDS_ROW+1,FUNDS_ROW+2,
        SECOND_ROW,SECOND_ROW+1,SECOND_ROW+3,SECOND_ROW+5,SECOND_ROW+21,READING_ROW)]
    for row, _, _, entries in EACH_PAGE:
        ranges += [f'B{row}:E{row}', f'F{row}:I{row}']
        for i in range(row + 1, row + len(entries) + 1):
            ranges += [f'B{i}:D{i}', f'F{i}:H{i}']
    for row in range(SECOND_ROW+23, SECOND_ROW+27):
        ranges += [f'B{row}:E{row}', f'F{row}:I{row}']
    for row in range(FIRST_ROW+25,FIRST_ROW+28):ranges += [f'B{row}:D{row}',f'F{row}:H{row}']
    for row in range(READING_ROW + 1, LAST_ROW + 1):
        ranges += [f'B{row}:C{row}', f'D{row}:I{row}']
    return ranges
