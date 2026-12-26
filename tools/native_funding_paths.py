"""Head the three saved funding paths and present them."""
from types import ModuleType

from openpyxl.utils.cell import get_column_letter as L
from risk_engine.market_layout import (
    ANNUAL_CAPACITY, FIRST_CAPTURE_ROW as FIRST_ROW, FUNDING_ANNUAL_FIRST, FUNDING_CLOSING_OFFSET,
    FUNDING_RECORD_COLUMN as SIGNATURE_COLUMN, FUNDING_YEAR_WIDTH, funding_paths,
)

TRIAL='Risk_Trials'
SHEET='Funding_Paths'
DATA_SHEET='Funding_Path_Data'
TITLE_ROW=1
HEADER_ROW=6
LAST_ROW=FIRST_ROW+2

# Each field of a year: its label, its place in the year and its unit. Unit distinguishes a
# calculation index from money that follows Summary's display setting. The engine writes the values.
FIELDS=funding_paths.FIELDS
FIELD_COUNT=len(FIELDS)
assert FIELD_COUNT == FUNDING_YEAR_WIDTH and FIELDS[FUNDING_CLOSING_OFFSET][0] == 'Total closing portfolio'
LAST_COLUMN=SIGNATURE_COLUMN-1
SIGNATURE=L(SIGNATURE_COLUMN)


def configure(m: ModuleType) -> None:
    """Author the headers and names of the saved paths, then their presentation."""
    put=lambda a,v,s='money':m.put(DATA_SHEET,a,v,s)
    put(f'A{TITLE_ROW}','Complete low, median and high funding paths','detail_title')
    put(f'A{TITLE_ROW+1}','The runner captures the full annual ledger for three ranked fixed-spending paths. Read Funding_Paths for a compact table.','report_caption')
    # The stored rows stay when the plan changes, so the sheet says of which batch they are, in the words of Risk Results.
    put(f'A{TITLE_ROW+2}',"='Risk Results'!$B$3",'report_caption')
    put(f'A{HEADER_ROW}','Trial','header')
    put(f'B{HEADER_ROW}','Assumptions used','header')
    put(f'C{HEADER_ROW}','Calculation valid','header')
    for elapsed in range(ANNUAL_CAPACITY):
        for offset,(label,_,_) in enumerate(FIELDS):
            column=L(FUNDING_ANNUAL_FIRST+elapsed*FIELD_COUNT+offset)
            put(f'{column}{HEADER_ROW}',f'Year {elapsed}: {label}','header')
    put(f'{SIGNATURE}{HEADER_ROW}','Assumptions after capture','header')
    m.native_names[TRIAL].update({
        'RiskPathResults':f"'{DATA_SHEET}'!$B${FIRST_ROW}:${SIGNATURE}${LAST_ROW}",
        'RiskPathTrials':f"'{DATA_SHEET}'!$A${FIRST_ROW}:$A${LAST_ROW}",
    })
    _presentation(m)
    m.MODULES.extend((SHEET,DATA_SHEET))


def _presentation(m: ModuleType) -> None:
    """Show the three saved paths in the Summary's dollar view."""
    put=lambda a,v,s='report_money':m.put(SHEET,a,v,s)
    put('A1','Funding in three complete market paths','detail_title')
    # While the batch is not current, the line says what Risk Results says of it or of the plan.
    put('A2','=IF(Risk_Data!$Z$1="current",IF(Summary!$K$18="Future dollars","Future dollars","Today’s dollars")&" from Summary. '
        "Each path keeps its own annual prices.\",'Risk Results'!$B$3)",'report_caption')
    put('A3','Low, median and high are actual fixed-spending paths ranked by ending balance. Opening balances have no annual income or costs.','report_caption')
    put('AS1','Back to Summary','report_link')
    put('AS2','Open the saved market trials','report_link')
    for column,label in enumerate(('Path','Trial',*(label for label,_,_ in FIELDS)),1):
        put(f'{L(column)}5',label,'header')
    source=f'{DATA_SHEET}!$D${FIRST_ROW}:${L(LAST_COLUMN)}${LAST_ROW}'
    n='Inputs!$B$70'
    for row in range(6,6+3*ANNUAL_CAPACITY):
        offset=row-6
        case=f'1+INT({offset}/{n})'
        period=f'MOD({offset},{n})'
        on=f'AND(Risk_Data!$Z$1="current",{offset}<3*{n})'
        put(f'A{row}',f'=IF({on},CHOOSE({case},"Low","Median","High"),"")','label')
        put(f'B{row}',f'=IF({on},INDEX({DATA_SHEET}!$A${FIRST_ROW}:$A${LAST_ROW},{case}),"")','whole')
        price=f'INDEX({source},{case},({period})*{FIELD_COUNT}+3)'
        for field,(_,_,unit) in enumerate(FIELDS,1):
            value=f'INDEX({source},{case},({period})*{FIELD_COUNT}+{field})'
            if unit=='money':value=f'({value})/IF(Summary!$K$18="Future dollars",1,{price})'
            put(f'{L(field+2)}{row}',f'=IF({on},{value},"")',
                'whole' if unit in ('year','age') else 'decimal' if unit=='index' else 'report_money')
