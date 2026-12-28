"""Head the three saved funding paths."""
from types import ModuleType

from openpyxl.utils.cell import get_column_letter as L
from risk_engine.market_layout import (
    ANNUAL_CAPACITY, FIRST_CAPTURE_ROW as FIRST_ROW, FUNDING_ANNUAL_FIRST, FUNDING_CLOSING_OFFSET,
    FUNDING_RECORD_COLUMN as SIGNATURE_COLUMN, FUNDING_YEAR_WIDTH, funding_paths,
)

TRIAL='Risk_Trials'
DATA_SHEET='Funding_Path_Data'
TITLE_ROW=1
HEADER_ROW=6
LAST_ROW=FIRST_ROW+2

# Each field of a year: its label, its place in the year and its unit. Unit distinguishes a
# calculation index from money that follows Summary's display setting. The engine writes the values.
FIELDS=funding_paths.FIELDS
FIELD_COUNT=len(FIELDS)
assert FIELD_COUNT == FUNDING_YEAR_WIDTH and FIELDS[FUNDING_CLOSING_OFFSET][0] == 'Total closing portfolio'
SIGNATURE=L(SIGNATURE_COLUMN)


def configure(m: ModuleType) -> None:
    """Author the headers and names of the saved paths."""
    put=lambda a,v,s='money':m.put(DATA_SHEET,a,v,s)
    put(f'A{TITLE_ROW}','Complete low, median and high funding paths','detail_title')
    put(f'A{TITLE_ROW+1}','The runner captures the full annual ledger for three ranked fixed-spending paths.','report_caption')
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
    m.MODULES.append(DATA_SHEET)
