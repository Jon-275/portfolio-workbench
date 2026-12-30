"""Author the frame of Risk_Data: its titles, headers, number formats and the saved-assumption check."""

from collections.abc import Callable, Iterator

from risk_presentation import DATA_SHEET
from risk_engine import __version__
import investment_results
from risk_engine.scenario import (
    ASSET_ROWS, CACHED_INPUT_ROWS, CORRELATION_HEADER_ROW, CORRELATION_ROWS, HSA_RETURN_ROWS,
    ONE_TIME_EXPENSE_ROWS, RISK_CONTROL_ROWS, RISK_RETURN_BASIS_ROW, RISK_STRESS_ROWS,
    SCENARIO_INPUT_ROWS, TAX_TABLE_LAST_ROW, asset_profile_start,
)

SHEET = DATA_SHEET
SCHEMA = 'retirement-risk-workbook-v4'
STATUS = 'Z1'
SCHEMA_CELL = 'Z2'
ENGINE_CELL = 'Z4'
_FUNDING_KEYS = (
    'unpaid_spending_real', 'unpaid_tax_real', 'required_spending_real', 'tax_due_real',
    'income_available_real', 'income_used_real', 'hsa_used_real', 'hsa_eligible_expense_real',
    'brokerage_available_real', 'brokerage_draw_real', 'traditional_available_real',
    'traditional_draw_real', 'roth_available_real', 'roth_draw_real',
)
_FUNDING_COLUMNS = (
    'AJ', 'AK', 'AL', 'AM', 'AN', 'AO', 'AP', 'AQ', 'AR', 'AS', 'AT', 'AU', 'AV', 'AW',
)


def _manifest() -> Iterator[tuple[str, str, bool]]:
    """Source references the saved-assumption check compares, each as (label, reference, compared as a number)."""
    yield 'Active scenario', 'Inputs!$B$4', False
    yield 'Wage growth definition', 'Inputs!$A$13', False
    for row in SCENARIO_INPUT_ROWS:
        yield (f'Selected scenario, row {row}',
               f'INDEX(Inputs!$D{row}:$F{row},1,Inputs!$B$4)', False)
    for row in (*SCENARIO_INPUT_ROWS, *CACHED_INPUT_ROWS, 84, *range(130, 134), *HSA_RETURN_ROWS):
        if row in investment_results.CELLS:
            yield investment_results.LABELS[row], investment_results.reference(row), row <= 129
        else:
            yield f'Effective input B{row}', f'Inputs!$B${row}', row <= 129 and row != 84
    for row in (*ONE_TIME_EXPENSE_ROWS, ONE_TIME_EXPENSE_ROWS.stop):
        for col in 'BC':
            yield f'One-time expense {col}{row}', f'Inputs!${col}${row}', False

    for rows, columns in ((ASSET_ROWS, 'ABCDE'),
                          ((CORRELATION_HEADER_ROW, *CORRELATION_ROWS), 'ABCDEF')):
        for row in rows:
            for col in columns:
                yield f'Asset_Allocation!{col}{row}', f'Asset_Allocation!${col}${row}', False
    first_profile = asset_profile_start(1)
    last_profile = asset_profile_start(3) + len(ASSET_ROWS) - 1
    stride = asset_profile_start(2) - first_profile
    for input_row, stage in ((15, 'Working'), (16, 'Retirement')):
        for offset in range(len(ASSET_ROWS)):
            for col in 'ABCDE':
                reference = (f'INDEX(Asset_Allocation!${col}${first_profile}:'
                             f'${col}${last_profile},'
                             f'{offset + 1}+{stride}*(Inputs!$B${input_row}-1),1)')
                yield f'{stage} investment mix, asset {offset + 1}, column {col}', reference, False

    for row in (*RISK_CONTROL_ROWS, RISK_RETURN_BASIS_ROW, *RISK_STRESS_ROWS):
        yield f'Risk_Settings!B{row}', f'Risk_Settings!$B${row}', False
    for row in range(1, TAX_TABLE_LAST_ROW + 1):
        for col in 'ABCDEFGH':
            yield f'Tax_Tables!{col}{row}', f'Tax_Tables!${col}${row}', False


_MANIFEST = tuple(_manifest())
_FIRST_CHECK_ROW = 2
_LAST_CHECK_ROW = _FIRST_CHECK_ROW + len(_MANIFEST) - 1


def configure_freshness(put: Callable[..., None], *, is_tax_formula: Callable[[str], bool] | None = None) -> None:
    """Author the visible snapshot audit and the status used by Summary formulas."""
    for address, text, style in (
        ('A1', 'Saved market balances', 'detail_title'),
        ('A2', 'Balances use opening-year dollars from the saved run. See Risk Results for the active dollar view.', 'report_caption'),
        ('A3', 'Back to risk results', 'report_link'),
        ('D3', 'Open early-loss tests', 'report_link'),
        ('F3', 'Open saved inputs', 'report_link'),
        ('H3', 'Open funding examples', 'report_link'),
        ('K1', 'Saved early-loss tests', 'detail_title'),
        ('AF1', 'Saved funding examples', 'detail_title'),
        ('BA1', 'Run field', 'header'),
        ('BB1', 'Saved value', 'header'),
    ):
        put(SHEET, address, text, style)
    for columns, labels in (
        ('ABCDEFGHI', ('Year', 'Age', 'Base balance', 'Fixed 10th percentile', 'Fixed median',
                       'Fixed 90th percentile', 'Flexible 10th percentile', 'Flexible median',
                       'Flexible 90th percentile')),
        ('KLMNO', ('Stock return', 'Fixed shortfall age', 'Fixed unpaid costs',
                   'Flexible shortfall age', 'Flexible unpaid costs')),
        (('AF', 'AG', 'AH', 'AI', *_FUNDING_COLUMNS, 'AX'),
         ('Path', 'Ending balance', 'Shortfall age', 'Total unpaid',
          *(key.removesuffix('_real').replace('_', ' ').capitalize() for key in _FUNDING_KEYS), 'Trial')),
    ):
        for column, label in zip(columns, labels, strict=True):
            put(SHEET, f'{column}4', label, 'header')
    for columns, first, last in (
        (dict.fromkeys('ABCDEFGHI', 'report_money') | {'A': 'whole', 'B': 'whole'}, 5, 130),
        ({'K': 'report_percent', 'L': 'whole', 'M': 'report_money', 'N': 'whole', 'O': 'report_money'}, 5, 17),
        (dict.fromkeys(('AG', 'AI', *_FUNDING_COLUMNS), 'report_money') | {'AH': 'whole', 'AX': 'whole'}, 5, 7),
    ):
        for row in range(first, last + 1):
            for column, style in columns.items():
                put(SHEET, f'{column}{row}', '', style)
    for row, label in enumerate((
        'Run date', 'Scenario', 'End age', 'Trials', 'Seed', 'Engine version',
        'Fixed success rate', 'Flexible success rate', 'Runs with cuts', 'Median years with cuts',
        'Spending cut trigger', 'Cut of flexible budget', 'Flexible share', 'Opening year',
        'Market variation multiplier', 'Early-loss years', 'Median first shortfall age',
        'Source checksum', 'Input checksum',
    ), 2):
        put(SHEET, f'BA{row}', label, 'report_caption')
    put(SHEET, SCHEMA_CELL, SCHEMA)
    put(SHEET, ENGINE_CELL, __version__)
    for column, title in zip(('AA', 'AB', 'AC', 'AD'),
                             ('Assumption checked', 'Current value', 'Value used in run', 'Matches')):
        put(SHEET, f'{column}1', title, 'report_table_head')
    for row, (label, ref, derived) in enumerate(_MANIFEST, _FIRST_CHECK_ROW):
        current, saved = f'AB{row}', f'AC{row}'
        if is_tax_formula is not None and label.startswith('Tax_Tables!'):
            derived = is_tax_formula(label.split('!', 1)[1])
        numeric = (f'ABS({current}-{saved})<=MAX(0.0000001,'
                   f'0.000000000002*MAX(ABS({current}),ABS({saved})))'
                   if derived else f'{current}={saved}')
        put(SHEET, f'AA{row}', label)
        put(SHEET, current, f'=IF(ISBLANK({ref}),"",{ref})')
        put(SHEET, saved, '')
        put(SHEET, f'AD{row}', f'=IFERROR(IF({current}="",--({saved}=""),'
            f'IF(ISNUMBER({current}),--AND(ISNUMBER({saved}),{numeric}),'
            f'--AND(ISTEXT({current}),ISTEXT({saved}),EXACT({current},{saved})))),0)')
    valid = (f'AND($Z$2=$Z$3,$Z$4=$BB$7,Report_Data!$Q$2>=2,'
             f'COUNTIF($AD$2:$AD${_LAST_CHECK_ROW},1)={len(_MANIFEST)},'
             f'ISNUMBER($BB$5),$BB$5>=1,COUNT($BB$8:$BB$9)=2)')
    put(SHEET, STATUS,
        f'=IF($Z$3="","missing",IF(IFERROR({valid},FALSE),"current","stale"))')
