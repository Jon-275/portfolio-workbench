"""The Roth conversion comparison: its settings, the selected year's figures and the detail grid's frame.

The engine prices the comparison. This module authors what the reader sees around its output: the three
settings, the figures of the selected plan year, the labels, and the headers of ``Conversion Detail``.
The cells the engine or the build fills are authored blank, with the number format they keep.
"""

from types import ModuleType

from openpyxl.utils.cell import get_column_letter as col_letter

import healthcare

VIEW = 'Income_Targeting'
DETAIL = 'Conversion Detail'
FIRST_TRIAL = 5
LAST_TRIAL = 55
BASE_INDEX = '$B$6'
HEALTH_READY = f'OR({",".join(f'$F$5="{status}"' for status in healthcare.READY)})'
# The styles of the detail rows the engine writes: text in C, ratios in F and U, money elsewhere.
DETAIL_STYLES = {**dict.fromkeys('ABCDEFGHIJKLMNOPQRSTUV', 'money'), 'C': 'label', 'F': 'percent_active',
                 'U': 'percent_active'}


def _index(sheet: str, col: str, prior: bool = False, selector: str = BASE_INDEX) -> str:
    """Select the current or opening-year observation without volatile lookups."""
    position = f'MAX(1,{selector}-1)' if prior else f'MAX(1,{selector})'
    return f'INDEX({sheet}!${col}$5:${col}$130,{position})'


def summary() -> dict[str, str]:
    """How each summary cell reads the engine's comparison, written in rows 57 to 59 below the detail grid.

    Each amount is read only when it is a number: Excel would turn an unguarded blank reference into zero.
    The build shows these cells only while the comparison is current (``conversion_layout``).
    """
    def numeric(col: str, row: int) -> str:
        """Read one cell of the engine's rows, blank unless it holds a number."""
        source = f"'{DETAIL}'!${col}${row}"
        return f'IF(ISNUMBER({source}),{source},"")'

    formulas = {f'{col}{row}': numeric(source, 59)
                for col, letters in zip('BCD', ('ABCDEF', 'GHIJKL', 'MNOPQR'), strict=True)
                for row, source in enumerate(letters, 24)}
    for cell, letter in (('B34', 'D'), ('B35', 'E'), ('B37', 'F')):
        formulas[cell] = numeric(letter, 58)
    code = f"'{DETAIL}'!$H$58"
    result = f"'{DETAIL}'!$C$57"
    formulas['C31'] = (f'IF({code}=1,"",IF({code}=2,"Enter a nonnegative amount",'
                       f'IF({code}=3,"B21 exceeds $1 trillion",IF({code}=4,{result},"Check comparison"))))')
    return formulas


def detail_headers() -> list[str]:
    """Return the Conversion Detail row 4 headers; column P is the selected state's income tax."""
    return [
        'Requested conversion','Modeled conversion','Funding result','Federal AGI','ACA MAGI',
        'Income as % of poverty guideline','Taxable Social Security','Taxable account draw',
        'Traditional draw','Roth draw','ACA premium credit','Net healthcare','Federal regular tax',
        'Alternative minimum tax','Investment income tax','State income tax','Current-year tax',
        'Required cash shortfall','Tax and net healthcare','Cost change vs no conversion',
        'Incremental cost per dollar','Traditional balance before growth',
    ]


def configure(m: ModuleType) -> None:
    """Author the comparison view and the frame of its detail grid; the engine's cells stay blank."""
    m.MODULES.append(DETAIL)

    def put(address: str, value: object, style: str | None = None) -> None:
        """Write one cell of the view."""
        m.put(VIEW, address, value, style)

    def label(row: int, title: str, help_text: str | None = None) -> None:
        """Write a row's label and, where given, the note beside its value."""
        put(f'A{row}', title, 'label')
        if help_text is not None:
            put(f'C{row}', help_text, 'note')

    def selected(address: str, expr: str, style: str | None = None) -> None:
        """Write a figure of the selected year, blank while no year is selected."""
        put(address, f'=IF($B$6=0,"",{expr})', style)

    def p(column: str) -> str:
        """The selected year's cell in a Projection column."""
        return _index('Projection', column)

    def p0(column: str) -> str:
        """The cell of the year before the selected one in a Projection column."""
        return _index('Projection', column, True)

    def cash(column: str) -> str:
        """The selected year's cell in a Cash_Flow column."""
        return _index('Cash_Flow', column)

    def health(column: str) -> str:
        """The selected year's cell in a Healthcare column."""
        return _index('Healthcare', column)

    put('A1', 'Roth conversion comparison')
    text = 'Compares one retirement year. Each trial recalculates draws, tax and ACA credit.'
    put('A2', text)
    put('A4', 'Comparison settings')
    label(5, 'Retirement age to compare', 'Enter a retirement age in the plan. Enter 0 for the first retirement year.')
    put('B5', 0)  # The legacy age 54 was outside the current retirement window.
    label(6, 'Selected row in Projection')
    start = 'MAX(Inputs!$B$8+1,Inputs!$B$10)'
    age = f'IF($B$5=0,{start},$B$5)'
    selection = f'IFERROR(IF(AND(Inputs!$B$70>0,ISNUMBER($B$5),$B$5=INT($B$5),{age}>={start},{age}<=Inputs!$B$53),{age}-Inputs!$B$8+1,0),0)'
    filing = f'IF(Inputs!$B$70=0,"Check Plan Inputs",IF($B$6=0,"Check retirement age",{p("F")}))'
    put('B6', '=' + selection)
    label(7, 'Filing status', 'Uses the active scenario’s filing status for this year.')
    put('B7', '=' + filing)
    put('E5', 'Healthcare checks', 'label')
    selected('F5', f'IF(Inputs!$B$125<>"OK","Check healthcare inputs",{health("T")})', 'label')
    rows = {
        8: ('Calendar year', p('B'), 'whole'),
        9: ('Selected age', p('C'), 'whole'),
        10: ('Opening traditional balance', p0('BE'), 'money'),
        11: ('Forced traditional distributions', p('T'), 'money'),
        12: ('Cash income before portfolio draws', cash('AB'), 'money'),
        13: ('Required spending before ACA credit', cash('D'), 'money'),
        14: ('Tax payable from prior year', cash('F'), 'money'),
        15: ('HSA payment for eligible costs', cash('E'), 'money'),
        16: ('Conversion in the active plan', p('AA'), 'money'),
        17: ('Current-year tax in the active plan', p('AV'), 'money'),
        18: ('Eligible Marketplace benchmark premium', health('N'), 'money'),
        19: ('Eligible actual Marketplace premium', health('M'), 'money'),
        20: ('Poverty guideline for the tax household', health('O'), 'money'),
    }
    notes = {
        9:'Primary person’s age. The spouse’s age follows Projection.',
        10:'The opening balance is fixed across all trials.',
        11:'Required distributions are paid before any conversion.',
        12:'Spendable income before the ACA credit.',
        13:'Includes health costs before the ACA credit and HSA payment.',
        14:'The same prior-year amount is due in every trial.',
        15:'The HSA pays eligible expenses once.',
        16:'The comparison does not change the active plan.',
        17:'Excludes tax carried in from the prior year.',
        18:'Uses the eligible quote on Healthcare.',
        19:'Only eligible Marketplace premiums can generate a credit.',
        20:'Zero if no Marketplace policy has a modeled credit.',
    }
    for rr,(title,expr,style) in rows.items():
        label(rr,title,notes.get(rr,''))
        selected(f'B{rr}',expr,style)
    label(21, 'Conversion to test', 'Enter an amount in selected-year dollars, including zero.')
    put('B21', 0, 'input')

    put('A22', 'Active plan and requested conversion')
    for col,title in zip('ABCD',('Selected-year result','Active plan','Requested scenario','Change')):
        put(f'{col}23',title,'header')
    for address, formula in summary().items():
        put(address, '=' + formula, 'label' if address == 'C31' else 'money')
    put('A31', 'Funding result', 'label')
    selected('B31', f'IF({HEALTH_READY},{cash("L")},"Check healthcare")', 'label')
    for rr, title in ((24, 'Modeled Roth conversion'), (25, 'Current-year tax'), (26, 'ACA premium credit'),
                      (27, 'Tax and net healthcare'), (28, 'Required cash shortfall'),
                      (29, 'Total portfolio withdrawals')):
        put(f'A{rr}', title, 'label')
    put('A30', 'Changes require two fully funded results.')
    put('C30', 'Trials can exceed the plan’s conversion age limit. Account and cash limits still apply.', 'note')
    label(32, 'Gross healthcare before ACA credit', 'Fixed across trials. Future Medicare surcharges are excluded.')
    selected('B32', health('P'), 'money')

    put('A33', 'Conversion range')
    label(34, 'Upper bound before optional draws', 'After mandatory distributions and any bracket limit. Cash needs may lower it.')
    label(35, 'Largest requested amount shown', 'The sweep covers the lower of the upper bound and the display limit.')
    label(36, 'Display limit for the sweep', 'Only limits the grid. Enter an amount in selected-year dollars.')
    put('B36', 250000, 'input')
    label(37, 'Approximate spacing between requests', 'The grid includes the largest requested amount.')
    label(38, 'Rows funding the requested amount')
    label(39, 'Requests the plan did not fully fund')
    label(40, 'Baseline used for cost changes', 'Changes use a funded $0 request. Rates compare adjacent funded rows.')
    detail_ref = f"'{DETAIL}'!"
    put('B38', f'=IF(NOT(ISNUMBER($B$35)),"",COUNTIF({detail_ref}$C$5:$C$55,"Funded"))', 'whole')
    put('B39', f'=IF(NOT(ISNUMBER($B$35)),"",COUNT({detail_ref}$A$5:$A$55)-B38)', 'whole')
    put('B40', f'=IF(NOT(ISNUMBER($B$35)),"",IF({detail_ref}$C$5="Funded",{detail_ref}$S$5,"Unavailable"))', 'money')
    put('A41', 'Open conversion detail', 'report_link')

    def detail(address, value, style=None):
        m.put(DETAIL, address, value, style)

    detail('A1', 'Roth conversion detail', 'detail_title')
    detail('A2', 'Costs and withdrawals for each request in the selected retirement year. Amounts use that year’s dollars.', 'report_caption')
    detail('A3', 'Back to Roth conversion comparison', 'report_link')
    detail('D3', f'=IF({VIEW}!$B$6=0,"Choose a retirement age on Income_Targeting","Age "&{VIEW}!$B$9&" in "&{VIEW}!$B$8)', 'report_caption')
    for i,title in enumerate(detail_headers(),1): detail(f'{col_letter(i)}4',title,'header')

    for rr in range(FIRST_TRIAL, LAST_TRIAL + 1):
        for column, style in DETAIL_STYLES.items():
            detail(f'{column}{rr}', '', style)
