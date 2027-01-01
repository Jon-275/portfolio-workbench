"""Selected portfolio assumptions and the cells that own them in the workbook."""

from collections.abc import Callable

import fund_layout as layout

SHEET = layout.ASSET_SHEET
TITLE = 'Investment assumptions used by the plan'
MEASURES = (
    ('Taxable brokerage return', 17, 18), ('Traditional account return', 19, 20),
    ('Roth account return', 21, 22), ('Health savings account return', 134, 135),
    ('Return using opening balances', 23, 24), ('Taxable qualified dividend yield', 63, 64),
    ('Taxable interest yield', 65, 66),
)
# Older workbooks and the Python scenario interface identify these measures by Inputs row.
CELLS = {key: f'{column}{row}' for row, (_, working, retired) in enumerate(MEASURES, 99)
         for key, column in ((working, 'B'), (retired, 'C'))}
LABELS = {key: f'{label}, {phase}' for label, working, retired in MEASURES
          for key, phase in ((working, 'working years'), (retired, 'retirement'))}
RETIRED_ROWS = frozenset(CELLS)


def reference(row):
    cell = CELLS[row]
    return f'{SHEET}!${cell[0]}${cell[1:]}'


def owns(address: str) -> bool:
    """Whether a cell of the sheet belongs to the table of the returns the plan uses, rows 97 to 108."""
    return 97 <= int(''.join(filter(str.isdigit, address))) <= 108


def one_term(text: str) -> bool:
    """Whether a formula text is one term: a reference, a number, a function call or an expression in brackets.

    One term can divide, be divided or be compared as it is written, with no brackets added around it.
    """
    depth, quote, closed = 0, '', False
    for character in text:
        if closed:
            return False
        if quote:
            quote = '' if character == quote else quote
        elif character in '"\'':
            quote = character
        elif character in '({':
            depth += 1
        elif character in ')}':
            depth -= 1
            if depth < 0:
                return False
            closed = depth == 0
        elif depth == 0 and character in '+-*/^&=<>,;% ':
            return False
    return bool(text) and depth == 0 and not quote


def quotient(numerator: str, divisor: str, without: str) -> str:
    """A division that gives ``without`` when its divisor is zero or blank, and shows any error as the error.

    ``IFERROR(numerator/divisor, without)`` gave ``without`` for every error, so text in a balance or a
    broken mix showed as a figure. Testing the divisor keeps the one case that is not an error. The three
    texts are written as given, so each must be one term: a sum or a product is passed in brackets.
    """
    for text in (numerator, divisor, without):
        if not one_term(text):
            raise ValueError(f'A quotient needs each of its three texts as one term, in brackets if need be: {text!r}')
    return f'IF({divisor}=0,{without},{numerator}/{divisor})'


def configure(put: Callable[..., None]) -> None:
    """Author the table of the returns the plan uses."""
    put(SHEET, 'A97', TITLE, 'detail_band')
    for column, text in zip('ABC', ('Account or measure', 'Working years', 'Retirement')):
        put(SHEET, f'{column}98', text, 'report_table_head')
    for index, (label, _, _) in enumerate(MEASURES, 99):
        put(SHEET, f'A{index}', label, 'report_caption')
    first, last = layout.PLAN_ROWS[0], layout.PLAN_ROWS[-1]

    def weighed(shares: str, figure: str) -> str:
        """The sum over the funds of the plan of a share times a figure."""
        return f'SUMPRODUCT(${shares}${first}:${shares}${last},${figure}${first}:${figure}${last})'

    for column, shares in (('B', layout.WORKING_COLUMNS), ('C', layout.RETIREMENT_COLUMNS)):
        for offset in range(4):
            gross = weighed(shares[offset], layout.PLAN_USED['net'])
            put(SHEET, f'{column}{99 + offset}', f'=(1+{gross})*(1-Inputs!$B$131)-1', 'percent_active')
        weighted = '+'.join(f'Inputs!$B${balance}*{column}{99 + i}'
                            for i, balance in enumerate((25, 26, 27, 31)))
        # With no balances the return using opening balances is the taxable account's.
        blended = quotient(f'({weighted})', 'SUM(Inputs!$B$25:$B$27,Inputs!$B$31)', f'{column}99')
        put(SHEET, f'{column}103', '=' + blended, 'percent_active')
        for row, source in ((104, 'qualified'), (105, 'ordinary')):
            put(SHEET, f'{column}{row}', f'={weighed(shares[0], layout.PLAN_USED[source])}', 'percent_active')
        put(SHEET, f'{column}106', f'=SUMPRODUCT(${shares[0]}${first}:${shares[0]}${last},${layout.PLAN_USED["ordinary"]}${first}:${layout.PLAN_USED["ordinary"]}${last},'
            f'${layout.PLAN_USED["exempt"]}${first}:${layout.PLAN_USED["exempt"]}${last})', 'percent_active')
    # An added measure with no row of Inputs, so MEASURES does not hold it.
    put(SHEET, 'A106', 'Taxable interest exempt from state tax', 'report_caption')
    put(SHEET, 'A107', 'Account returns are after fund fees and the adviser or account fee. The portfolio return uses opening account balances.', 'report_caption')
    put(SHEET, 'A108', 'Interest and qualified dividends are part of the taxable return. The model uses these yields to calculate tax.', 'report_caption')
