"""The formulas and entry cells that turn a person's funds and mixes into what the plan shows.

``Fund_List`` gets the cells for a person's own figures and own funds, ``Asset_Allocation`` the funds of the plan, the
three mixes, the starter mixes and the figures of each. The checks give the refusals of ``risk_engine.funds`` in the
same words and order, so a person reads a problem before choosing Calculate. Neither engine takes a figure from here.

Each check is a chain: a cell shows the problem of the cell before it, or its own. No formula is over the length limit.
"""

from __future__ import annotations

from collections.abc import Callable, Iterable

from openpyxl.utils import get_column_letter

import fund_layout as layout
from example_inputs import fund_example_cells
from fund_list import CAPPED, HEAD_ROW, TREASURY_INTEREST, all_ordinary
from fund_risk import FUNDS
from risk_engine.funds import FIGURE_NAMES, INCOME_TOLERANCE

Put = Callable[..., None]
ASSETS, LIST = layout.ASSET_SHEET, layout.FUND_SHEET
USED, PLAN = layout.USED, layout.PLAN_USED
FIRST, LISTED_LAST, LAST = layout.FUND_ROW, layout.LISTED_ROWS[-1], layout.LAST_FUND_ROW
PLAN_FIRST, PLAN_LAST = layout.PLAN_ROWS[0], layout.PLAN_ROWS[-1]
STARTER_LAST = layout.STARTER_ROW + len(layout.STARTERS) - 1
FIGURES = ('entered', 'fee', 'volatility', 'ordinary', 'qualified')
CHOOSE_MIX = 'Choose an investment mix from the list on Plan Inputs.'
DAMAGED = layout.DAMAGED
BROKEN_LIST = 'Fund_List has a cell with an error. Clear it and enter a value.'
NUMBER_TEXT = '0.00000000000000E+00'
# A listed fund whose starting return is that of another kind of fund, and what a person reads of it until they enter their own.
ASSUMED = {'VGSH': 'Its return is that of T-bills, probably low.',
           'VGIT': 'Its return is that of US bond funds, probably a little high.'}


def _number(cell: str) -> str:
    """Whether a cell holds a stored number. LibreOffice counts a logical value as one."""
    return f'AND(ISNUMBER({cell}),NOT(ISLOGICAL({cell})))'


def _listed(column: str, last: int = LAST, *, sheet: bool = True) -> str:
    """One column of the fund rows of ``Fund_List``."""
    return f'{f"{LIST}!" if sheet else ""}${column}${FIRST}:${column}${last}'


def _plan(column: str) -> str:
    """One column of the ten plan rows."""
    return f'${column}${PLAN_FIRST}:${column}${PLAN_LAST}'


def _own_match(cell: str, own: str) -> str:
    """How many of a person's own funds have the ticker of a cell. ``EXACT`` alone would take a stored number for its text."""
    return f'SUMPRODUCT(EXACT({cell},{own})*ISTEXT({own}))'


def _percent(value: str) -> str:
    """A share as ``risk_engine.funds.percent_text`` writes it."""
    return f'IF({value}>=10000,"over 1000000%",INT({value}*100*1000000+0.5)/1000000&"%")'


def _article(word: str) -> str:
    """A figure's name with its article."""
    return f'{"an" if word[0] in "aeiou" else "a"} {word}'


def _figure_problem(row: int, position: int, earlier: str, *, listed: bool) -> str:
    """The first problem of a fund up to one of its five figures."""
    name, used = _article(FIGURE_NAMES[position]), f'${USED[FIGURES[position]]}{row}'
    source = f'${"DEFGH"[position]}{row}'
    empty = f'{source}=""'
    if listed and position != 1:
        empty = f'AND(${layout.YOUR_COLUMNS[max(0, position - 1)]}{row}="",{source}="")'
    bounds, ask = {
        0: (f'{used}<=-1', 'a return above -100%'),
        1: (f'OR({used}<0,{used}>=1)', 'a fund fee from 0% to less than 100%'),
    }.get(position, (f'{used}<0', f'{name} of 0% or more'))
    kind = f'$A{row}&" has {name} that is not a number."'
    before = f'{earlier}<>"",{earlier},' if earlier else 'FALSE(),"",'
    return (f'=IF({before}IF(ISERROR({used}),{kind},IF({empty},$A{row}&" needs {name}.",IF(NOT({_number(used)}),{kind},'
            f'IF({bounds},$A{row}&" needs {ask}.","")))))')


def _fund_checks(put: Put, row: int, *, listed: bool) -> None:
    """The figures the plan uses of one row of ``Fund_List``, and the first problem of the fund."""
    sources = {'entered': 'D', 'fee': 'E', 'volatility': 'F', 'ordinary': 'G', 'qualified': 'H'}
    yours = dict(zip(('entered', 'volatility', 'ordinary', 'qualified'), layout.YOUR_COLUMNS))
    for key, column in sources.items():
        own = f'${yours[key]}{row}' if listed and key in yours else ''
        put(LIST, f'{USED[key]}{row}', f'=IF({own}="",${column}{row},{own})' if own else f'=${column}{row}', 'decimal')
    entered, fee, net, ordinary = (f'${USED[key]}{row}' for key in ('entered', 'fee', 'net', 'ordinary'))
    put(LIST, f'{USED["net"]}{row}', f'=IF({fee}=0,{entered},(1+{entered})*(1-{fee})-1)', 'decimal')
    put(LIST, f'{USED["early"]}{row}', f'=$M{row}', 'report_caption')
    if listed:
        put(LIST, f'{USED["base"]}{row}', row - FIRST + 1, 'whole')
        put(LIST, f'{USED["closeness"]}{row}', 1, 'decimal')
    else:
        tickers = _listed('A', LISTED_LAST, sheet=False)
        put(LIST, f'{USED["base"]}{row}',
            f'=IF(ISTEXT($N{row}),IF($N{row}="",0,SUMPRODUCT(EXACT($N{row},{tickers})*(ROW({tickers})-{FIRST - 1}))),0)', 'whole')
        put(LIST, f'{USED["closeness"]}{row}', f'=$O{row}', 'decimal')
    chain, entries = layout.FIGURE_CHECKS, layout.ENTRY_CHECK
    for position, column in enumerate(chain):
        put(LIST, f'{column}{row}', _figure_problem(row, position, f'${chain[position - 1]}{row}' if position else '', listed=listed),
            'report_caption')
    answer, listed_answer = f'${layout.YOUR_STATE_COLUMN}{row}', f'${layout.STATE_COLUMN}{row}'
    put(LIST, f'{USED["exempt"]}{row}', f'=IF({answer}="",{listed_answer},{answer})' if listed else f'={listed_answer}', 'report_caption')
    early = f'IF(ISERROR($M{row}),TRUE(),NOT(OR(EXACT($M{row},"Y"),EXACT($M{row},"N"))))'
    rest = '""'
    if not listed:
        near = f'$A{row}&" follows "&$N{row}&", from 0 to {layout.MOST_CLOSENESS}."'
        rest = (f'IF(${USED["base"]}{row}=0,$A{row}&" needs a listed fund that it moves most like.",'
                f'IF(IF(ISERROR($O{row}),TRUE(),IF({_number(f"$O{row}")},OR($O{row}<0,$O{row}>{layout.MOST_CLOSENESS}),TRUE())),'
                f'"Enter how closely "&{near},""))')
    put(LIST, f'{entries}{row}', f'=IF(${chain[-1]}{row}<>"",${chain[-1]}{row},IF({early},$A{row}&" needs Y or N for early-loss tests.",{rest}))',
        'report_caption')
    exempt, state = f'${USED["exempt"]}{row}', f'${layout.STATE_CHECK}{row}'
    unknown = f'IF(ISERROR({exempt}),TRUE(),NOT(OR(EXACT({exempt},"Y"),EXACT({exempt},"N"))))'
    put(LIST, f'{layout.STATE_CHECK}{row}',
        f'=IF(${entries}{row}<>"",${entries}{row},IF({unknown},$A{row}&" needs Y or N for state tax.",IF(AND(EXACT({exempt},"Y"),${USED["qualified"]}{row}<>0),'
        f'$A{row}&" is marked as Treasury interest, so its qualified dividend yield must be 0%.","")))', 'report_caption')
    capped = 'OR(' + ','.join(f'EXACT($C{row},"{kind}")' for kind in CAPPED) + ')'
    above = f'{ordinary}-{net}>{INCOME_TOLERANCE:.12f}'
    put(LIST, f'{USED["problem"]}{row}',
        f'=IFERROR(IF({state}<>"",{state},IF(AND({capped},{above}),'
        f'$A{row}&"\'s income yield is above its return. Lower the yield or raise the return.","")),"{BROKEN_LIST}")', 'report_caption')
    _fund_note(put, row, above, listed=listed)


def _fund_note(put: Put, row: int, above: str, *, listed: bool) -> None:
    """What a person should know of the figures of one fund, and its status."""
    problem, note = f'${USED["problem"]}{row}', f'${USED["note"]}{row}'
    warning = f'IF({above},"Its income yield is above its return. ","")'
    treasury = f'IF(EXACT(${USED["exempt"]}{row},"Y"),"In a taxable account its interest has no state tax. ","")'
    if listed:
        changed = '&'.join(
            f'IF(${own}{row}="","","Your {label} (listed: "&TEXT(${source}{row},"0.00%")&"). ")'
            for own, source, label in zip(layout.YOUR_COLUMNS, 'DFGH', ('return', 'volatility', 'ordinary income yield', 'dividend yield')))
        answer, borrowed = f'${layout.YOUR_STATE_COLUMN}{row}', f'${layout.BORROWED_COLUMN}{row}'
        changed += f'&IF({answer}="","","Your state-tax answer: "&{answer}&" (listed: "&${layout.STATE_COLUMN}{row}&"). ")'
        if FUNDS_BY_ROW[row] not in TREASURY_INTEREST:
            changed += f'&IF(EXACT({answer},"Y"),"Y is only for a fund of US Treasuries. ","")'
        lent = f'IF({borrowed}="None","","Borrowed history: "&{borrowed}&". ")'
        assumed = f'&IF(${layout.YOUR_COLUMNS[0]}{row}="","{ASSUMED[FUNDS_BY_ROW[row]]} ","")' if FUNDS_BY_ROW[row] in ASSUMED else ''
        if all_ordinary(FUNDS_BY_ROW[row]):
            assumed += f'&IF(${layout.YOUR_COLUMNS[3]}{row}="","Its dividends all count as ordinary income, which overstates tax. ","")'
        put(LIST, f'{USED["note"]}{row}', f'=IFERROR({changed}&{lent}{assumed}&{warning},"{BROKEN_LIST}")', 'report_caption')
        figures = '&"|"&'.join(f'TEXT(${column}{row},"{NUMBER_TEXT}")' for column in 'DEFGH')
        put(LIST, f'{USED["watch"]}{row}', f'=$A{row}&"|"&$C{row}&"|"&{figures}&"|"&$M{row}&"|"&${layout.STATE_COLUMN}{row}', 'report_caption')
        put(LIST, f'{layout.STATUS_COLUMN}{row}', f'=IF({problem}<>"",{problem},{note}&{treasury})', 'report_caption')
        entered = '&'.join(f'${column}{row}' for column in (*layout.YOUR_COLUMNS, layout.YOUR_STATE_COLUMN))
        tags = [f'IF(LEN({entered})>0,", your figures","")', f'IF({borrowed}="None","",", borrowed history")']
        tags += [f'IF(${layout.YOUR_COLUMNS[0]}{row}="",", return of T-bills","")'] if FUNDS_BY_ROW[row] == 'VGSH' else []
        put(LIST, f'{USED["tag"]}{row}', f'=IFERROR({"&".join(tags)},", not usable")', 'report_caption')
        return
    put(LIST, f'{USED["tag"]}{row}', f'=IFERROR(", your own fund"&IF(EXACT(${USED["exempt"]}{row},"Y"),", state-tax exempt",""),", not usable")', 'report_caption')
    put(LIST, f'{USED["note"]}{row}', f'=IFERROR("Your own fund. Moves like "&$N{row}&" at "&$O{row}&". "&{treasury}&{warning},"{BROKEN_LIST}")', 'report_caption')
    put(LIST, f'{layout.STATUS_COLUMN}{row}',
        f'=IFERROR(IF($A{row}="","",IF(NOT(ISTEXT($A{row})),"Type the ticker as text. Put an apostrophe before a number.",'
        f'IF(SUMPRODUCT(--EXACT($A{row},{_listed("A", LISTED_LAST, sheet=False)}))>0,'
        f'$A{row}&" is in the list. Use Your figure instead.",'
        f'IF({_own_match(f"$A{row}", f"$A${LISTED_LAST + 1}:$A${LAST}")}>1,$A{row}&" is entered twice in Your own funds. Rename one.",'
        f'IF({problem}<>"",{problem},"Ready to use. "&{treasury}&{warning}))))),"{BROKEN_LIST}")', 'report_caption')


FUNDS_BY_ROW = dict(zip(layout.LISTED_ROWS, FUNDS, strict=True))


def _watched(put: Put) -> None:
    """Join the texts of the listed figures, a few funds to a cell, for the run context and the market record."""
    for cell, rows in layout.watch_groups():
        put(LIST, cell, '=' + '&";"&'.join(f'${USED["watch"]}{row}' for row in rows), 'report_caption')


def configure_list(put: Put) -> None:
    """Add a person's own figures, own funds and the checks to ``Fund_List``."""
    for column, text in {
        'I': 'Your return before fees', 'J': 'Your volatility', 'K': 'Your ordinary income yield', 'L': 'Your qualified dividend yield',
        'M': 'Loses value in early-loss tests (Y or N)', 'N': 'Moves most like', 'O': 'How closely (0 to 0.99)',
        layout.STATE_COLUMN: 'Treasury interest, exempt from state tax? (Y or N)', layout.YOUR_STATE_COLUMN: 'Your state-tax answer (Y or N)',
        layout.STATUS_COLUMN: 'Status',
    }.items():
        put(LIST, f'{column}{HEAD_ROW}', text, 'header')
    put(LIST, f'A{HEAD_ROW - 1}', f'Choose up to ten on the Asset_Allocation tab. Blue cells are yours to fill. Rows {FIRST} to {LISTED_LAST} are the listed funds. Rows {LISTED_LAST + 1} to {LAST} are for Your own funds. Returns include inflation.', 'note')
    put(LIST, f'{layout.YOUR_COLUMNS[0]}{HEAD_ROW - 1}', 'Your figure, for a listed fund', 'band')
    put(LIST, f'M{HEAD_ROW - 1}', 'Your own funds', 'band')
    put(LIST, f'{layout.YOUR_STATE_COLUMN}{HEAD_ROW - 1}', 'Listed funds', 'band')
    for row in layout.LISTED_ROWS:
        for column in layout.YOUR_COLUMNS:
            put(LIST, f'{column}{row}', '', 'percent_input')
        put(LIST, f'{layout.YOUR_STATE_COLUMN}{row}', '', 'input')
        _fund_checks(put, row, listed=True)
    _watched(put)
    for row in layout.OWN_ROWS:
        for column in layout.OWN_ENTRY_COLUMNS:
            put(LIST, f'{column}{row}', layout.OWN_START.get(column, ''), 'percent_input' if column in 'DEFGH' else 'input')
        put(LIST, f'C{row}', layout.OWN_TYPE, 'report_label')
        _fund_checks(put, row, listed=False)


def _figures(put: Put, row: int) -> None:
    """The place in ``Fund_List`` of the ticker in column A of a row, and the figures the plan uses of it."""
    place = f'${layout.PLACE}{row}'
    match = f'EXACT($A{row},{_listed("A")})*ISTEXT({_listed("A")})'
    put(ASSETS, f'{layout.PLACE}{row}',
        f'=IF(ISTEXT($A{row}),IF($A{row}="",0,IF(SUMPRODUCT({match})=1,SUMPRODUCT({match}*(ROW({_listed("A")})-{FIRST - 1})),0)),0)',
        'whole')
    for key, column in PLAN.items():
        value = f'INDEX({_listed(USED[key])},{place})'
        if key in ('early', 'exempt'):
            value = f'IF(EXACT({value},"Y"),1,0)'
        put(ASSETS, f'{column}{row}', f'=IF({place}=0,0,{value})', 'decimal')


def _fund_problem(row: int) -> str:
    """The first problem of the plan's funds up to one row."""
    cell, kind = f'$A{row}', f'"Row {row} needs a fund from the list."'
    tickers, own = _listed('A', LISTED_LAST), f'{LIST}!$A${LISTED_LAST + 1}:$A${LAST}'
    listed, mine = f'SUMPRODUCT(--EXACT({cell},{tickers}))', _own_match(cell, own)
    twice = f'IF(SUMPRODUCT(--EXACT({cell},$A${PLAN_FIRST}:$A{row - 1}))>0,{cell}&" is listed twice. Keep one.",' if row > PLAN_FIRST else 'IF(FALSE(),"",'
    body = (f'{twice}IF({listed}+{mine}=0,{cell}&" is not in Fund_List. Check its spelling and capital letters.",'
            f'IF(AND({listed}>0,{mine}>0),{cell}&" is in the list. Use Your figure instead.",'
            f'IF({mine}>1,{cell}&" is entered twice in Your own funds. Rename one.",'
            f'IF({listed}>1,{cell}&" is twice in the listed funds. Use an original copy of the workbook.",'
            f'INDEX({_listed(USED["problem"])},${layout.PLACE}{row}))))))')
    earlier = f'${layout.FUND_PROBLEM}{row - 1}'
    start = f'IF({earlier}<>"",{earlier},' if row > PLAN_FIRST else 'IF(FALSE(),"",'
    return f'=IFERROR({start}IF(ISERROR({cell}),{kind},IF({cell}="","",IF(NOT(ISTEXT({cell})),{kind},{body})))),"{BROKEN_LIST}")'


def _plan_table(put: Put) -> None:
    """The funds of the plan with their figures, and the correlations between them."""
    put(ASSETS, 'A4', 'Funds in this plan', 'detail_band')
    for column, text in zip('ABCDEF', (layout.MARKER_TEXT, 'Name', 'Return after fund fee', 'Volatility', 'Ordinary income yield',
                                       'Qualified dividend yield')):
        put(ASSETS, f'{column}5', text, 'report_table_head')
    for row in layout.PLAN_ROWS:
        _figures(put, row)
        place = f'${layout.PLACE}{row}'
        put(ASSETS, f'B{row}', f'=IF({place}=0,"",INDEX({_listed("B")},{place})&"")', 'report_caption')
        for column, key in zip('CDEF', ('net', 'volatility', 'ordinary', 'qualified')):
            put(ASSETS, f'{column}{row}', f'=IF({place}=0,"",${PLAN[key]}{row})', 'percent_active')
        put(ASSETS, f'{layout.FUND_PROBLEM}{row}', _fund_problem(row), 'report_caption')
        note = f'INDEX({_listed(USED["note"])},{place})'
        put(ASSETS, f'{layout.NOTE}{row}', f'=IF({place}=0,"",IF({note}="","",$A{row}&": "&{note}))', 'report_caption')
        put(ASSETS, f'{layout.PRINTED}{row}', f'=IF({place}=0,"",$A{row}&" ("&TEXT(${PLAN["net"]}{row},"0.00%")&"/"&TEXT(${PLAN["volatility"]}{row},"0.0%")'
            f'&INDEX({_listed(USED["tag"])},{place})&")   ")', 'report_caption')
    end = f'${layout.FUND_PROBLEM}{PLAN_LAST}'
    put(ASSETS, f'{layout.FUND_PROBLEM}{PLAN_LAST + 1}',
        f'=IF({end}<>"",{end},IF(SUMPRODUCT(--(LEN({_plan("A")})>0))=0,"Choose at least one fund in Funds in this plan.",""))', 'report_caption')
    notes = '&'.join(f'${layout.NOTE}{row}' for row in layout.PLAN_ROWS)
    put(ASSETS, layout.NOTE_CELL, f'=IF(LEN({notes})=0,"","Figures to note.  "&{notes})', 'report_caption')
    put(ASSETS, 'A18', 'Interest and property-fund distributions use ordinary income rates. Qualified dividends use federal capital-gains rates. '
        'The rest of the return is price growth, taxed when sold.', 'report_caption')
    _pairs(put)


def _pairs(put: Put) -> None:
    """The correlations of the plan's funds, and the check that the table on ``Fund_List`` is whole."""
    shown = [get_column_letter(layout.SHOWN_COLUMN + 1 + index) for index in range(layout.PLAN_FUNDS)]
    label, head = get_column_letter(layout.SHOWN_COLUMN), layout.SHOWN_HEAD_ROW
    first, last = get_column_letter(layout.CORRELATION_COLUMN + 1), get_column_letter(layout.CORRELATION_COLUMN + layout.LISTED)
    table = f'{LIST}!${first}${FIRST}:${last}${LISTED_LAST}'
    beside = f'{LIST}!${get_column_letter(layout.CORRELATION_COLUMN)}${FIRST}:${get_column_letter(layout.CORRELATION_COLUMN)}${LISTED_LAST}'
    above = f'{LIST}!${first}${layout.CORRELATION_HEAD_ROW}:${last}${layout.CORRELATION_HEAD_ROW}'
    put(ASSETS, f'{label}{head - 1}', 'How the returns of these funds move together', 'detail_band')
    put(ASSETS, f'{label}{head}', layout.MARKER_TEXT, 'report_table_head')
    for i, row in enumerate(layout.PLAN_ROWS):
        put(ASSETS, f'{shown[i]}{head}', f'=IF($A{row}="","",$A{row})', 'report_table_head')
        put(ASSETS, f'{label}{row}', f'=IF($A{row}="","",$A{row})', 'report_label')
        place, base, close = f'${layout.PLACE}{row}', f'${PLAN["base"]}{row}', f'${PLAN["closeness"]}{row}'
        ticker = f'INDEX({_listed("A", LISTED_LAST)},{base})'
        put(ASSETS, f'{layout.LABEL_CHECK}{row}',
            f'=IF({place}=0,1,--AND(EXACT(INDEX({beside},{base}),{ticker}),EXACT(INDEX({above},1,{base}),{ticker})))', 'whole')
        for j, other in enumerate(layout.PLAN_ROWS):
            place2, base2, close2 = f'${layout.PLACE}${other}', f'${PLAN["base"]}${other}', f'${PLAN["closeness"]}${other}'
            value, mirror = f'INDEX({table},{base},{base2})', f'INDEX({table},{base2},{base})'
            amount = '1' if i == j else f'{value}*({close}*{close2})'
            empty = f'{place}=0' if i == j else f'OR({place}=0,{place2}=0)'
            put(ASSETS, f'{shown[j]}{row}', f'=IF({empty},"",{amount})', 'report_correlation')
            put(ASSETS, f'{get_column_letter(layout.PAIR_COLUMN + j)}{row}',
                f'=IF({empty},1,IF(AND(ISNUMBER({value}),ISNUMBER({mirror})),--AND({value}={mirror},ABS({value})<=1,'
                f'OR({base}<>{base2},{value}=1)),0))', 'whole')


def _my_mix(put: Put, number: int, start: int) -> None:
    """One mix a person types: its shares, its totals and its first problem."""
    name, end = layout.MY_MIXES[number], start + layout.PLAN_FUNDS - 1
    put(ASSETS, f'B{start - 2}', f'This is {name}. You can change the name on the left.', 'report_caption')
    for column, text in zip('ABCDE', (layout.MARKER_TEXT, *layout.ACCOUNTS)):
        put(ASSETS, f'{column}{start - 1}', text, 'report_table_head')
    for row, label in enumerate(('Total (must be 100%)', 'Return after fund fees', 'Ordinary income yield', 'Qualified dividend yield'), end + 1):
        put(ASSETS, f'A{row}', label, 'report_caption')
    earlier = ''
    for account, (column, chain, label) in enumerate(zip(layout.ACCOUNT_COLUMNS, layout.MIX_PROBLEMS, layout.ACCOUNTS)):
        for row, plan_row in zip(range(start, end + 1), layout.PLAN_ROWS):
            if account == 0:
                put(ASSETS, f'A{row}', f'=IF($A${plan_row}="","",$A${plan_row})', 'report_label')
            cell = f'${column}{row}'
            kind = f'"{name} has a {label} share in row {row} that is not a number."'
            before = f'IF({earlier}<>"",{earlier},' if earlier else 'IF(FALSE(),"",'
            put(ASSETS, f'{chain}{row}',
                f'={before}IF(ISERROR({cell}),{kind},IF({cell}="","",IF(NOT({_number(cell)}),{kind},'
                f'IF({cell}<0,"{name} has a {label} share below 0% in row {row}.",'
                f'IF({cell}>0,IF(LEN($A${plan_row})=0,"{name} has "&{_percent(cell)}&" in row {row}, but row {plan_row} has no fund. Choose a fund or enter 0%.",""),""))))))',
                'report_caption')
            earlier = f'${chain}{row}'
        shares = f'${column}${start}:${column}${end}'
        total = f'IF(MAX({shares})>=10000,MAX({shares}),SUM({shares}))'  # some shares are too large to add
        put(ASSETS, f'{chain}{end + 1}',
            f'=IF({earlier}<>"",{earlier},IF(ABS({total}-1)>0.000000001,"{label} adds to "&{_percent(total)}&" in {name}. Make it 100%.",""))', 'report_caption')
        earlier = f'${chain}{end + 1}'
        put(ASSETS, f'{column}{end + 1}', f'=IF(ABS({total}-1)<=0.000000001,{total},"CHECK")', 'percent_active')
        for row, key in enumerate(('net', 'ordinary', 'qualified'), end + 2):
            put(ASSETS, f'{column}{row}', f'=SUMPRODUCT({shares},{_plan(PLAN[key])})', 'percent_active')


def _starters(put: Put) -> None:
    """The five locked starter mixes, their totals and what each lacks in the plan."""
    first, last = layout.STARTER_ROW, STARTER_LAST
    put(ASSETS, f'A{first - 3}', 'Starter mixes', 'detail_band')
    put(ASSETS, f'A{first - 2}', 'Examples, not recommendations. Each gives every account the same shares. '
        'Each fund with a share in the mix must be in Funds in this plan.', 'report_caption')
    for column, text in zip(f'A{layout.STARTER_COLUMNS}', (layout.MARKER_TEXT, *layout.STARTER_MIXES)):
        put(ASSETS, f'{column}{first - 1}', text, 'report_table_head')
    for row, (ticker, shares) in enumerate(layout.STARTERS, first):
        put(ASSETS, f'A{row}', ticker, 'report_label')
        _figures(put, row)
        for column, share in zip(layout.STARTER_COLUMNS, shares):
            put(ASSETS, f'{column}{row}', share, 'percent_active')
        shares_text = '&"|"&'.join(f'TEXT(${column}{row},"{NUMBER_TEXT}")' for column in layout.STARTER_COLUMNS)
        put(ASSETS, f'{layout.STARTER_WATCH}{row}', f'=$A{row}&"|"&{shares_text}', 'report_caption')
    for row, label in enumerate(('Total', 'Return after fund fees', 'Ordinary income yield', 'Qualified dividend yield'), last + 1):
        put(ASSETS, f'A{row}', label, 'report_caption')
    for name, column, chain in zip(layout.STARTER_MIXES, layout.STARTER_COLUMNS, layout.MIX_PROBLEMS):
        damaged = f'"{name} is damaged. Use an original copy of the workbook."'
        for row in range(first, last + 1):
            cell, before = f'${column}{row}', f'IF(${chain}{row - 1}<>"",${chain}{row - 1},' if row > first else 'IF(FALSE(),"",'
            put(ASSETS, f'{chain}{row}',
                f'={before}IF(ISERROR({cell}),{damaged},IF(OR(NOT(ISTEXT($A{row})),NOT({_number(cell)})),{damaged},IF({cell}=0,"",'
                f'IF(SUMPRODUCT(--EXACT($A{row},{_plan("A")}))=0,"Add "&$A{row}&" to Funds in this plan, or choose one of your mixes.","")))))',
                'report_caption')
        shares_area = f'${column}${first}:${column}${last}'
        put(ASSETS, f'{chain}{last + 1}',
            f'=IF(${chain}{last}<>"",${chain}{last},IF(OR(MIN({shares_area})<0,ABS(SUM({shares_area})-1)>0.000000001),{damaged},""))',
            'report_caption')
        put(ASSETS, f'{column}{last + 1}', f'=SUM({shares_area})', 'percent_active')
        for row, key in enumerate(('net', 'ordinary', 'qualified'), last + 2):
            put(ASSETS, f'{column}{row}', f'=SUMPRODUCT({shares_area},${PLAN[key]}${first}:${PLAN[key]}${last})', 'percent_active')


def _checks(put: Put) -> None:
    """The shares of the two chosen mixes, the check of each and the first problem of all."""
    ends = [f'${layout.MIX_PROBLEMS[len(layout.ACCOUNTS) - 1]}${start + layout.PLAN_FUNDS}' for start in layout.MIX_ROWS]
    ends += [f'${chain}${STARTER_LAST + 1}' for chain in layout.MIX_PROBLEMS]
    put(ASSETS, 'A93', 'Checks of the funds and the chosen mixes', 'detail_band')
    last_row = layout.MIX_ROWS[-1] + layout.PLAN_FUNDS - 1
    for address, label, choice, columns in (
        (layout.WORKING_CHECK, 'Mix for working years', 15, layout.WORKING_COLUMNS),
        (layout.RETIREMENT_CHECK, 'Mix for retirement', 16, layout.RETIREMENT_COLUMNS),
    ):
        chosen = f'Inputs!$B${choice}'
        found = f'CHOOSE({chosen},{",".join(ends)})'
        put(ASSETS, address.replace('B', 'A'), label, 'report_caption')
        # A ticker with an error breaks the chain of the mix. The check of the funds says which row it is.
        put(ASSETS, address, f'=IFERROR(IF(OR({chosen}<>INT({chosen}),{chosen}<1,{chosen}>{len(ends)}),"{CHOOSE_MIX}",'
            f'IF(ISERROR({found}),$B${layout.FUND_CHECK[1:]},IF({found}="","OK",{found}))),"{CHOOSE_MIX}")', 'report_active')
        for offset, row in enumerate(layout.PLAN_ROWS, 1):
            starter = (f'IF(${layout.PLACE}{row}=0,0,SUMPRODUCT(EXACT($A{row},$A${layout.STARTER_ROW}:$A${STARTER_LAST})*'
                       f'INDEX($B${layout.STARTER_ROW}:$F${STARTER_LAST},0,{chosen}-{len(layout.MY_MIXES)})))')
            for source, column in zip(layout.ACCOUNT_COLUMNS, columns):
                mine = f'INDEX(${source}${layout.MIX_ROW}:${source}${last_row},({chosen}-1)*{layout.MIX_STRIDE}+{offset})'
                put(ASSETS, f'{column}{row}', f'=IF({chosen}<={len(layout.MY_MIXES)},N({mine}),{starter})', 'decimal')
    for column in layout.RETIREMENT_COLUMNS:
        put(ASSETS, f'{column}{layout.LOSS_ROW}', f'=SUMPRODUCT({_plan(column)},{_plan(PLAN["early"])})', 'decimal')
    funds = f'${layout.FUND_PROBLEM}${PLAN_LAST + 1}'
    put(ASSETS, layout.FUND_CHECK.replace('B', 'A'), 'Funds in this plan', 'report_caption')
    put(ASSETS, layout.FUND_CHECK, f'=IF({funds}="","OK",{funds})', 'report_active')
    whole = f'IFERROR({layout.tables_whole()},FALSE())'
    working, retired, checked = (f'${cell[0]}${cell[1:]}' for cell in (layout.WORKING_CHECK, layout.RETIREMENT_CHECK, layout.FUND_CHECK))
    put(ASSETS, layout.PROBLEM_CELL,
        f'=IF(OR({working}="{CHOOSE_MIX}",{retired}="{CHOOSE_MIX}"),"{CHOOSE_MIX}",IF({checked}<>"OK",{checked},IF({working}<>"OK",{working},'
        f'IF({retired}<>"OK",{retired},IF({whole},"","{DAMAGED}")))))', 'report_active')


def _portfolio(put: Put) -> None:
    """The opening balances spread over the funds of the retirement mix."""
    from investment_results import quotient

    first, last = layout.PORTFOLIO_ROW, layout.PORTFOLIO_ROW + layout.PLAN_FUNDS - 1
    put(ASSETS, f'A{first - 3}', 'Opening balances in the mix for retirement', 'detail_band')
    put(ASSETS, f'A{first - 2}', 'Mix for retirement', 'report_caption')
    put(ASSETS, f'B{first - 2}', '=IFERROR(INDEX({' + ','.join(f'"{name}"' for name in layout.MIX_NAMES) + '},Inputs!$B$16),"")', 'report_active')
    for column, text in zip('ABC', (layout.MARKER_TEXT, 'Dollars held', 'Share of the total')):
        put(ASSETS, f'{column}{first - 1}', text, 'report_table_head')
    total, shares = f'SUM($B${first}:$B${last})', f'$C${first}:$C${last}'
    shown = [get_column_letter(layout.SHOWN_COLUMN + 1 + index) for index in range(layout.PLAN_FUNDS)]
    for index, (row, plan_row) in enumerate(zip(range(first, last + 1), layout.PLAN_ROWS)):
        put(ASSETS, f'A{row}', f'=IF($A${plan_row}="","",$A${plan_row})', 'report_label')
        put(ASSETS, f'B{row}', '=' + '+'.join(f'Inputs!$B${balance}*${column}${plan_row}' for balance, column in
                                              zip((25, 26, 27, 31), layout.RETIREMENT_COLUMNS)), 'report_money')
        put(ASSETS, f'C{row}', '=' + quotient(f'$B{row}', total, '0'), 'percent_active')
        put(ASSETS, f'{layout.SPREAD}{plan_row}',
            f'=$C${row}*${PLAN["volatility"]}{plan_row}*SUMPRODUCT({shares},{_plan(PLAN["volatility"])},{_plan(shown[index])})', 'decimal')
    rest = f'(SUM({shares})-SUMPRODUCT({shares},{_plan(PLAN["early"])}))'
    income = f'(SUMPRODUCT({shares},{_plan(PLAN["net"])})-SUMPRODUCT({shares},{_plan(PLAN["net"])},{_plan(PLAN["early"])}))'
    for row, (label, formula, style) in enumerate((
        ('Total', f'={total}', 'report_money'),
        ('Expected return after fund fees', f'=SUMPRODUCT({shares},{_plan(PLAN["net"])})', 'percent_active'),
        ('Volatility', f'=SQRT(MAX(0,SUM({_plan(layout.SPREAD)})))', 'percent_active'),
        ('Share that loses value in the early-loss tests', f'=SUMPRODUCT({shares},{_plan(PLAN["early"])})', 'percent_active'),
        ('Return of the other funds', f'=IF({rest}<=0.000000001,$B${last + 2},{income}/{rest})', 'percent_active'),
    ), last + 1):
        put(ASSETS, f'A{row}', label, 'report_caption')
        put(ASSETS, f'B{row}', formula, style)
    put(ASSETS, f'A{last + 6}', 'Early-loss tests apply to stock and property funds, and to own funds marked Y. Other funds keep their returns.',
        'report_caption')


def configure(put: Put, template: Iterable[str]) -> None:
    """Write ``Asset_Allocation``. ``template`` names the cells the build template fills; each is written or cleared."""
    for address in template:
        put(ASSETS, address, '')
    put(ASSETS, 'A1', 'Investment mix', 'detail_title')
    put(ASSETS, 'A2', 'Choose up to ten funds, then set the shares of each account. Choose the mixes to use on Plan Inputs.', 'report_caption')
    put(ASSETS, 'A3', 'Blue cells are yours to fill. Your own figures and funds go on Fund_List. A share belongs to its row: after you move or remove a fund, check its shares in every mix.', 'report_caption')
    _plan_table(put)
    put(ASSETS, f'A{layout.MIX_ROW - 3}', 'Your mixes by account', 'detail_band')
    for number, start in enumerate(layout.MIX_ROWS):
        _my_mix(put, number, start)
    _starters(put)
    _checks(put)
    _portfolio(put)
    for address, value in fund_example_cells().items():
        put(ASSETS, address, value, 'percent_input' if address[0] in layout.ACCOUNT_COLUMNS else 'input')
