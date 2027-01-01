"""Describe Excel entry rules for the workbook's editable assumptions."""

from lxml import etree as ET

import fund_layout
from filing_profile import PROFILE_ROW as WORKBOOK_HOUSEHOLD_PROFILE_ROW
from input_order import (BENEFITS, BIRTH_MONTH_ROWS, FULL_RETIREMENT_AGE, CLAIM_AGE_ASK, CLAIM_AGE_HELP, CLAIM_AGE_ROW, HSA_CHECKS, OLDEST_CLAIM, SPOUSE_MARKETPLACE_START_ROW, ROWS,
                         SHEET, STAGED, START_AGE_ROW, YOUNGEST_CLAIM, StagedInput)
from irmaa_history import HISTORY
import state_catalog
import state_tax_table
from state_policy import CALIFORNIA_POLICY, FLORIDA_POLICY, WORKBOOK_JURISDICTION_ROW

X = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'


def _between(cells, low, high, message, *, whole=False, optional=False):
    return cells, 'whole' if whole else 'decimal', 'between', low, high, message, optional


def _minimum(cells, low, message, *, strict=False, optional=False):
    return cells, 'decimal', 'greaterThan' if strict else 'greaterThanOrEqual', low, None, message, optional


def _custom(cells, formula, message, *, optional=False):
    return cells, 'custom', None, formula, None, message, optional


def _ages(cells, high=125):
    return _between(cells, 0, high, f'Enter a whole age from 0 to {high}.', whole=True)


def _share(cells):
    return _between(cells, 0, 1, 'Enter a percentage from 0% to 100%.')


def _rows(*rows):
    return ' '.join(f'D{row}:F{row}' for row in rows)


def _block(column: str, first: range, last: range | None = None, *, end: str = '') -> str:
    """The cells of a column, or of columns up to ``end``, on the rows of one range or from one to another."""
    return f'{column}{first[0]}:{end or column}{(last or first)[-1]}'


_PHASE_ROWS = (12, 36, 37)
# The ages a person may enter as the start of required withdrawals.
YOUNGEST_START_AGE, OLDEST_START_AGE = 72, 120


_INPUT_RULES = (
    _between('B4', 1, 3, 'Choose scenario 1, 2 or 3.', whole=True),
    _ages('D8:F10 ' + _rows(50, 53, 87, 88)),
    _between(_rows(CLAIM_AGE_ROW), YOUNGEST_CLAIM, OLDEST_CLAIM, f'{CLAIM_AGE_ASK}. {CLAIM_AGE_HELP}', whole=True),
    _between(_rows(START_AGE_ROW), YOUNGEST_START_AGE, OLDEST_START_AGE,
             f'Enter a whole age from {YOUNGEST_START_AGE} to {OLDEST_START_AGE}, or leave blank for the age the law sets.',
             whole=True, optional=True),
    _between(_rows(11, 28, 48, 97, 121), 1, 2, 'Enter 1 or 2 as shown in the row note.', whole=True),
    _minimum('D13:F13', -1, 'Enter wage growth of at least −100%.'),
    _minimum('D14:F14', -1, 'Enter inflation above −100%.', strict=True),
    ('D15:F16', 'list', None, '"' + ','.join(fund_layout.MIX_NAMES) + '"', None, 'Choose an investment mix from the list.', False),
    _between(_rows(29, 92, 93, 94), 0, '$B$130', 'Enter the first tax year, up to the opening year, or 0.', whole=True),
    _between('D39:F39', 0, 9999, 'Enter the final calendar year or 0.', whole=True),
    _between('D40:F40', 0, 12, 'Enter a whole number of months from 0 to 12.', whole=True),
    _custom(_rows(54, 58), 'AND(ISNUMBER(D54),D54=INT(D54),OR(AND(D54>=0,D54<=125),D54=999))',
            'Enter a whole age from 0 to 125 or use 999 to turn this assumption off.'),
    _between('D60:F60', 0, 125, 'Enter a whole number of years from 0 to 125.', whole=True),
    _between(_rows(68, 98, 101, 116, 117), 0, 1, 'Enter 0 or 1 as shown in the row note.', whole=True),
    _ages('D95:F96 D104:F105', 126),
    _between(_rows(SPOUSE_MARKETPLACE_START_ROW), 0, 125, 'Enter a whole age from 0 to 125, or leave blank.',
             whole=True, optional=True),
    _between('D102:F103', 0, 4, 'Enter a coverage code from 0 to 4.', whole=True),
    _share(_rows(55, 61, 69, 86, 89, 90, 91, 124, 126)),
    _minimum(_rows(12, *range(25, 28), *range(30, 39), 41, 42, 43, 44, 46, 47, 49, 51, 52, 56, 57, 59, 62,
                   *range(106, 116), *range(118, 121), 127, 128), 0, 'Enter zero or a positive number.'),
    _minimum('D122:F123', -1, 'Enter the income amount or −1 if unknown.'),
    _between('B75:B82', 1900, 9999, 'Enter a four-digit calendar year.', whole=True, optional=True),
    _minimum('C75:C82', 0, 'Enter zero or a positive expense.', optional=True),
    _between('B130', 2026, 9874, 'Enter a whole opening year from 2026 to 9874.', whole=True),
    _custom('B131', 'AND(ISNUMBER(B131),B131>=0,B131<1)', 'Enter a fee from 0% to less than 100%.'),
    _minimum('B132', -1, 'Enter inflation above −100%, or leave this blank.', strict=True, optional=True),
)

def _input_entry_rules():
    # A single plan-status check covers all amounts. Excel needs separate
    # rules for the fields a user can leave empty when a phase is unused.
    phase_ranges = set(_rows(*_PHASE_ROWS).split())
    for rule in _INPUT_RULES:
        areas = rule[0].split()
        clearable = [area for area in areas if area in phase_ranges]
        if not clearable:
            yield rule
            continue
        required = [area for area in areas if area not in phase_ranges]
        if required:
            yield (' '.join(required), *rule[1:])
        yield (' '.join(clearable), *rule[1:5],
               'Enter zero or a positive amount. Leave blank if the plan does not use it.', True)


RULES = {
    'Inputs': tuple(_input_entry_rules()),
    'Asset_Allocation': (
        (_block('A', fund_layout.PLAN_ROWS), 'list', None, f'{fund_layout.FUND_SHEET}!{_block("$A$", fund_layout.LISTED_ROWS, fund_layout.OWN_ROWS)}',
         None, 'Choose a fund from Fund_List. Add your own fund there first.', True),
        _between(' '.join(f'B{row}:E{row + fund_layout.PLAN_FUNDS - 1}' for row in fund_layout.MIX_ROWS), 0, 1,
                 'Enter a percentage from 0% to 100%, or leave it blank for 0%.', optional=True),
    ),
    fund_layout.FUND_SHEET: (
        _custom(_block('A', fund_layout.OWN_ROWS), f'ISTEXT(A{fund_layout.OWN_ROWS[0]})',
                'Type the ticker as text. Put an apostrophe before a number.', optional=True),
        _minimum(f'{_block("I", fund_layout.LISTED_ROWS)} {_block("D", fund_layout.OWN_ROWS)}', -1, 'Enter a return above −100%.', strict=True, optional=True),
        _minimum(' '.join((_block('J', fund_layout.LISTED_ROWS, end='L'), _block('F', fund_layout.OWN_ROWS, end='H'))), 0,
                 'Enter zero or a positive percentage.', optional=True),
        _custom(_block('E', fund_layout.OWN_ROWS), 'AND(ISNUMBER(E{0}),E{0}>=0,E{0}<1)'.format(fund_layout.OWN_ROWS[0]),
                'Enter a fund fee from 0% to less than 100%.', optional=True),
        (' '.join((_block('M', fund_layout.OWN_ROWS), _block('P', fund_layout.OWN_ROWS), _block('Q', fund_layout.LISTED_ROWS))), 'list', None, '"Y,N"',
         None, 'Choose Y or N.', True),
        (_block('N', fund_layout.OWN_ROWS), 'list', None, _block('$A$', fund_layout.LISTED_ROWS), None, 'Choose a listed fund.', True),
        _between(_block('O', fund_layout.OWN_ROWS), 0, fund_layout.MOST_CLOSENESS, 'Enter a number from 0 to 0.99.', optional=True),
    ),
    'Income_Targeting': (_ages('B5'), _minimum('B21 B36', 0, 'Enter zero or a positive amount.')),
    'Risk_Settings': (
        _between('B5', 0, 125, 'Enter a whole number of years from 0 to 125.', whole=True),
        _share('B6:B8'), _between('B9', 1, 2, 'Enter return convention 1 or 2.', whole=True),
        _minimum('B14:B26', -1, 'Enter a return of at least −100%.'),
        _between('B29', 1, 1000, 'Enter a whole number of paths from 1 to 1,000.', whole=True),
        _between('B30', 0, 4294967295, 'Enter a whole seed from 0 to 4,294,967,295.', whole=True),
        _minimum('B31 B33', 0, 'Enter zero or a positive number.'),
        _between('B32', 0, 1, 'Enter 0 for fixed inflation or 1 to vary prices.', whole=True),
        _custom('B34', 'AND(ISNUMBER(B34),B34>=0,B34<1)', 'Enter persistence from 0% to less than 100%.'),
        _minimum('B35:B36', -1, 'Enter inflation above −100%.', strict=True),
    ),
}


def staged_rule(staged: StagedInput, cells: str) -> tuple[str, str, str, int, int, str, bool]:
    """The entry rule of an input row with its own check, for the cells a person fills. What a blank needs of other rows is in ``staged_check``."""
    more = staged.more or '.'
    message = f'{staged.ask}, or leave it blank{more}' if staged.optional else f'{staged.ask}{more}'
    return _between(cells, staged.low, staged.high, message, whole=staged.whole, optional=staged.optional)


def _month_needed(row: int) -> str:
    """Return the Excel test of whether the earnings test needs the birth month of this row in some year of the plan.

    It does in the year a person with wages reaches full retirement age, if they claimed before it. The other cells are looked at
    only when each holds a number, so it is FALSE beside an entry that another check refuses. ``scenario`` has the same test.
    """
    full, joint = FULL_RETIREMENT_AGE, f'COUNTIF(B{WORKBOOK_HOUSEHOLD_PROFILE_ROW},"Joint")'  # 0 for an error in the cell
    if row == BIRTH_MONTH_ROWS[0]:
        # After the spouse's death the wages are all the primary's, and the benefit is the share of both.
        pair = f'IF(COUNT(B11,B54,B55,B126,B146)=5,IF(B54<{full},B55*(B44+B146)>0,AND(B44>0,OR(B11=1,B126>0))),FALSE)'
        return (f'IF(COUNT(B8,B10,B12,B13,B44,B45,B53)=7,AND(B8<{full},B45<{full},B10>{full},B53>={full},B12>0,B13>-1,'
                f'IF({joint},{pair},B44>0)),FALSE)')
    reached = f'B8+{full}-B9'  # the primary's age in the year the spouse reaches theirs
    return (f'IF(COUNT(B8,B9,B10,B11,B12,B13,B53,B54,B126,B146,B147)=11,AND(B9<{full},B147<{full},B146>0,B12>0,B13>-1,B11<>1,B126<1,'
            f'{reached}<B10,{reached}<=B53,{reached}<=B54),FALSE)')


def staged_check(staged: StagedInput) -> str:
    """Say what is wrong with such a row in the selected scenario, or OK. A spouse row is checked in a Joint plan only.

    It repeats the entry rule, which a paste can bypass. Each test looks at a cell's type before its value, so an
    error in the row or in the household profile gives a text and never an error.
    """
    cell, profile = f'B{staged.row}', f'B{WORKBOOK_HOUSEHOLD_PROFILE_ROW}'
    whole = f',{cell}=INT({cell})' if staged.whole else ''
    empty = f'{cell}=""'
    if staged.needed_with:
        unused = '+'.join(f'COUNTIF(B{row},">0")' for row in staged.needed_with)
        empty = f'AND({empty},{unused}=0)'
    if staged.row in BIRTH_MONTH_ROWS:
        empty = f'IF({empty},NOT({_month_needed(staged.row)}),FALSE)'
    blank = f'IF(ISTEXT({cell}),{empty},FALSE)' if staged.optional or staged.needed_with else 'FALSE'
    accepted = f'IF(ISNUMBER({cell}),AND({cell}>={staged.low},{cell}<={staged.high}{whole}),{blank})'
    message = f'"{staged.refusal}"'
    for benefit in BENEFITS:
        if benefit.basis == staged.row:
            # An amount at full retirement age is no use once the claim age is reached. COUNT and COUNTIF pass over an error.
            started = (f'IF(COUNT(B{benefit.age},B{benefit.claim_age})=2,'
                       f'AND({cell}=2,COUNTIF(B{benefit.amount},">0"),B{benefit.age}>=B{benefit.claim_age}),FALSE)')
            check = f'IF({accepted},IF({started},"{benefit.started}","OK"),{message})'
            return f'=IF(IF(ISTEXT({profile}),EXACT({profile},"Joint"),FALSE),{check},"OK")' if staged.joint_only else f'={check}'
    if staged.joint_only:
        message = f'IF(ISTEXT({profile}),IF(EXACT({profile},"Joint"),{message},"OK"),"OK")'
    return f'=IF({accepted},"OK",{message})'


def staged_status() -> str:
    """The first of those checks that is not OK, in the order of the rows."""
    status = '"OK"'
    for staged in reversed((*HSA_CHECKS, *STAGED)):
        status = f'IF(I{staged.row}<>"OK",I{staged.row},{status})'
    return f'={status}'


def append_rule(section: ET._Element, rule: tuple[str, str, str | None, object, object, str, bool]) -> None:
    """Write one entry rule to a sheet's list of them."""
    cells, kind, operator, first, last, message, optional = rule
    item = ET.SubElement(section, X + 'dataValidation', sqref=cells, type=kind,
                         allowBlank='1' if optional else '0', showErrorMessage='1', errorStyle='stop',
                         errorTitle='Check this input', error=message)
    if operator:
        item.set('operator', operator)
    ET.SubElement(item, X + 'formula1').text = str(first)
    if last is not None:
        ET.SubElement(item, X + 'formula2').text = str(last)


def apply(name: str, root: ET._Element, *, with_state_policy: bool = False,
          with_single_filing_profile: bool = False, with_irmaa_history: bool = False,
          with_multi_state_policy: bool = False, with_state_filing: bool = False,
          with_state_catalog: bool = False) -> None:
    """Attach the input rules for this worksheet and authored policy schema."""
    rules = RULES.get(name)
    if not rules:
        return
    if name == 'Inputs' and with_state_policy:
        row = WORKBOOK_JURISDICTION_ROW
        selected = f'D{row}'
        rule = _custom(f'{selected}:F{row}',
                                 f'AND(EXACT({selected},"{CALIFORNIA_POLICY.jurisdiction}"),'
                                 f'NOT(_xlfn.ISFORMULA({selected})))',
                                 'Enter CA for a full-year California household.')
        if with_multi_state_policy:
            policies = state_catalog.POLICIES if with_state_catalog else (CALIFORNIA_POLICY, FLORIDA_POLICY)
            message = ('Choose CA for California, FL for Florida or TX for Texas.' if with_state_catalog
                       else 'Choose CA for California or FL for Florida.')
            options = '"' + ','.join(policy.jurisdiction for policy in policies) + '"'
            if with_state_catalog:
                # The shared table prices every state it lists, so the list is the table's header.
                options, message = state_tax_table.state_codes(), state_tax_table.admission_note()
            rule = (_rows(row), 'list', None, options, None, message, False)
        rules = (*rules, rule)
    if name == 'Inputs' and with_single_filing_profile:
        row = WORKBOOK_HOUSEHOLD_PROFILE_ROW
        selected = f'D{row}'
        rule = _custom(f'{selected}:F{row}',
                                 f'AND(OR(EXACT({selected},"Joint"),EXACT({selected},"Single")),'
                                 f'NOT(_xlfn.ISFORMULA({selected})))',
                                 'Enter Joint or Single as text.')
        if with_state_filing:
            rule = (_rows(row), 'list', None, '"Joint,Single"', None,
                    'Choose Joint or Single.', False)
        rules = (*rules, rule)
    if name == 'Inputs' and with_irmaa_history:
        for entry in HISTORY:
            selected = f'D{entry.status}'
            rules = (*rules,
                     _custom(f'{selected}:F{entry.status}',
                             f'AND(OR(EXACT({selected},"MFJ"),EXACT({selected},"Single")),'
                             f'NOT(_xlfn.ISFORMULA({selected})))',
                             'Enter MFJ (married filing jointly) or Single as text.', optional=True),
                     _between(f'D{entry.year}:F{entry.year}', 2025, 9874, 'Enter the tax year on the return.',
                              whole=True, optional=True))
    validations = root.find(X + 'dataValidations')
    if validations is None:
        validations = ET.Element(X + 'dataValidations')
        later = ('hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter',
                 'rowBreaks', 'colBreaks', 'drawing', 'legacyDrawing', 'tableParts', 'extLst')
        following = next((node for node in root if ET.QName(node).localname in later), None)
        if following is None:
            root.append(validations)
        else:
            following.addprevious(validations)
    for rule in rules:
        append_rule(validations, rule)
    validations.set('count', str(len(validations)))


def core_input_checks(*, single_profile: str | None = None):
    """Mirror entry rules in the plan status because pasting can bypass Excel validation."""
    from openpyxl.utils.cell import range_boundaries

    checks = [('OR(NOT(ISTEXT(B7)),LEN(TRIM(B7))=0)', 'Enter a scenario name on Inputs')]
    for areas, kind, operator, first, last, _, _ in _INPUT_RULES:
        if kind == 'list':
            continue  # Asset_Allocation checks the chosen mixes, in the words both engines use.
        # Later account, healthcare and tax inputs have their own model checks.
        rows = [r for area in areas.split() if area.startswith('D')
                for r in range(range_boundaries(area)[1], min(69, range_boundaries(area)[3]) + 1)]
        expressions = []
        for row in rows:
            # B55 shows a blank share as 0, so check the entry itself.
            ref = 'INDEX(D55:F55,1,B4)' if row == 55 else f'B{row}'
            if kind == 'custom':
                expression = first.replace('D54', ref)
            else:
                conditions = [f'ISNUMBER({ref})']
                if kind == 'whole':
                    conditions.append(f'{ref}=INT({ref})')
                sign = '>' if operator == 'greaterThan' else '>='
                conditions.append(f'{ref}{sign}{first}')
                if last is not None:
                    conditions.append(f'{ref}<={last}')
                expression = 'AND(' + ','.join(conditions) + ')'
            if row in _PHASE_ROWS:
                # The selected phase requires pay and spending only in years that use them.
                # Check the input itself: a reference to an empty scenario cell may display as zero.
                expression = f'OR(ISBLANK(INDEX(D{row}:F{row},1,B4)),{expression})'
            if row == START_AGE_ROW:
                # A blank start age asks for the law's. IF leaves the age test out then: it is an error on an empty text.
                expression = f'IF(ISBLANK(INDEX(D{row}:F{row},1,B4)),TRUE(),{expression})'
            if single_profile is not None and row in (9, 11, 54, 55, 56, 57):
                # These inputs belong to the partnered scenario and its survivor branch.
                expression = f'IF({single_profile},TRUE(),{expression})'
            expressions.append(expression)
        if expressions:
            # Each IFERROR isolates bad pasted text or Excel errors to the relevant inputs.
            failing = 'NOT(IFERROR(AND(' + ','.join(expressions) + '),FALSE()))'
            first_row = rows[0]
            if rows == [START_AGE_ROW]:
                issue = (f'Enter a whole age from {YOUNGEST_START_AGE} to {OLDEST_START_AGE} on Inputs row {START_AGE_ROW}, '
                         'or leave it blank.')
            elif rows == [CLAIM_AGE_ROW]:
                issue = f'{CLAIM_AGE_ASK} on Inputs row {CLAIM_AGE_ROW}. {CLAIM_AGE_HELP}'
            elif len(rows) == 1:
                issue = f'Check Inputs row {first_row}'
            else:
                issue = _GROUP_MESSAGES.get(first_row, f'Check Inputs rows {first_row}–{rows[-1]}')
            checks.append((failing, issue))
    return checks


_GROUP_MESSAGES = {
    8: 'Check both birth years, the conversion end age and the plan horizon',
    11: 'Check the number of earners, Roth account type and withdrawal order on Inputs',
    12: 'Check for text or a negative amount in pay, savings, spending and income on Inputs',
    29: 'Check the first Roth tax year on Inputs',
    54: 'Check the age for survivor or long-term care costs on Inputs',
    55: 'Check the survivor’s share of Social Security, tax rate and early withdrawal percentages on Inputs',
}


def expense_check():
    result = '"OK"'
    for row in reversed(range(75, 83)):
        year, cost = f'B{row}', f'C{row}'
        year_ok = f'AND(ISNUMBER({year}),{year}=INT({year}),{year}>=1900,{year}<=9999)'
        cost_ok = f'OR({cost}="",AND(ISNUMBER({cost}),{cost}>=0))'
        valid = (f'IF({year}="",OR({cost}="",AND(ISNUMBER({cost}),{cost}=0)),'
                 f'AND({year_ok},{cost_ok}))')
        result = f'IF(IFERROR({valid},FALSE()),{result},"Check the year and cost on Inputs row {row}")'
    return f'=IF(COUNTA(B83:C83)>0,"Move one-time expenses to Inputs rows 75–82",{result})'
