"""Versioned entry locations for the ordered Plan Inputs editor."""

from collections.abc import Callable, Mapping
from dataclasses import dataclass
import re
from types import MappingProxyType
from typing import Any, TypedDict

from fund_layout import MIX_NAMES

SHEET = 'Plan Inputs'
MARKER = 'J1'
# The layouts of the published v1.7.0 and v1.8.0 workbooks, and the layout of every new build. The entries of v1.8.0 stand
# where a new build has them. A new build shows the two investment mixes by name; v1.8.0 has their numbers.
V1_VERSION = 'ordered-inputs-native-v1'
V2_VERSION = 'ordered-inputs-native-v2'
NATIVE_VERSION = 'ordered-inputs-native-v3'
# The mixes for working years and retirement, by Inputs row.
MIX_CHOICE_ROWS = (15, 16)
START_HERE = {
    'B8': ('Save a local copy, open the Summary tab and review the results for retirement at age 60. '
           'Macros are used to calculate simulations and must be turned on for this functionality.'),
    'B11': ('In the Plan Inputs tab, change the retirement age to 65. The Summary will say that the results are out of date. '
            'Select the Calculate plan button to update.'),
    'B12': 'Open Plan Inputs',
}
SECTION_START = 7
SHARED = frozenset((130, 131, 132))
NUMERIC_PHASE_INPUTS = (8, 9, 10, 12, 36, 37, 53)
# The savings that have a legal limit: the 401(k) contributions and those to an HSA. The build writes the limits beside them.
SAVING_LIMITS = (32, 34)
# The spouse's Marketplace credit start age uses the one free calculation row
# before the one-time expenses, so market trials clone it with rows 4-133.
SPOUSE_MARKETPLACE_START_ROW = 72


@dataclass(frozen=True)
class StagedInput:
    """An input row with its own entry check. No rule reads it yet, unless it is marked ``used``.

    ``carry`` is what an earlier workbook, which has no such cell, stands for; blank is ''. A Single plan stands for
    it too in a ``joint_only`` row, whatever the cell holds. ``style`` names the number format of its cells. The row
    accepts a number from ``low`` to ``high``, whole unless its style is a share or an amount, and a blank where the
    carry value is blank. A row with ``needed_with`` accepts a blank too, while each of those amounts is 0: a blank then
    stands for the carry value. A birth month accepts one only while the earnings test does not need it. ``ask`` says what
    to enter, and ``more`` is what else the refusal tells the person.
    """

    key: str
    row: int
    label: str
    unit: str
    note: str
    carry: int | str
    low: int
    high: int
    ask: str
    style: str = 'input'
    joint_only: bool = False
    used: bool = False
    needed_with: tuple[int, ...] = ()
    more: str = ''

    @property
    def whole(self) -> bool:
        """Whether the row accepts whole numbers only."""
        return self.style == 'input'

    @property
    def optional(self) -> bool:
        """Whether the row may be blank."""
        return self.carry == ''

    @property
    def refusal(self) -> str:
        """What the plan status and both engines say of a value the row does not accept."""
        return f'{self.ask} on {SHEET} row {ROWS[self.row]}{", or leave it blank" if self.optional else ""}{self.more}'


# Older design notes call the first five rows B17 to B21. Inputs rows 17 to 24 are the names of the investment
# return measures in both engines (as are 63 to 66, 134 and 135), so no input is on one of them.
RETURN_MEASURE_ROWS = frozenset((*range(17, 25), *range(63, 67), 134, 135))
_CHOICE = (1, 2, 'Enter 1 or 2')
_SHARE = (0, 1, 'Enter a percentage from 0% to 100%')
_MONTH = (1, 12, 'Enter a whole month from 1 to 12')
_AMOUNT = (0, 10 ** 12, 'Enter an amount from 0 to 1 trillion')
# The ages at which a person can claim a Social Security retirement benefit. A claim after 70 adds nothing to it.
CLAIM_AGE_ROW, SPOUSE_CLAIM_AGE_ROW = 45, 147
# The yearly benefit of each person at that age, and the share of both together that a survivor receives.
BENEFIT_ROW, SPOUSE_BENEFIT_ROW, SURVIVOR_SHARE_ROW = 44, 146, 55
YOUNGEST_CLAIM, OLDEST_CLAIM = 62, 70
CLAIM_AGE_ASK = f'Enter a whole Social Security claim age from {YOUNGEST_CLAIM} to {OLDEST_CLAIM}'
_NO_BENEFIT = 'With no benefit, enter 0 for it and any of these ages.'
CLAIM_AGE_HELP = (f'If you have claimed, enter your age then. If you claimed after {OLDEST_CLAIM}, or are over {OLDEST_CLAIM} '
                  f'and have not claimed, enter {OLDEST_CLAIM}. {_NO_BENEFIT}')
_SPOUSE_HELP = (f'If your spouse has claimed, enter the age then. If they claimed after {OLDEST_CLAIM}, or are over {OLDEST_CLAIM} '
                f'and have not, enter {OLDEST_CLAIM}. {_NO_BENEFIT}')
_CLAIM_AGE_NOTE = (f'Claimed after {OLDEST_CLAIM}, or over {OLDEST_CLAIM} and not claimed: {OLDEST_CLAIM}. '
                   'No benefit: 0 for the benefit and any of these ages.')
# Which age a benefit amount is for: the claim age, or full retirement age, where the plan applies the claim factor.
BASIS_ROW, SPOUSE_BASIS_ROW = 148, 149
AT_CLAIM_AGE, AT_FULL_RETIREMENT_AGE = 1, 2
# The birth month of each person. The earnings test needs it in the year a person reaches full retirement age. That is 67 for everyone
# born in 1960 or later (20 CFR 404.409), and people born earlier reached theirs before the first year of any plan.
BIRTH_MONTH_ROWS, FULL_RETIREMENT_AGE = (150, 151), 67
_MONTH_NOTE = (f'1 to 12. Needed for a claim before {FULL_RETIREMENT_AGE} with wages in the year of age {FULL_RETIREMENT_AGE}: '
               'the earnings test counts the months before this one. Blank = not needed.')
_BASIS_HELP = ' if there is no benefit.'
_BASIS_NOTE = ('1 = the amount at the claim age. 2 = the amount at full retirement age, then adjusted for the claim age. '
               'If benefits have started: 1. Blank = no benefit.')
STAGED = (
    StagedInput('hsa_coverage', 143, 'Health plan coverage for HSA savings', '1 or 2',
                '1 = self-only. 2 = family. It sets how much you can save to an HSA each year. Blank uses family for Joint, '
                'self-only for Single and, if you own the HSA, after a death.', '', *_CHOICE, used=True),
    StagedInput('hsa_share_before_medicare', 144, 'HSA-qualified share of healthcare cost, pre-Medicare', '%',
                'Share of this yearly budget your HSA can cover. 0% means the HSA pays none of this budget.', 0, *_SHARE,
                'percent', used=True),
    StagedInput('hsa_share_with_medicare', 145, 'HSA-qualified share of healthcare cost, age 65+', '%',
                'Share of this yearly budget your HSA can cover. 0% means the HSA pays none of this budget.', 0, *_SHARE,
                'percent', used=True),
    StagedInput('spouse_benefit_amount', SPOUSE_BENEFIT_ROW, 'Spouse Social Security benefit in opening-year dollars', "today's $",
                'Joint only. Enter the yearly benefit before the next January increase, and before anything is withheld for wages. '
                'The basis row below says which age it is for. '
                'None: 0.', 0, *_AMOUNT, 'money',
                joint_only=True, used=True),
    StagedInput('spouse_claim_age', SPOUSE_CLAIM_AGE_ROW, 'Spouse Social Security claim age', 'years',
                f'Joint only. Enter {YOUNGEST_CLAIM} to {OLDEST_CLAIM}. If your spouse has claimed, the age then. {_CLAIM_AGE_NOTE}', 67,
                YOUNGEST_CLAIM, OLDEST_CLAIM, CLAIM_AGE_ASK, joint_only=True, more=f'. {_SPOUSE_HELP}', used=True),
    StagedInput('primary_benefit_basis', BASIS_ROW, 'Primary Social Security benefit basis', '1 or 2', _BASIS_NOTE, '', *_CHOICE,
                used=True, more=_BASIS_HELP, needed_with=(BENEFIT_ROW,)),
    StagedInput('spouse_benefit_basis', SPOUSE_BASIS_ROW, 'Spouse Social Security benefit basis', '1 or 2',
                f'Joint only. {_BASIS_NOTE}', '', *_CHOICE, joint_only=True, used=True, more=_BASIS_HELP,
                needed_with=(SPOUSE_BENEFIT_ROW,)),
    StagedInput('primary_birth_month', BIRTH_MONTH_ROWS[0], 'Your birth month', 'month', _MONTH_NOTE, '', *_MONTH, used=True,
                more=f' unless you claim Social Security before {FULL_RETIREMENT_AGE} and have wages in the year you reach '
                     f'{FULL_RETIREMENT_AGE}.'),
    StagedInput('spouse_birth_month', BIRTH_MONTH_ROWS[1], 'Spouse birth month (Joint only)', 'month', f'Joint only. {_MONTH_NOTE}', '',
                *_MONTH, joint_only=True, used=True,
                more=f' unless your spouse claims Social Security before {FULL_RETIREMENT_AGE} and has wages in the year they reach '
                     f'{FULL_RETIREMENT_AGE}.'),
    StagedInput('primary_prior_sponsor_wages', 152,
                'Primary opening-year Social Security wages from this employer (W-2 box 3)', '$',
                'For the catch-up test from age 50. Use the employer that sponsors the 401(k) plan. Enter 0 for no wages. '
                "Blank uses this year's salary.", '', *_AMOUNT, 'money', used=True),
    StagedInput('spouse_prior_sponsor_wages', 153,
                'Spouse opening-year Social Security wages from this employer (W-2 box 3)', '$',
                'Joint only. For the catch-up test from age 50. Use the employer that sponsors the 401(k) plan. Enter 0 for no '
                "wages. Blank uses this year's salary.", '', *_AMOUNT, 'money', joint_only=True, used=True),
)
# Two older rows that move the money of an HSA in both healthcare modes, so each has the same kind of check. The owner of a
# Single plan has a check of its own.
HSA_CHECKS = (
    StagedInput('hsa_owner', 121, 'HSA account owner', '',
                '1 = you own it, 2 = your spouse does. Used in both healthcare modes.', 1, *_CHOICE, joint_only=True,
                used=True, needed_with=(31, 34)),
    StagedInput('hsa_share_of_care', 124, 'HSA-qualified share of long-term care', '',
                'Share of long-term care costs your HSA can cover. 0% means the HSA pays none of this care.', 0, *_SHARE,
                'percent', used=True),
)
# Inputs column I holds the check of each of these rows and row 154 their status. Rows 155 to 159 are for
# notices (plan_notices.ROWS) and row 160 for what the report pages show of them.
STAGED_STATUS_ROW = 154
# What the status column of Plan Inputs says beside each of them that no rule uses. The task that first uses a row marks it.
NOT_USED_YET = 'Not used yet'
# The age required withdrawals start. Blank asks for the age the law sets.
START_AGE_ROW = 67
# The Inputs rows both readers keep blank when the entry is blank: the start age, the dated Medicare returns and those
# staged rows.
OPTIONAL_BLANKS = (START_AGE_ROW, 122, 123, 138, 139, 140, 141, *(staged.row for staged in STAGED if staged.optional))
CARRY = {f'{column}{staged.row}': staged.carry for staged in STAGED for column in 'DEF'}
# What the example of a new build enters there: its one benefit is the amount at the claim age.
EXAMPLE_STAGED = {**CARRY, **{f'{column}{BASIS_ROW}': AT_CLAIM_AGE for column in 'DEF'}}


@dataclass(frozen=True)
class Benefit:
    """The ``Inputs`` rows of one person's Social Security: the yearly amount, the claim age, which age the amount is for, and
    the person's age in the opening year."""

    amount: int
    claim_age: int
    basis: int
    age: int

    @property
    def started(self) -> str:
        """What the plan status and the reader say of an amount at full retirement age when the claim age is reached by the opening year.

        Such a benefit need not be paid yet: the claim can be later in that year, or not made by someone over 70.
        """
        return (f'Enter 1 on {SHEET} row {ROWS[self.basis]}, and on row {ROWS[self.amount]} the yearly amount before any is withheld for wages, '
                'or at claim age if not claimed yet. That age is reached by the opening year.')


BENEFITS = (Benefit(BENEFIT_ROW, CLAIM_AGE_ROW, BASIS_ROW, 8), Benefit(SPOUSE_BENEFIT_ROW, SPOUSE_CLAIM_AGE_ROW, SPOUSE_BASIS_ROW, 9))


def staged_values(entered: Mapping[int, object], *, joint: bool) -> dict[int, object]:
    """What each staged row stands for in one scenario, from the rows its workbook or saved record holds."""
    return {staged.row: entered.get(staged.row, staged.carry) if joint or not staged.joint_only else staged.carry
            for staged in STAGED}


SECTIONS = (
    ('Household and plan dates', (130, 136, 137, 7, 8, 150, 9, 151, 10, 53)),
    ('Pay and retirement income', (11, 12, 44, 45, 146, 147, 148, 149)),
    ('Savings and contributions', (25, 26, 27, 31, 32, 33, 34, 35, 121, 143, 152, 153)),
    ('Spending and healthcare', (36, 37, 42, 43, 144, 145, 138, 140, 122, 139, 141, 123)),
    ('Review your plan', ()),
    ('Investment and cost assumptions', (15, 16, 13, 14, 131, 132, 41)),
    ('Other income and housing details', (52, 86, 87, 88, 46, 89, 38, 39, 40, 126)),
    ('Account access, withdrawals and taxes',
     (28, 29, 30, 51, 97, 90, 91, 92, 93, 94, 95, 96, 98, 48, 47, 49, 50, 67, 68, 69, 61, 127, 128)),
    ('Detailed healthcare', (*range(101, 121), 62, SPOUSE_MARKETPLACE_START_ROW)),
    ('Survivor and long-term care', (*range(54, 61), 124)),
    ('One-time expenses', ()),
)


LABELS = {
    130: 'Opening year', 8: 'Your birth year', 9: 'Spouse birth year (Joint only)',
    10: 'Retirement age', 53: 'Plan through age', 11: 'Number of wage earners',
    32: 'Annual pre-tax 401(k) contributions', BENEFIT_ROW: 'Your Social Security, annual benefit',
}
# The unit of each row. A row with a text entry has none. A new row needs a unit here before the page can be written.
UNITS: Mapping[int, str] = {
    **dict.fromkeys((7, 136, 137, 138, 139), ''),
    **dict.fromkeys((25, 26, 27, 30, 31, 51, 122, 123, 127, 128, 152, 153), '$'),
    **dict.fromkeys((12, 32, 33, 34, 35, 36, 37, 42, 43, 44, 46, 47, 49, 52, 59, 62, *range(106, 116), 118, 119, 120, 146), "today's $"),
    38: '$ per year',    # the one yearly amount that does not grow with prices
    **dict.fromkeys((13, 14, 41, 55, 56, 57, 61, 69, 86, 89, 90, 91, 124, 126, 131, 132, 144, 145), '%'),
    60: 'years',
    **dict.fromkeys((10, 45, 50, 53, 54, 58, 67, 72, 87, 88, 95, 96, 104, 105, 147), 'age'),
    **dict.fromkeys((8, 9, 29, 39, 92, 93, 94, 130, 140, 141), 'year'),
    **dict.fromkeys((150, 151), 'month'),
    40: 'months',
    **dict.fromkeys((11, 28, 48, 97, 121, 143, 148, 149), '1 or 2'),
    **dict.fromkeys((68, 98, 101, 116, 117), '0 or 1'),
    **dict.fromkeys((15, 16, 102, 103), 'code'),
}
_SHARED_NOTE = 'Shared by all scenarios.'
MEDICARE_YEARS = ('Needed only when someone has Medicare in the first two plan years. '
                  'With yearly budgets that is anyone retired and 65 or over.')
NOTES = {
    130: f'Enter the year your opening ages and balances apply to. {_SHARED_NOTE}',
    131: f'Enter what an adviser or the account charges a year. Do not enter fund fees here: each fund’s own fee is taken off its return. {_SHARED_NOTE}',
    132: f'Enter a rate for medical costs or leave blank to use general inflation. {_SHARED_NOTE}',
    8: 'Enter the year you were born. The plan uses the age you reach in the opening year.',
    9: 'Joint only. The plan uses the age your spouse reaches in the opening year.',
    26: 'Enter the pre-tax balance of the owner selected under Account access, withdrawals and taxes.',
    BENEFIT_ROW: ('Enter your own yearly benefit before the next January increase, and before anything is withheld for wages. '
                  'The basis row below says which age it is for. No benefit: 0. A spouse’s benefit has its own row.'),
    CLAIM_AGE_ROW: (f'Enter {YOUNGEST_CLAIM} to {OLDEST_CLAIM}. If you have claimed, your age then. {_CLAIM_AGE_NOTE} '
                    'In a Joint plan it still sets when a survivor’s benefit starts.'),
    46: 'Enter outside tax-exempt interest. Set the share paid in cash below.',
    48: 'Use 1 for taxable first or 2 to use traditional savings up to the income ceiling.',
    52: 'Enter yearly taxable income apart from wages. Set its cash share and ages below.',
    86: 'Enter 100% if all of the other taxable income is available to spend.',
    88: 'Use the same start and end age for a one-year payment.',
    95: 'Enter the confirmed withdrawal age. Use 126 when access is unconfirmed.',
    96: 'Joint only. Enter the confirmed withdrawal age, or 126 when access is unconfirmed.',
    **dict.fromkeys((102, 103), '0 None, 1 Marketplace, 2 Other, 3 COBRA. See the Input reference for 4.'),
    **dict.fromkeys((108, 109), 'Enter yearly basic Medicare premiums. See the Input reference.'),
    **dict.fromkeys((116, 117), 'Use 1 if eligible or 0 otherwise. See the Input reference.'),
    **dict.fromkeys((138, 139), f'{MEDICARE_YEARS} Enter MFJ or Single, as on that return.'),
    **dict.fromkeys((140, 141), f'{MEDICARE_YEARS} Enter the year on that return.'),
    **dict.fromkeys((122, 123), f'{MEDICARE_YEARS} Enter adjusted gross income plus tax-exempt interest, '
                                  'and 0 only if it was 0.'),
}
VISIBLE_AREAS = re.compile(r'Inputs rows? (\d+)(?:[–-](\d+))?')
EDITOR_INSTRUCTIONS = re.compile(r'\b(on|in|return to) Inputs\b')


def _positions() -> tuple[dict[str, int], dict[int, int]]:
    """Give each section a heading and put its fields directly below it."""
    headings = {}
    rows = {}
    current = SECTION_START
    for title, fields in SECTIONS:
        headings[title] = current
        for offset, canonical in enumerate(fields, 1):
            rows[canonical] = current + offset
        current += 1 + max(1, len(fields))
    return headings, rows


HEADINGS, ROWS = _positions()
EXPENSE_HEADING = HEADINGS['One-time expenses']
EXPENSE_FIRST = EXPENSE_HEADING + 2
EXPENSE_EXAMPLE = (
    'Example: Roof replacement in 2032 for $12,000. Enter a cost in opening-year dollars. '
    'The planner adjusts it for inflation and uses it in every scenario that includes that year.'
)


def _entry_map(rows: Mapping[int, int], expense_first: int) -> dict[str, str]:
    """Map each logical entry cell of Inputs to its visible cell on Plan Inputs."""
    return {
        'B4': 'B4',
        **{f'{column}{source}': f'{column}{target}'
           for source, target in rows.items() for column in ('B' if source in SHARED else 'DEF')},
        **{f'{column}{row}': f'{column}{expense_first + row - 75}'
           for row in range(75, 83) for column in 'ABC'},
    }


ENTRIES = _entry_map(ROWS, EXPENSE_FIRST)
# Where the v1.7.0 workbook keeps its entries: the first visible row of each section, and the Inputs rows in order.
# This is a record of a published file. A change to SECTIONS never changes it.
_V1_ROWS = {
    source: first + offset for first, sources in (
        (8, (130, 136, 137, 7, 8, 9, 10, 53)),
        (17, (11, 12, 44, 45)),
        (22, (25, 26, 27, 31, 32, 33, 34, 35)),
        (31, (36, 37, 42, 43)),
        (38, (15, 16, 13, 14, 131, 132, 41)),
        (46, (52, 86, 87, 88, 46, 89, 38, 39, 40, 126)),
        (57, (28, 29, 30, 51, 97, 90, 91, 92, 93, 94, 95, 96, 98, 48, 47, 49, 50, 67, 68, 69, 61, 127, 128)),
        (81, (*range(101, 122), 62, 138, 140, 122, 139, 141, 123, 124, 72)),
        (112, tuple(range(54, 61))),
    ) for offset, source in enumerate(sources)
}
V1_ENTRIES = _entry_map(_V1_ROWS, 121)
LAYOUTS: Mapping[str, Mapping[str, str]] = {V1_VERSION: V1_ENTRIES, V2_VERSION: ENTRIES, NATIVE_VERSION: ENTRIES}
# The ages of Inputs whose visible cell holds a birth year. The v1 cells hold the age itself.
BIRTH_YEARS: Mapping[str, frozenset[str]] = {
    V1_VERSION: frozenset(), **dict.fromkeys((V2_VERSION, NATIVE_VERSION),
                                            frozenset(f'{column}{row}' for column in 'DEF' for row in (8, 9)))}
# The entries of Inputs whose visible cell holds the name of a mix.
MIX_CHOICES: Mapping[str, frozenset[str]] = {
    V1_VERSION: frozenset(), V2_VERSION: frozenset(),
    NATIVE_VERSION: frozenset(f'{column}{row}' for column in 'DEF' for row in MIX_CHOICE_ROWS)}
OLDEST_AGE = 125
# The opening years the workbook accepts, so that the last age still has a year of four digits.
OPENING_YEARS = (2026, 9999 - OLDEST_AGE)
# What the example enters, for an edit that is written with no workbook at hand.
EXAMPLE_ENTRIES: Mapping[str, object] = {
    'B130': 2026, **{f'{column}{row}': year for column in 'DEF' for row, year in ((8, 1991), (9, 1993))}}


class Layout(TypedDict):
    """Whether a workbook has the ordered editor, and which layout version places its entries."""

    ordered: bool
    version: str


def layout_of(workbook: Any) -> Layout:
    """Read a workbook's layout from its sheets and its marker. An editor with an unknown marker is refused."""
    if SHEET not in workbook.parts:
        return {'ordered': False, 'version': NATIVE_VERSION}
    return {'ordered': True, 'version': known_version(workbook['Inputs'][MARKER].value)}


def known_version(marker: object) -> str:
    """Take a marker as the layout version it names, or refuse it."""
    if not isinstance(marker, str) or marker not in LAYOUTS:
        raise ValueError(f'{SHEET} has an unknown layout version {marker!r}.')
    return marker


def age_or_birth_year(value: object, opening_year: object) -> object:
    """Turn a birth year into the age reached in the opening year, or that age back. All but numbers stay as they are."""
    if (isinstance(value, bool) or not isinstance(value, (int, float))
            or isinstance(opening_year, bool) or not isinstance(opening_year, (int, float))):
        return value
    return opening_year - value


def entered(values: Mapping[str, object], version: str, held: Mapping[str, object] = EXAMPLE_ENTRIES) -> dict[str, object]:
    """Write edits of Inputs as its visible cells hold them: an age as a birth year where the layout asks for one.

    An edit of Inputs names ages, so one of the opening year alone keeps the ages of the ``held`` entries, whose birth
    years then move with it. A person who changes the opening year on Plan Inputs changes the ages.
    """
    found, was, now = dict(values), held.get('B130'), values.get('B130', held.get('B130'))
    for source in sorted(BIRTH_YEARS[version]):
        if source in values:
            found[source] = age_or_birth_year(values[source], now)
        elif was != now and held.get(source) not in (None, ''):
            found[source] = age_or_birth_year(age_or_birth_year(held[source], was), now)
    return found | {source: mix_name(values[source]) for source in MIX_CHOICES[version] & values.keys()}


def mix_name(number: object) -> object:
    """The name of the mix that a number of Inputs stands for. Anything else is given back as it is."""
    known = isinstance(number, (int, float)) and not isinstance(number, bool) and number in range(1, len(MIX_NAMES) + 1)
    return MIX_NAMES[int(number) - 1] if known and isinstance(number, (int, float)) else number


def absolute_coordinate(address: str) -> str:
    """Anchor the column and row of an address from the field map."""
    found = re.fullmatch(r'([A-Z]+)([0-9]+)', address)
    if found is None:
        raise ValueError(f'Invalid input address {address!r}.')
    return f'${found[1]}${found[2]}'


def relay(address: str, version: str = NATIVE_VERSION) -> str:
    """Forward a literal to the calculation grid while retaining an empty entry.

    A birth year goes there as the age reached in the opening year. Anything but two numbers goes as it is, so that
    a text is still refused as a text and a bad opening year causes no error in a cell. The name of a mix goes as its number.
    """
    source = f"'{SHEET}'!{absolute_coordinate(LAYOUTS[version][address])}"
    value = source
    if address in BIRTH_YEARS[version]:
        value = f'IF(COUNT({source},$B$130)=2,$B$130-{source},{source})'
    elif address in MIX_CHOICES[version]:
        names = '{' + ','.join(f'"{name}"' for name in MIX_NAMES) + '}'
        places = '{' + ','.join(str(place) for place in range(1, len(MIX_NAMES) + 1)) + '}'
        value = f'IF(SUMPRODUCT(--EXACT({source},{names}))=1,SUMPRODUCT(EXACT({source},{names})*{places}),{source})'
    return f'=IF(ISBLANK({source}),"",{value})'


_LITERAL_CHECK = re.compile(r'(?<=ISFORMULA\()(?:Inputs!)?(\$?[A-Z]+\$?\d+)\)')
_BLANK_SCENARIO = re.compile(r'ISBLANK\(INDEX\((D\d+):F\d+,1,B4\)\)')


def entry_checks(formula: str, version: str = NATIVE_VERSION) -> str:
    """Check the editable source for literal-only and optional scenario inputs."""
    def physical(match: re.Match[str]) -> str:
        """Keep schema and formula checks on calculation cells in place."""
        target = LAYOUTS[version].get(match[1].replace('$', ''))
        return f"'{SHEET}'!{absolute_coordinate(target)})" if target else match[0]

    checks = _LITERAL_CHECK.sub(physical, formula)
    return _BLANK_SCENARIO.sub(lambda match: f'{match[0][8:-1]}=""', checks)


def visible_issue(match: re.Match[str]) -> str:
    """Point a validation message at the relevant visible input or section."""
    first = int(match[1])
    if 75 <= first <= 82:
        return 'One-time expenses'
    if match[2] or first not in ROWS:
        return SHEET
    return f'{SHEET} row {ROWS[first]}'


def visible_rows(text: str) -> str:
    """Name in a text the rows of the editable sheet in place of the rows of ``Inputs``."""
    return VISIBLE_AREAS.sub(visible_issue, text)


def editor_instructions(text: str) -> str:
    """Point user-facing instructions at the editable sheet."""
    return EDITOR_INSTRUCTIONS.sub(lambda match: f'{match[1]} {SHEET}', text)


def age_formula(source: int) -> str:
    """Return the text beside a birth year: the age the person reaches in the opening year, for the scenario in use.

    It is empty while an entry it needs is not valid, and beside the spouse's year unless the plan is Joint. COUNT and COUNTIF
    pass over an entry that is not a number, or is an error. It reads the entry itself and not the active value in column B,
    which turns an error into a blank.
    """
    row, opening = ROWS[source], f'B{ROWS[130]}'
    born, (first, last) = f'INDEX(D{row}:F{row},1,$B$4)', OPENING_YEARS
    tests = [f'COUNT($B$4,{opening})=2', f'AND(OR($B$4=1,$B$4=2,$B$4=3),{opening}=INT({opening}),{opening}>={first},{opening}<={last})',
             f'COUNT({born})=1', f'AND({born}=INT({born}),{born}<={opening},{opening}-{born}<={OLDEST_AGE})']
    if source == 9:
        tests.insert(0, f'COUNTIF(B{ROWS[137]},"Joint")=1')
    return ''.join(f'IF({test},' for test in tests) + f'"Age "&({opening}-{born})&" in "&{opening}' + ',"")' * len(tests)


def configure(put: Callable[[str, str, object, str | None], None], values: Mapping[str, object],
              template: Callable[[str], object], *, ready: str = '"Ready to review"',
              beside: Mapping[str, str] = MappingProxyType({})) -> None:
    """Author the visible form and move its individual entry values out of the model grid.

    ``ready`` is the Excel text A3 shows for a plan with no error, and ``beside`` the status cells that show a notice.
    """
    def front(address: str, value: object, style: str) -> None:
        """Write a cell to the visible input sheet."""
        put(SHEET, address, value, style)

    def value(address: str) -> object:
        """Read authored values first, then labels and units from the template."""
        return values[address] if address in values else template(address)

    front('A1', 'Set up your plan', 'report_title')
    front('A2', 'Choose a scenario and work through the first four sections. Then open Summary.', 'report_body')
    front('A3', '=IF(Inputs!B70>0,' + ready + ',IF(Inputs!B71<>"OK",Inputs!B71,'
          'IF(Inputs!B129<>"OK",Inputs!B129,IF(Inputs!B133<>"OK",Inputs!B133,'
          'IF(Inputs!B84<>"OK",Inputs!B84,IF(Inputs!B99<>"OK",Inputs!B99,'
          f'IF(Inputs!B125<>"OK",Inputs!B125,Inputs!B{STAGED_STATUS_ROW})))))))', 'report_caption')
    front('A4', 'Scenario to view or edit (1–3)', 'report_section')
    front('C4', '=IFERROR(LEFT(Inputs!B7,31)&" · "&Inputs!B136&" · "&Inputs!B137,'
          '"Choose a scenario")', 'report_caption')
    front('G4', 'Open Summary', 'report_link')
    front('A5', 'Household and plan dates', 'report_link')
    front('B5', 'Section index', 'report_link')
    front('C5', 'Savings and contributions', 'report_link')
    front('E5', 'Advanced inputs', 'report_link')
    front('G5', 'One-time expenses', 'report_link')
    for cell, label in zip('ABCDEFGH', ('Assumption', 'Active value', 'Units', 'Scenario 1', 'Scenario 2', 'Scenario 3', 'Notes',
                                       'Status'), strict=True):
        front(f'{cell}6', label, 'report_table_head')
    for staged in STAGED:
        if not staged.used:
            front(f'H{ROWS[staged.row]}', NOT_USED_YET, 'report_caption')
    for address, notice in beside.items():
        front(address, notice, 'report_caption')
    for source in SAVING_LIMITS:
        front(f'H{ROWS[source]}', '', 'report_caption')
    for source in (8, 9):
        front(f'H{ROWS[source]}', f'={age_formula(source)}', 'report_caption')
    front('J7', 'Find a section', 'report_section')
    for index, label in enumerate(HEADINGS, 8):
        front(f'J{index}', label, 'report_link')
    for label, row in HEADINGS.items():
        front(f'A{row}', label, 'detail_band')
    front(f"A{HEADINGS['Review your plan'] + 1}", 'Open Summary', 'report_link')

    for source, target in ROWS.items():
        front(f'A{target}', LABELS.get(source, value(f'A{source}')), 'label')
        front(f'C{target}', UNITS[source], 'report_caption')
        front(f'G{target}', NOTES.get(source, value(f'G{source}') or ''), 'report_caption')
        if source not in SHARED:
            active = f'Inputs!B{source}'
            entry = f'INDEX(D{target}:F{target},1,$B$4)'
            if f'D{source}' in BIRTH_YEARS[NATIVE_VERSION]:
                active = entry  # Inputs holds the age this year gives.
            if source in NUMERIC_PHASE_INPUTS:
                active = f'IFERROR(IF(OR(ISBLANK({entry}),{entry}=""),"",{active}),"")'
            if source in MIX_CHOICE_ROWS:
                active = f'IFERROR(INDEX({{{",".join(chr(34) + name + chr(34) for name in MIX_NAMES)}}},{active}),"")'
            front(f'B{target}', f'={active}', 'input_active')
    for column, label in zip('ABC', ('Expense', 'Year', 'Cost in opening-year dollars'), strict=True):
        front(f'{column}{EXPENSE_HEADING + 1}', label, 'report_table_head')
    front(f'G{EXPENSE_HEADING + 1}', 'Shared across all scenarios', 'report_section')
    front(f'G{EXPENSE_FIRST}', EXPENSE_EXAMPLE, 'report_body')
    opening = value('B130')
    for source, target in ENTRIES.items():
        entry = age_or_birth_year(value(source), opening) if source in BIRTH_YEARS[NATIVE_VERSION] else value(source)
        if source in MIX_CHOICES[NATIVE_VERSION]:
            entry = mix_name(entry)
        front(target, '' if entry is None else entry, 'input')
        put('Inputs', source, relay(source), None)
    # Excel INDEX returns zero for an empty literal cell. Keep that numeric
    # result for the model while the relay preserves blank-versus-zero validation.
    for row in NUMERIC_PHASE_INPUTS:
        selected = f'INDEX($D{row}:$F{row},1,$B$4)'
        put('Inputs', f'B{row}', f'=IF({selected}="",0,{selected})', None)
    for address in ('B71', 'B84', 'B129', 'B142'):
        checks = values[address]
        if not isinstance(checks, str) or not checks.startswith('='):
            raise ValueError(f'Missing input check {address}')
        visible_checks = visible_rows(entry_checks(checks))
        visible_checks = editor_instructions(visible_checks)
        visible_checks = visible_checks.replace('on One-time expenses', 'in One-time expenses')
        put('Inputs', address, visible_checks, None)
    put('Inputs', MARKER, NATIVE_VERSION, 'note')


def literal_location(address: str, *, ordered: bool, version: str = NATIVE_VERSION) -> tuple[str, str]:
    """Find an editable field, retaining legacy and non-entry locations."""
    if ordered and address in LAYOUTS[version]:
        return SHEET, LAYOUTS[version][address]
    return 'Inputs', address


def fixture_entries(values: Mapping[str, object], version: str = NATIVE_VERSION) -> dict[str, object]:
    """Translate canonical edits of the example for disposable QA fixtures."""
    return {LAYOUTS[version][address]: value for address, value in entered(values, version).items()}


def held_entries(version: str, visible: Callable[[str], object]) -> dict[str, object]:
    """The opening year and birth years a workbook holds, by Inputs address. ``visible`` gives the value of a Plan Inputs cell."""
    return {address: visible(LAYOUTS[version][address]) for address in ('B130', *sorted(BIRTH_YEARS[version]))}


def route_entries(overrides: dict, *, ordered: bool, held: Mapping[str, object], version: str = NATIVE_VERSION) -> dict:
    """Translate logical fixture edits for a workbook with the ordered editor, which has the ``held`` entries.

    They are ``held_entries`` of the workbook the edits are for, or ``EXAMPLE_ENTRIES`` where that is the example.
    """
    if not ordered or 'Inputs' not in overrides:
        return overrides
    result = {sheet: dict(cells) for sheet, cells in overrides.items() if sheet != 'Inputs'}
    for address, value in entered(overrides['Inputs'], version, held).items():
        sheet, cell = literal_location(address, ordered=ordered, version=version)
        target = result.setdefault(sheet, {})
        if cell in target:
            raise ValueError(f'Duplicate edit for {sheet}!{cell}.')
        target[cell] = value
    return result
