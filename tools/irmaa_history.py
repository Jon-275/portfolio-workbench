"""The two past tax returns that the Medicare surcharge of the first two plan years tests, in both healthcare modes."""

from collections.abc import Mapping
from dataclasses import dataclass
from math import isfinite

from filing_profile import PROFILE_ROW

Cell = int | float | str | None
HISTORY_CHECK_ROW = 142
HISTORY_LABEL = 'Medicare return history check'
FILING_STATUSES = ('MFJ', 'Single')
# With yearly healthcare budgets everyone retired has Medicare from this age. With costs by person rows 104 and 105 give the age.
MEDICARE_AGE = 65


@dataclass(frozen=True)
class ReturnRows:
    """Scenario input coordinates for one Medicare lookback return."""

    magi: int
    status: int
    year: int
    year_offset: int
    name: str


HISTORY = (
    ReturnRows(122, 138, 140, -1, 'return before the opening year'),
    ReturnRows(123, 139, 141, 0, 'opening-year return'),
)
HISTORY_ENTRY_ROWS = tuple(sorted(row for entry in HISTORY for row in (entry.status, entry.year)))


def selector_formula(row: int) -> str:
    """Return a selector that keeps an empty stored value visibly empty."""
    source = f'INDEX($D${row}:$F${row},1,$B$4)'
    return f'=IF(ISBLANK({source}),"",{source})'


def covered_beneficiaries(inputs: Mapping[int, Cell], step: int, *, end_age: int) -> tuple[int, int]:
    """Say who of the two has Medicare in a plan year: alive, retired and from the start age of the healthcare mode."""
    age = int(inputs[8]) + step
    if age < int(inputs[10]) or age > end_age:
        return 0, 0
    primary_start, spouse_start = (int(inputs[row]) if inputs[101] == 1 else MEDICARE_AGE for row in (104, 105))
    primary = int(primary_start < 126 and age >= primary_start)
    if inputs.get(PROFILE_ROW) == 'Single' or age > int(inputs[54]):
        return primary, 0
    spouse = int(spouse_start < 126 and int(inputs[9]) + step >= spouse_start)
    return primary, spouse


def projected_return_status(inputs: Mapping[int, Cell], step: int) -> str | None:
    """Choose the filed status for the return two years before the premium year."""
    if step <= len(HISTORY):
        status = inputs.get(HISTORY[step - 1].status)
        return status if status in FILING_STATUSES else None
    lookback = step - 2
    single = inputs.get(PROFILE_ROW) == 'Single' or int(inputs[8]) + lookback > int(inputs[54])
    return 'Single' if single else 'MFJ'


def older_return_status(inputs: Mapping[int, Cell], step: int, *, covered: bool) -> str | None:
    """Give the lookback return's status for a workbook that has no dated return history.

    This is the formula of the ledger field ``healthcare.irmaa_lookback_filing_status`` in every layout
    before the dated history, which the v1.7.0 engine read as a saved cell: blank in a year
    when nobody has Medicare; otherwise Single for a one-person household, or when the
    primary's age two years before the premium year is past the age at first death, and joint
    if not. The two returns before the first plan year follow the same rule, so a couple's
    are joint unless the first death came first.
    """
    if not covered:
        return None
    single = inputs.get(PROFILE_ROW) == 'Single' or int(inputs[8]) + step - 2 > int(inputs[54])
    return 'Single' if single else 'MFJ'


def record_error(magi: Cell, filing: Cell, year: Cell, expected_year: int, beneficiaries: int) -> str | None:
    """Name the invalid field only when Medicare coverage uses the record."""
    if beneficiaries == 0:
        return None
    if filing not in FILING_STATUSES:
        return 'status'
    if beneficiaries == 2 and filing != 'MFJ':
        return 'joint'
    if type(magi) not in (int, float) or not isfinite(magi) or magi < 0:
        return 'magi'
    if type(year) not in (int, float) or year != expected_year:
        return 'year'
    return None


def error_row(entry: ReturnRows, kind: str) -> int:
    """Return the ``Inputs`` row that an error of ``record_error`` is about."""
    return {'magi': entry.magi, 'year': entry.year}.get(kind, entry.status)


def error_message(entry: ReturnRows, kind: str, where: str = '') -> str:
    """Say what the return lacks. ``where`` names the place to enter it, such as `` on Plan Inputs row 49``."""
    requirement = {
        'status': 'Enter MFJ (married filing jointly) or Single',
        'joint': 'Two covered people need joint return information',
        'magi': 'Enter Medicare income',
        'year': 'Enter the matching tax year',
    }[kind]
    return f'{requirement} for the {entry.name}{where}'


def workbook_status_formula(*, end_age: str, prefix: str = '', published: bool = False) -> str:
    """Compile readiness without depending on an active projection or trial row.

    Each message names its ``Inputs`` row, and a condition that is an error counts as a missing entry. ``published`` gives
    the formula of the v1.7.0 workbook, which asked for the returns with costs by person only.
    """
    def active(row: int) -> str:
        """Refer to the active selected input."""
        return f'{prefix}$B${row}'

    def selected(row: int) -> str:
        """Refer to the raw scenario input so a blank is distinguishable from zero."""
        return f'INDEX({prefix}$D${row}:$F${row},1,{active(4)})'

    def is_formula(row: int) -> str:
        """Test whether the active scenario supplied a literal input."""
        formulas = ','.join(f'_xlfn.ISFORMULA({prefix}${col}${row})' for col in 'DEF')
        return f'CHOOSE({active(4)},{formulas})'

    def start(row: int) -> str:
        """Refer to the age a person's Medicare starts at."""
        return active(row) if published else f'IF({active(101)}=1,{active(row)},{MEDICARE_AGE})'

    readiness = '"OK"'
    for entry in reversed(HISTORY):
        step = entry.year_offset + 2
        age = f'({active(8)}+{step})'
        primary = f'AND({start(104)}<126,{age}>={start(104)})'
        spouse = (f'IF(EXACT({active(PROFILE_ROW)},"Joint"),'
                  f'IF({age}<={active(54)},AND({start(105)}<126,{active(9)}+{step}>={start(105)}),FALSE()),FALSE())')
        status = active(entry.status)
        opening_year = active(130)
        year = f'{opening_year}-1' if entry.year_offset == -1 else opening_year
        issues = (
            (f'OR({is_formula(entry.status)},NOT(OR(EXACT({status},"MFJ"),EXACT({status},"Single"))))', 'status'),
            (f'AND({primary},{spouse},NOT(EXACT({status},"MFJ")))', 'joint'),
            (f'OR({is_formula(entry.magi)},COUNT({selected(entry.magi)})<>1,{active(entry.magi)}<0)', 'magi'),
            (f'OR({is_formula(entry.year)},COUNT({selected(entry.year)})<>1,{active(entry.year)}<>{year})', 'year'),
        )
        result = readiness
        for condition, kind in reversed(issues):
            missing = condition if published else f'IFERROR({condition},TRUE())'
            where = '' if published else f' on Inputs row {error_row(entry, kind)}'
            result = f'IF({missing},"{error_message(entry, kind, where)}",{result})'
        when_used = f'AND({age}>={active(10)},{age}<={end_age},OR({primary},{spouse}))'
        readiness = f'IF({when_used},{result},{readiness})'
    needed = f'IF({active(101)}=1,{readiness},"OK")' if published else readiness
    return f'=IFERROR({needed},"Check Medicare return history inputs")'
