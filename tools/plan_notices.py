"""What a plan tells the person about an estimate or a choice that changes its result, in one place.

A notice is a list of sentences. Each sentence has the condition it shows under and its text, with named values in braces.
A value and a condition are each given twice, as an Excel expression over the cells of the notice's row on ``Inputs`` and as
a Python function of the same facts. The workbook formula (``formula``) and the Python text (``text``) are both made from
that one list, so a sentence is written once. A task that adds an estimate adds its notice here and its row to ``ROWS``.

``Inputs`` holds each notice on its own row: the text in column B and, in column C, how many estimates of it the plan uses. Column C
stays blank for a notice that names no estimate. The row's facts, if it needs any, are in columns D to G. A notice needs no
calculation, so a person sees it as soon as they enter the value.

A change to a text that states an assumption of the plan, after a release, needs a new version.
"""
from __future__ import annotations

from collections.abc import Callable, Mapping
from dataclasses import dataclass
from math import floor

import input_order
import law_sources
from input_order import START_AGE_ROW
from input_validation import OLDEST_START_AGE as OLDEST, YOUNGEST_START_AGE as YOUNGEST

START_AGE_NOTICE, WAGES_NOTICE, HSA_NOTICE = 155, 157, 158
# The rows of Inputs that hold a notice, in the order a person reads them.
ROWS = (START_AGE_NOTICE, WAGES_NOTICE, HSA_NOTICE)
LAW, PROVISIONAL, HYPOTHETICAL = 'Law', 'Provisional', 'Hypothetical'
_COHORTS = law_sources.BLOCKS['rmd_start_age'].first + 3
_STATUS = f'Tax_Tables!$B${_COHORTS + 4}'


@dataclass(frozen=True)
class StartAge:
    """The facts of the start-age notice: whose account it is, the ages, whether the law's age is an estimate, and the plan's years."""

    owner: int
    birth: int
    law: int
    used: int
    basis: str
    unsettled: bool
    opening: int
    last: int

    @property
    def estimated(self) -> bool:
        """Whether the plan uses the estimate: a start age the law leaves open, in a plan that reaches its first withdrawal."""
        return self.basis == PROVISIONAL and self.birth + self.used <= self.last

    @property
    def between(self) -> tuple[int, int]:
        """The first and last plan year between the two start ages; the first is later when no plan year is."""
        early, late = sorted((self.law, self.used))
        return max(self.opening + 1, self.birth + early), min(self.last, self.birth + late - 1)


@dataclass(frozen=True)
class Pay:
    """The facts of the notice of last year's wages: the opening year, the plan's ages, the pay and saving, and what was entered.

    ``ages`` are those of the primary and the spouse in the opening year, ``survives`` the last age of the primary at which the
    spouse is alive, and ``entered`` the wages of that year from this employer, with nothing for a blank entry.
    """

    opening: int
    ages: tuple[int, int]
    retires: float
    last_age: int
    survives: int
    joint: bool
    earners: int
    share: float
    salary: float
    growth: float
    request: float
    entered: tuple[float | None, float | None]

    @property
    def estimates(self) -> tuple[float | None, float | None]:
        """The salary that stands in for each person's wages. It is nothing where no estimate decides on a catch-up.

        It decides for a person who is 50 or over, works and saves in the first plan year.
        """
        age = self.ages[0] + 1
        saves = age < self.retires and age <= self.last_age and self.salary > 0 and self.growth > -1 and self.request > 0
        couple = self.joint and age <= self.survives
        share = self.share if self.joint and self.earners != 1 else 1.0
        first, second = self.salary * share, self.salary - self.salary * share
        primary = saves and self.entered[0] is None and age >= CATCH_UP_AGE and (share > 0 or not couple)
        spouse = saves and couple and self.entered[1] is None and self.ages[1] + 1 >= CATCH_UP_AGE and share < 1
        return first if primary else None, second if spouse else None


@dataclass(frozen=True)
class Hsa:
    """The facts of the notice of unused HSA money: the healthcare mode, the money and the three shares the account can pay."""

    detailed: int
    balance: float
    contribution: float
    shares: tuple[float, float, float]


@dataclass(frozen=True)
class Part[Facts]:
    """A value or a condition, as an Excel expression and as a Python function of the facts."""

    excel: str
    python: Callable[[Facts], object]


_ROW = START_AGE_NOTICE
_BIRTH, _LAW, _USED, _BASIS = (f'{column}{_ROW}' for column in 'DEFG')
_LAST = '(B130-B8+B53)'
_FROM = f'MAX(B130+1,{_BIRTH}+MIN({_LAW},{_USED}))'
_TO = f'MIN({_LAST},{_BIRTH}+MAX({_LAW},{_USED})-1)'
_FIRST = f'({_BIRTH}+{_USED})'
# The law's own age is an estimate: the owner was born in the years final IRS rules do not cover, and the status says so.
_UNSETTLED = f'AND({_BIRTH}>Tax_Tables!$C${_COHORTS + 1},{_BIRTH}<=Tax_Tables!$C${_COHORTS + 2},{_STATUS}=1)'
VALUES: Mapping[str, Part[StartAge]] = {
    'whose': Part('IF(B97=1,"Your","Your spouse\'s")', lambda plan: 'Your' if plan.owner == 1 else "Your spouse's"),
    'who': Part('IF(B97=1,"you","your spouse")', lambda plan: 'you' if plan.owner == 1 else 'your spouse'),
    'birth': Part(_BIRTH, lambda plan: plan.birth),
    'law': Part(_LAW, lambda plan: plan.law),
    'used': Part(_USED, lambda plan: plan.used),
    'first': Part(_FIRST, lambda plan: plan.birth + plan.used),
    'from': Part(_FROM, lambda plan: plan.between[0]),
    'to': Part(_TO, lambda plan: plan.between[1]),
    'early': Part(f'({_LAW}-{_USED})', lambda plan: plan.law - plan.used),
}
CONDITIONS: Mapping[str, Part[StartAge]] = {
    'provisional': Part(f'AND({_BASIS}="{PROVISIONAL}",{_FIRST}<={_LAST})', lambda plan: plan.estimated),
    'hypothetical': Part(f'{_BASIS}="{HYPOTHETICAL}"', lambda plan: plan.basis == HYPOTHETICAL),
    'replaces an estimate': Part(f'AND({_BASIS}="{HYPOTHETICAL}",{_UNSETTLED})',
                                 lambda plan: plan.basis == HYPOTHETICAL and plan.unsettled),
    'skips a year': Part(f'AND({_USED}>{_LAW},{_FROM}={_TO})',
                         lambda plan: plan.used > plan.law and plan.between[0] == plan.between[1]),
    'skips years': Part(f'AND({_USED}>{_LAW},{_FROM}<{_TO})',
                        lambda plan: plan.used > plan.law and plan.between[0] < plan.between[1]),
    'a year early': Part(f'AND({_LAW}-{_USED}=1,{_FROM}<={_TO})',
                         lambda plan: plan.law - plan.used == 1 and plan.between[0] <= plan.between[1]),
    'years early': Part(f'AND({_LAW}-{_USED}>1,{_FROM}<={_TO})',
                        lambda plan: plan.law - plan.used > 1 and plan.between[0] <= plan.between[1]),
}
START_AGE: tuple[tuple[str, str], ...] = (
    ('provisional', '{whose} RMD start age is an estimate. Final IRS rules do not yet cover people born in {birth}. '
                    'This plan uses {used}, from {first}.'),
    ('hypothetical', 'You entered RMD start age {used}. The law gives {law} for {who} (born {birth}).'),
    ('replaces an estimate', ' The {law} is an estimate: final IRS rules do not yet cover {birth}.'),
    ('skips a year', ' This plan skips required withdrawals in {from}.'),
    ('skips years', ' This plan skips required withdrawals in {from}-{to}.'),
    ('a year early', ' This plan starts withdrawals 1 year early.'),
    ('years early', ' This plan starts withdrawals {early} years early.'),
)
# The age from which last year's wages decide on a catch-up, as facts.CATCH_UP_AGE has it.
CATCH_UP_AGE = 50
WAGES = ('{whose} {opening} wages from this employer are not entered. This plan uses {who} current salary, {amount}, to test '
         'catch-up contributions in {first} only.')
OWNERS = (('Your', 'your'), ("Your spouse's", "your spouse's"))
# With yearly budgets the account pays by the shares of these rows. COUNT and COUNTIF pass over an entry that is not a number.
_SHARES = (144, 145, 124)
HSA_UNUSED = Part[Hsa](
    f'IF(COUNT(B101,{",".join(f"B{row}" for row in _SHARES)})=4,'
    f'AND(B101=0,{",".join(f"B{row}=0" for row in _SHARES)},COUNTIF(B31,">0")+COUNTIF(B34,">0")>0),FALSE)',
    lambda plan: plan.detailed == 0 and not any(plan.shares) and max(plan.balance, plan.contribution) > 0)
HSA_TEXT = ('Your HSA pays none of your healthcare budgets or long-term care, because its shares on '
            '{} rows {}, {} and {} are 0%.').format(input_order.SHEET, *(input_order.ROWS[row] for row in _SHARES))


def hsa_text(plan: Hsa) -> str:
    """Return the notice of a plan whose HSA holds money that its shares never let it use. It is empty for any other plan."""
    return HSA_TEXT if HSA_UNUSED.python(plan) else ''


def text(plan: StartAge) -> str:
    """Return the start-age notice of a plan. It is empty for the law's settled age, and for an estimate no plan year uses."""
    values = {name: part.python(plan) for name, part in VALUES.items()}
    return ''.join(sentence.format_map(values) for condition, sentence in START_AGE if CONDITIONS[condition].python(plan))


def estimates(plan: StartAge) -> int:
    """Return how many estimates of this notice the plan uses."""
    return int(plan.estimated)


def _joined(sentence: str, values: Mapping[str, str]) -> str:
    """Return the Excel expression of one sentence: its literals and the expressions of its values, joined."""
    parts = []
    for piece in sentence.replace('{', '\0{').replace('}', '\0').split('\0'):
        if piece:
            parts.append(values[piece[1:]] if piece.startswith('{') else f'"{piece}"')
    return '&'.join(parts)


def formula() -> str:
    """Return the workbook formula of the start-age notice. It is empty while an input it reads is not valid."""
    values = {name: part.excel for name, part in VALUES.items()}
    sentences = '&'.join(f'IF({CONDITIONS[condition].excel},{_joined(sentence, values)},"")' for condition, sentence in START_AGE)
    return f'=IF({_BASIS}="","",{sentences})'


def wages_sentences(plan: Pay) -> tuple[str, str]:
    """Return what each person is told of the salary that stands in for their wages of the year before, or an empty text."""
    def said(place: int) -> str:
        """Return one person's sentence."""
        amount = plan.estimates[place]
        if amount is None:
            return ''
        whose, who = OWNERS[place]
        return WAGES.format(whose=whose, who=who, opening=plan.opening, first=plan.opening + 1, amount=f'${floor(amount + 0.5):,}')

    return said(0), said(1)


def wages_text(plan: Pay) -> str:
    """Return the notice of last year's wages of a plan, with a sentence for each person whose estimate counts."""
    return ' '.join(filter(None, wages_sentences(plan)))


def wages_estimates(plan: Pay) -> int:
    """Return how many estimates of last year's wages the plan uses."""
    return sum(amount is not None for amount in plan.estimates)


def _wages_cells() -> dict[str, str]:
    """Return the cells of the notice of last year's wages: each person's estimate and sentence, both together and the count.

    An estimate is empty while an input it needs is not a number, whatever the check of that input says.
    The spouse's rows of a Single plan are not used, so nothing in them may reach a formula: AND evaluates every part and IF does not.
    """
    row = WAGES_NOTICE
    share = 'IF(B137="Joint",IF(B11=1,1,B126),1)'
    couple = 'IF(B137="Joint",B8+1<=B54,FALSE)'
    numbers = 'COUNT(B8,B10,B12,B13,B32,B53,B130)=7,IF(B137="Joint",COUNT(B9,B11,B54,B126)=4,TRUE)'
    saves = 'B8+1<B10,B8+1<=B53,B12>0,B13>-1,B32>0'
    people = (('D', 'F', 152, f'B8+1>={CATCH_UP_AGE},OR({share}>0,NOT({couple}))', f'B12*{share}'),
              ('E', 'G', 153, f'IF({couple},B9+1>={CATCH_UP_AGE},FALSE),{share}<1', f'B12-B12*{share}'))
    found = {f'A{row}': "Notice: last year's wages"}
    for (amount, sentence, entry, counts, estimate), (whose, who) in zip(people, OWNERS, strict=True):
        values = {'whose': f'"{whose}"', 'who': f'"{who}"', 'opening': 'B130', 'first': '(B130+1)',
                  'amount': f'TEXT(INT({amount}{row}+0.5),"$#,##0")'}
        found[f'{amount}{row}'] = (f'=IF(AND(ISTEXT(B137),ISTEXT(B{entry})),IF(AND(B{entry}="",{numbers}),'
                                   f'IF(AND({saves},{counts}),{estimate},""),""),"")')
        found[f'{sentence}{row}'] = f'=IF({amount}{row}="","",{_joined(WAGES, values)})'
    return {**found, f'B{row}': f'=TRIM(F{row}&" "&G{row})', f'C{row}': f'=COUNT(D{row}:E{row})'}


def cells() -> dict[str, str]:
    """Return the cells of ``Inputs`` that hold the notices, with the facts each of them reads.

    A fact is empty while an input it needs is not valid, and the notice with it. Each input is tested before it is
    used, so no formula needs to turn an error into an empty text.
    """
    owner_age = 'IF(B97=1,B8,B9)'
    ages = f'INDEX(Tax_Tables!$D${_COHORTS}:$D${_COHORTS + 3},1+({_BIRTH}>Tax_Tables!$C${_COHORTS})' \
           f'+({_BIRTH}>Tax_Tables!$C${_COHORTS + 1})+({_BIRTH}>Tax_Tables!$C${_COHORTS + 2}))'
    entry = f'B{START_AGE_ROW}'
    whole = f'AND({entry}=INT({entry}),{entry}>={YOUNGEST},{entry}<={OLDEST})'
    row = START_AGE_NOTICE
    return {
        f'A{row}': 'Notice: required withdrawal start age',
        f'D{row}': f'=IF(ISNUMBER(B97),IF(AND(OR(B97=1,B97=2),COUNT(B8,B53,B130,{owner_age})=4),B130-{owner_age},""),"")',
        f'E{row}': f'=IF({_BIRTH}="","",{ages})',
        f'F{row}': f'=IF({_LAW}="","",IF(ISNUMBER({entry}),IF({whole},{entry},""),IF(ISTEXT({entry}),IF({entry}="",{_LAW},""),"")))',
        f'G{row}': f'=IF({_USED}="","",IF({_USED}<>{_LAW},"{HYPOTHETICAL}",IF({_UNSETTLED},"{PROVISIONAL}","{LAW}")))',
        f'B{row}': formula(),
        f'C{row}': f'=IF({_BASIS}="{PROVISIONAL}",IF({_FIRST}<={_LAST},1,0),0)',
        **_wages_cells(),
        f'A{HSA_NOTICE}': 'Notice: HSA money the plan does not use',
        f'B{HSA_NOTICE}': f'=IF({HSA_UNUSED.excel},"{HSA_TEXT}","")',
    }


def joined() -> str:
    """Return the Excel expression of every notice in one text, for a report page. TRIM drops the space beside an empty one."""
    return f"""TRIM({'&" "&'.join(f'Inputs!$B${row}' for row in ROWS)})"""


def appended() -> str:
    """Return the Excel expression that adds the notices to a line of text, after a space."""
    return f'IF({joined()}="",""," "&{joined()})'


def ready() -> str:
    """Return the Excel expression that says a valid plan is ready, or how many estimates it uses."""
    count = f'SUM({",".join(f"Inputs!C{row}" for row in ROWS)})'
    return (f'IF({count}=0,"Ready to review",IF({count}=1,"1 estimate is in use. See the note beside the input.",'
            f'{count}&" estimates are in use. See the notes beside the inputs."))')


def beside() -> dict[str, str]:
    """Return the status cells of Plan Inputs that show a notice beside its input. Each person's wages have their own sentence."""
    shown = {START_AGE_ROW: f'B{START_AGE_NOTICE}', 152: f'F{WAGES_NOTICE}', 153: f'G{WAGES_NOTICE}', _SHARES[0]: f'B{HSA_NOTICE}'}
    return {f'H{input_order.ROWS[row]}': f'=Inputs!{cell}' for row, cell in shown.items()}
