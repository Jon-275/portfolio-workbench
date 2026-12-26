"""What a plan tells the person about an estimate or a choice that changes its result, in one place.

A notice is a list of sentences. Each sentence has the condition it shows under and its text, with named values in braces.
A value and a condition are each given twice, as an Excel expression over the cells of the notice's row on ``Inputs`` and as
a Python function of the same facts. The workbook formula (``formula``) and the Python text (``text``) are both made from
that one list, so a sentence is written once. A task that adds an estimate adds its notice here and a line to ``NOTES``.

``Inputs`` holds each notice on its own row: the text in column B and, in column C, how many estimates of it the plan uses. Column C
stays blank for a notice that names no estimate. The row's facts, if it needs any, are in columns D to G. ``REPORT_ROW`` holds what
the report pages show of them all. A notice needs no calculation, so a person sees it as soon as they enter the value.

A change to a text that states an assumption of the plan, after a release, needs a new version.
"""
from __future__ import annotations

from collections.abc import Callable, Mapping
from dataclasses import dataclass
from math import floor

import input_order
import law_sources
from input_order import CLAIM_AGE_ROW, FULL_RETIREMENT_AGE, START_AGE_ROW
from input_validation import OLDEST_START_AGE as OLDEST, YOUNGEST_START_AGE as YOUNGEST

START_AGE_NOTICE, COVERAGE_NOTICE, WAGES_NOTICE, HSA_NOTICE, WITHHELD_NOTICE = 155, 156, 157, 158, 159
# With yearly budgets the account pays by the shares of these rows of Inputs.
_SHARES = (144, 145, 124)
# Each note a person can be shown, in the order a report page gives them: the input it stands beside on Plan Inputs, as a row of
# Inputs, and the column and row of Inputs that hold its text.
NOTES = ((START_AGE_ROW, 'B', START_AGE_NOTICE), (143, 'B', COVERAGE_NOTICE), (152, 'F', WAGES_NOTICE), (153, 'G', WAGES_NOTICE),
         (_SHARES[0], 'B', HSA_NOTICE), (CLAIM_AGE_ROW, 'B', WITHHELD_NOTICE))
# The rows of Inputs that hold a notice, in the same order. Column B has the notes of a row in one text.
ROWS = tuple(dict.fromkeys(row for _, _, row in NOTES))
# The longest text of all notes together that the cell of each report page has room for.
REPORT_ROOM = 250
# The row of Inputs that holds what the report pages show of the notes, after the rows for notices.
REPORT_ROW = 160
COUNTED = '{count} notes apply to this plan, {estimates} of them {kind}. Read them on ' + input_order.SHEET + ', rows {rows}.'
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
class Coverage:
    """The facts of the notice of the HSA coverage: the opening year, the plan's ages, the pay and the saving, and what was entered.

    ``age`` is that of the primary in the opening year and ``owner_age`` that of the account's owner. ``survives`` is the last age
    of the primary at which the spouse is alive. ``medicare_age`` is the one that ends the saving, where 126 is never.
    """

    opening: int
    age: int
    owner_age: int
    retires: float
    last_age: int
    survives: int
    joint: bool
    spouse_owns: bool
    medicare_age: float
    salary: float
    growth: float
    request: float
    entered: float | None

    @property
    def span(self) -> tuple[int, int] | None:
        """The first and last plan year in which the person may save on the assumed coverage, or nothing where there is none.

        Pay that 401(k) saving uses up is not looked at: the years are the same when nothing is left to save.
        """
        ends = [self.retires - 1 - self.age, self.last_age - self.age]
        if self.spouse_owns:
            ends.append(self.survives - self.age)
        if self.medicare_age != NEVER_ENROLLED:
            ends.append(self.medicare_age - 1 - self.owner_age)
        saves = self.entered is None and self.salary > 0 and self.growth > -1 and self.request > 0 and min(ends) >= 1
        return (self.opening + 1, self.opening + int(min(ends))) if saves else None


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
class Work:
    """The facts of the notice of withheld benefits: each person's age in the opening year, claim age and yearly amount, and the pay.

    ``survives`` is the last age of the primary at which the spouse is alive, ``share`` the primary's part of the pay and
    ``survivor`` the part of both benefits that a survivor receives.
    """

    ages: tuple[int, int]
    claims: tuple[int, int]
    amounts: tuple[float, float]
    retires: float
    last_age: int
    survives: int
    joint: bool
    earners: int
    share: float
    survivor: float
    salary: float
    growth: float

    @property
    def tested(self) -> tuple[bool, bool]:
        """Whether the primary and the spouse have wages and a benefit in one plan year, from a claim before full retirement age.

        The last such year is the one in which the person reaches that age. Whether the wages are above the exempt amount is not
        looked at, so this holds in every plan that withholds a benefit, and in some that do not.
        """
        if not (self.salary > 0 and self.growth > -1):
            return False, False
        opening, end = self.ages[0] + 1, min(self.retires - 1, self.last_age)
        first, last = max(opening, self.claims[0]), min(end, FULL_RETIREMENT_AGE)
        primary = self.claims[0] < FULL_RETIREMENT_AGE
        if not self.joint:
            return primary and first <= last and self.amounts[0] > 0, False
        primary = primary and (
            (first <= min(last, self.survives) and self.amounts[0] > 0 and (self.earners == 1 or self.share > 0))
            or (max(first, self.survives + 1) <= last and self.survivor * sum(self.amounts) > 0))
        older = self.ages[0] - self.ages[1]
        spouse = (self.claims[1] < FULL_RETIREMENT_AGE and self.amounts[1] > 0 and self.earners != 1 and self.share < 1
                  and max(opening, self.claims[1] + older) <= min(end, self.survives, FULL_RETIREMENT_AGE + older))
        return primary, spouse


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
WITHHELD = (f'Wages can reduce Social Security claimed before {FULL_RETIREMENT_AGE}. Benefits withheld are not credited back at full '
            'retirement age in this model.')
OWNERS = (('Your', 'your'), ("Your spouse's", "your spouse's"))
# The Medicare age of a plan with yearly budgets, and the entry that means never, as the facts have them.
MEDICARE_AGE, NEVER_ENROLLED = 65, 126
COVERAGE = 'HSA coverage type is not entered. This plan assumes {what} for {who} HSA, {when}.'
COUPLE_COVERAGE = 'family coverage while you are both living and self-only after a death,'
# Saving to an account of the spouse ends with their death.
SPOUSE_COVERAGE = 'family coverage while you are both living,'
SELF_COVERAGE = 'self-only coverage'
# COUNT and COUNTIF pass over an entry that is not a number.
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


def coverage_text(plan: Coverage) -> str:
    """Return the notice of the HSA coverage of a plan, or an empty text where no estimate counts."""
    if plan.span is None:
        return ''
    first, last = plan.span
    what = SPOUSE_COVERAGE if plan.spouse_owns else COUPLE_COVERAGE if plan.joint else SELF_COVERAGE
    return COVERAGE.format(what=what, who=OWNERS[plan.spouse_owns][1],
                           when=f'{first}-{last}' if last > first else f'{first}')


def coverage_estimates(plan: Coverage) -> int:
    """Return how many estimates of the HSA coverage the plan uses."""
    return int(plan.span is not None)


def _coverage_cells() -> dict[str, str]:
    """Return the cells of the notice of the HSA coverage: the age that ends the saving, its last year, the sentence and the count.

    Both facts are empty while an input they need is not a number, whatever the check of that input says.
    """
    row = COVERAGE_NOTICE
    spouse = 'IF(B137="Joint",B121=2,FALSE)'
    entry, owner_age = f'IF({spouse},B105,B104)', f'IF({spouse},B9,B8)'
    ends = f'MIN(B10-1-B8,B53-B8,IF({spouse},B54-B8,999),D{row}-1-{owner_age})'
    values = {'what': f'IF({spouse},"{SPOUSE_COVERAGE}",IF(B137="Joint","{COUPLE_COVERAGE}","{SELF_COVERAGE}"))',
              'who': f'IF({spouse},"{OWNERS[1][1]}","{OWNERS[0][1]}")',
              'when': f'(B130+1)&IF(E{row}>B130+1,"-"&E{row},"")'}
    return {
        f'A{row}': 'Notice: HSA coverage',
        f'D{row}': '=IF(AND(ISTEXT(B137),ISTEXT(B143)),IF(AND(B143="",COUNT(B8,B10,B12,B13,B34,B53,B101,B121,B130)=9),'
                   f'IF(B101=0,{MEDICARE_AGE},IF(COUNT({entry})=1,IF({entry}={NEVER_ENROLLED},999,{entry}),"")),""),"")',
        f'E{row}': f'=IF(D{row}="","",IF(IF(B137="Joint",COUNT(B9,B54)=2,TRUE),'
                   f'IF(AND(B12>0,B13>-1,B34>0,{ends}>=1),B130+{ends},""),""))',
        f'B{row}': f'=IF(E{row}="","",{_joined(COVERAGE, values)})',
        f'C{row}': f'=COUNT(E{row})'}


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


def withheld_text(plan: Work) -> str:
    """Return the notice of withheld benefits, or an empty text for a plan whose wages can withhold none."""
    return WITHHELD if any(plan.tested) else ''


def _withheld_cells() -> dict[str, str]:
    """Return the cells of the notice of withheld benefits: 1 for each person it is about, or 0, and the sentence.

    Both are 0 while an input they need is not a number. It names no estimate, so it has no count. As in the other notices a
    Single plan evaluates no cell of a spouse.
    """
    row, full = WITHHELD_NOTICE, FULL_RETIREMENT_AGE
    first, last = 'MAX(B8+1,B45)', f'MIN({full},B10-1,B53)'
    pays = 'B12>0,B13>-1'
    alive = f'AND({first}<=MIN({last},B54),B44>0,OR(B11=1,B126>0))'
    survivor = f'AND(MAX({first},B54+1)<={last},B55*(B44+B146)>0)'
    spouse = (f'AND({pays},B147<{full},B146>0,B11<>1,B126<1,MAX(B8+1,B147+B8-B9)<=MIN(B10-1,B53,B54,{full}+B8-B9))')
    joint = 'IF(ISTEXT(B137),EXACT(B137,"Joint"),FALSE)'
    return {
        f'A{row}': 'Notice: Social Security withheld for wages',
        f'D{row}': f'=IF(COUNT(B8,B10,B12,B13,B44,B45,B53)=7,IF(AND({pays},B45<{full}),IF({joint},IF(COUNT(B11,B54,B55,B126,B146)=5,'
                   f'IF(OR({alive},{survivor}),1,0),0),IF(AND({first}<={last},B44>0),1,0)),0),0)',
        f'E{row}': f'=IF({joint},IF(COUNT(B8,B9,B10,B11,B12,B13,B53,B54,B126,B146,B147)=11,IF({spouse},1,0),0),0)',
        f'B{row}': f'=IF(D{row}+E{row}>0,"{WITHHELD}","")'}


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
        **_coverage_cells(),
        **_wages_cells(),
        f'A{HSA_NOTICE}': 'Notice: HSA money the plan does not use',
        f'B{HSA_NOTICE}': f'=IF({HSA_UNUSED.excel},"{HSA_TEXT}","")',
        **_withheld_cells(),
        **_report_cells(),
    }


def report_text(notes: Mapping[int, str], used: int) -> str:
    """Return what a report page shows of a plan's notes, by the row of the input each stands beside, with the count of estimates.

    That is every note in full while the page has room for them. Otherwise one sentence counts them and names their rows on Plan
    Inputs, where each stands in full beside its input.
    """
    texts = [notes[entry] for entry, _, _ in NOTES if notes.get(entry)]
    whole = ' '.join(texts)
    if len(whole) <= REPORT_ROOM:
        return whole
    rows = sorted(input_order.ROWS[entry] for entry, _, _ in NOTES if notes.get(entry))
    return COUNTED.format(count=len(texts), estimates=used, kind='an estimate' if used == 1 else 'estimates', rows=', '.join(map(str, rows)))


def _report_cells() -> dict[str, str]:
    """Return the cells of ``report_text``: every note in one text, how many there are and are estimates, their rows and what is shown.

    TRIM drops the space beside an empty note.
    """
    row = REPORT_ROW
    notes = sorted((input_order.ROWS[entry], f'{column}{notice}<>""') for entry, column, notice in NOTES)
    listed = [f'IF({there},", {seen}","")' for seen, there in notes]
    values = {'count': f'D{row}', 'estimates': f'C{row}', 'kind': f'IF(C{row}=1,"an estimate","estimates")', 'rows': f'E{row}'}
    return {
        f'A{row}': 'Notes on the report pages',
        f'C{row}': f'=SUM({",".join(f"C{notice}" for notice in ROWS)})',
        f'D{row}': f'={"+".join(f"({there})" for _, there in notes)}',
        f'E{row}': f'=MID({"&".join(listed)},3,99)',
        f'F{row}': f"""=TRIM({'&" "&'.join(f'B{notice}' for notice in ROWS)})""",
        f'B{row}': f'=IF(LEN(F{row})<={REPORT_ROOM},F{row},{_joined(COUNTED, values)})'}


def on_report() -> str:
    """Return the Excel expression of what a report page shows of the notes: the one cell that all three pages read."""
    return f'Inputs!$B${REPORT_ROW}'


def appended() -> str:
    """Return the Excel expression that adds what a report page shows of the notes to a line of text, after a space."""
    return f'IF({on_report()}="",""," "&{on_report()})'


def ready() -> str:
    """Return the Excel expression that says a valid plan is ready, or how many estimates it uses."""
    count = f'Inputs!C{REPORT_ROW}'
    return (f'IF({count}=0,"Ready to review",IF({count}=1,"1 estimate is in use. See the note beside the input.",'
            f'{count}&" estimates are in use. See the notes beside the inputs."))')


def beside() -> dict[str, str]:
    """Return the status cells of Plan Inputs that show each note beside its input, always in full."""
    return {f'H{input_order.ROWS[entry]}': f'=Inputs!{column}{row}' for entry, column, row in NOTES}
