"""The source blocks of ``Tax_Tables``: law figures, each read at its primary source.

A block stands at row 410 or below, in columns A to H, under the state tax table. It has a title, a status, a
heading row, one row for each figure or set of figures, notes, and one line for each source with its address and
the day it was read. The label, the figures and their order are those of the comparison in
``tests/law_block_check.py`` (task cp5-h6-2), whose author reads the same sources separately.

A figure comes from its source only, never from another file of this project. One that cannot be confirmed is
left out as ``None`` with ``UNAVAILABLE`` as the note of its row; there is none today. The rows of a block do not
move: a block that grows takes new rows below the last one.

A figure is an entry cell: a person may edit it, both engines read it and refuse anything but a number or a blank, and
it is part of the digest and of the live context. The status line of a block says whether the plan uses it; a rule uses
one only from the task its block names.
"""

from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, field

SHEET = 'Tax_Tables'
FIRST_ROW = 410
COLUMNS = 'ABCDEFGH'
NOT_USED = 'Not used yet'
USED = 'Used by the plan'
UNAVAILABLE = 'Unavailable'
READ = '24 December 2026'
OLDER_TIER_4 = 'C93'  # Part B of tier 4 in the older 2026 table. The template has 446.40; CMS publishes 446.30.

Figure = int | float | None
Cell = str | Figure
CODE = 'https://www.law.cornell.edu/uscode/text/'
REGULATION = 'https://www.law.cornell.edu/cfr/text/'


@dataclass(frozen=True)
class Source:
    """A primary source: the short name the rows use, its title, its address and the day it was read."""

    name: str
    title: str
    url: str
    read: str = READ


@dataclass(frozen=True)
class Row:
    """The figures of one label from column B on, the names of their sources, and the style they are shown in."""

    label: str
    figures: tuple[Figure, ...]
    sources: tuple[str, ...]
    style: str = 'money'
    note: str = ''


@dataclass(frozen=True)
class Block:
    """One block: its id, title, first row, heads from column B on, rows, sources, and the task that will use it."""

    id: str
    title: str
    first: int
    heads: tuple[str, ...]
    table: tuple[Row, ...]
    sources: tuple[Source, ...]
    tax_years: str
    unit: str
    notes: tuple[str, ...] = ()
    status: str = NOT_USED
    styles: dict[str, str] = field(init=False, repr=False)
    rows: tuple[tuple[Cell, ...], ...] = field(init=False, repr=False)

    def __post_init__(self) -> None:
        """Lay the block out once: the text and figures of each row, cells A to H, and the style of each cell."""
        lines: list[tuple[tuple[Cell, ...], tuple[str, ...]]] = [
            ((self.title,), ('band',)), (('Status', self.status), ('label', 'note')),
            (('Figure', *self.heads, 'Source'), ('header',) * (len(self.heads) + 2))]
        for row in self.table:
            blank = (None,) * (len(self.heads) - len(row.figures))
            text = '. '.join(part for part in (', '.join(row.sources), row.note) if part)
            lines.append(((row.label, *row.figures, *blank, text), ('label', *(row.style,) * len(self.heads), 'note')))
        lines += [((text,), ('note',)) for text in (f'Tax years: {self.tax_years}.', *self.notes, *(
            f'Source: {source.name}, {source.title}, {source.url} (read {source.read}).' for source in self.sources))]
        object.__setattr__(self, 'rows', tuple((*cells, *[None] * (len(COLUMNS) - len(cells))) for cells, _ in lines))
        object.__setattr__(self, 'styles', {f'{column}{number}': style for number, (_, styles) in enumerate(lines, self.first)
                                            for column, style in zip(COLUMNS, styles)})

    @property
    def last(self) -> int:
        """The last row of the block."""
        return self.first + len(self.rows) - 1

    @property
    def area(self) -> str:
        """The whole range of the block, title and sources included."""
        return f'{COLUMNS[0]}{self.first}:{COLUMNS[-1]}{self.last}'

    @property
    def figures(self) -> dict[str, Figure]:
        """The figure at each address that holds one, or that would if its source had confirmed it."""
        start = self.first + 3
        return {f'{COLUMNS[place]}{number}': value for number, row in enumerate(self.table, start)
                for place, value in enumerate(row.figures, 1) if value is not None or row.note == UNAVAILABLE}


def _pairs(label: str, first: tuple[float, ...], second: tuple[float, ...], sources: tuple[str, ...],
           style: str = 'money') -> tuple[Row, ...]:
    """Return a numbered row for each place of two lists of figures, one list a year."""
    return tuple(Row(f'{label} {place}', pair, sources, style)
                 for place, pair in enumerate(zip(first, second, strict=True), 1))


_LIMITS = ('Notice 2025-67', 'Notice 2026-66')
_HSA = ('Rev. Proc. 2025-19', 'Rev. Proc. 2026-24')
_CMS = ('CMS 2026', 'CMS 2027')
_EARLY, _LATE, _FULL = ('20 CFR 404.410',), ('20 CFR 404.313',), ('20 CFR 404.409',)

_BLOCKS = (
    Block(
        'contribution_limits', 'Workplace plan and HSA contribution limits', 410, ('2026', '2027'), (
            Row('Deferral limit', (24_500, 25_500), _LIMITS),
            Row('Catch-up limit', (8_000, 8_500), _LIMITS),
            Row('Catch-up limit, ages 60 to 63', (11_250, 11_750), _LIMITS),
            Row('Total additions limit', (72_000, 75_000), _LIMITS),
            Row('Roth catch-up wage threshold', (150_000, 155_000), _LIMITS),
            Row('HSA limit, self-only', (4_400, 4_500), _HSA),
            Row('HSA limit, family', (8_750, 9_000), _HSA),
            Row('HSA catch-up', (1_000, 1_000), ('26 USC 223(b)(3)',)),
            Row('Step: deferral and both catch-ups', (500,), ('26 USC 402(g)(4)', '26 USC 414(v)')),
            Row('Step: total additions', (1_000,), ('26 USC 415(d)(4)(B)',)),
            Row('Step: Roth catch-up wage threshold', (5_000,), ('26 USC 414(v)',)),
            Row('Step: HSA limits', (50,), ('26 USC 223(g)',)),
        ), (
            Source('Notice 2025-67', '2026 Amounts Relating to Retirement Plans and IRAs, as Adjusted for Changes in Cost-of-Living',
                   'https://www.irs.gov/pub/irs-drop/n-25-67.pdf'),
            Source('Notice 2026-66', '2027 Amounts Relating to Retirement Plans and IRAs, as Adjusted for Changes in Cost-of-Living',
                   'https://www.irs.gov/pub/irs-drop/n-26-66.pdf'),
            Source('Rev. Proc. 2025-19', '2026 amounts for HSAs', 'https://www.irs.gov/pub/irs-drop/rp-25-19.pdf'),
            Source('Rev. Proc. 2026-24', '2027 amounts for HSAs', 'https://www.irs.gov/pub/irs-drop/rp-26-24.pdf'),
            Source('26 USC 402(g)(4)', 'cost-of-living adjustment of the deferral limit', f'{CODE}26/402'),
            Source('26 USC 414(v)', 'catch-up contributions, paragraphs (2)(C) and (7)(E)', f'{CODE}26/414'),
            Source('26 USC 415(d)(4)(B)', 'rounding of the total additions limit', f'{CODE}26/415'),
            Source('26 USC 223(b)(3)', 'additional HSA contribution from age 55', f'{CODE}26/223'),
            Source('26 USC 223(g)', 'cost-of-living adjustment of the HSA limits', f'{CODE}26/223'),
        ), '2026 and 2027', 'cp5-h4-1', (
            'The plan uses the deferral limit, both catch-up limits, the total additions limit, the Roth catch-up wage threshold and '
            'the HSA limits of the 2027 column. After 2027 the plan estimates: each limit follows your inflation rate and never falls. The table further up this sheet has 2026 limits too. '
            'The Roth wage threshold of a column decides the catch-up of that year. It is compared with wages of the year before from '
            'the same employer, and the notice names it by the year of those wages.',
            'An increase is rounded down to a multiple of its step. The law rounds the HSA increase to the nearest $50. The plan rounds '
            'it down too, so its limit can be $50 below the official one. '
            'The HSA catch-up is not indexed.'), USED),
    Block(
        'medicare_surcharge', 'Medicare income-related monthly adjustment amounts', 438, ('2026', '2027'), (
            *_pairs('Single floor', (109_000, 137_000, 171_000, 205_000, 500_000), (112_000, 141_000, 177_000, 212_000, 500_000),
                    _CMS),
            *_pairs('Joint floor', (218_000, 274_000, 342_000, 410_000, 750_000), (224_000, 282_000, 354_000, 424_000, 750_000),
                    _CMS),
            *_pairs('Part B add-on, tier', (81.2, 202.9, 324.6, 446.3, 487.0), (83.7, 209.4, 335.0, 460.6, 502.4), _CMS, 'cents'),
            *_pairs('Part D add-on, tier', (14.5, 37.5, 60.4, 83.3, 91.0), (15.4, 39.7, 64.0, 88.3, 96.4), _CMS, 'cents'),
            *(Row(f'Statutory minimum of Single floor {place}', (floor,), ('42 USC 1395r(i)',))
              for place, floor in enumerate((85_000, 107_000, 133_500, 160_000), 1)),
            Row('Floor rounding', (1_000,), ('42 USC 1395r(i)',)),
        ), (
            Source('CMS 2026', '2026 Medicare Parts A & B Premiums and Deductibles',
                   'https://www.cms.gov/newsroom/fact-sheets/2026-medicare-parts-b-premiums-deductibles'),
            Source('CMS 2027', '2027 Medicare Parts A & B Premiums and Deductibles',
                   'https://www.cms.gov/newsroom/fact-sheets/2027-medicare-parts-b-premiums-deductibles'),
            Source('42 USC 1395r(i)', 'reduction in premium subsidy based on income, paragraphs (3)(C) and (5)', f'{CODE}42/1395r'),
        ), '2026 and 2027 premiums', 'cp5-h5a', (
            'The add-ons are dollars a person a month. Tiers 1 to 4 start above their floor; tier 5 starts at its floor. '
            'The plan uses the 2027 column. No plan year uses the 2026 column, here or in the table further up this sheet.',
            'After 2027 the plan estimates: floors and add-ons grow with your inflation rate. Floors 1 to 4 are rounded to the nearest '
            'multiple of the floor rounding and stay at or above the statutory minimum. Floor 5 never falls. For a couple the plan '
            'takes twice Single floors 1 to 4 and 1.5 times floor 5, so the Joint rows are for reference.'), USED),
    Block(
        'social_security_claim_factors', 'Social Security claim factors and full retirement ages', 473, ('Value',), (
            *(Row(f'Claim at {age}, factor x 3,600', (factor,), _EARLY if age < 67 else _LATE if age > 67 else _FULL, 'whole')
              for age, factor in zip(range(62, 71), (2_520, 2_700, 2_880, 3_120, 3_360, 3_600, 3_888, 4_176, 4_464), strict=True)),
            *(Row(f'Full retirement age in months, born {born}', (months,), _FULL, 'whole')
              for born, months in (('1957', 798), ('1958', 800), ('1959', 802), ('1960 or later', 804))),
        ), (
            Source('20 CFR 404.410', 'reduction for months before full retirement age', f'{REGULATION}20/404.410'),
            Source('20 CFR 404.313', 'delayed retirement credits', f'{REGULATION}20/404.313'),
            Source('20 CFR 404.409', 'full retirement age', f'{REGULATION}20/404.409'),
        ), 'all', 'cp5-h1-3', (
            'Factors are for a full retirement age of 67. The benefit falls 5/9 of 1% a month for the first 36 months early and '
            '5/12 of 1% a month beyond, and rises 2/3 of 1% a month after it, to age 70. '
            'A birth year runs from 2 January of that year to 1 January of the next.',), USED),
    Block(
        'earnings_test_exempt', 'Social Security earnings test, monthly exempt amounts', 495, ('2027',), (
            Row('Monthly exempt amount, years before full retirement age', (2_130,), ('91 FR 67380',)),
            Row('Monthly exempt amount, year of full retirement age', (5_660,), ('91 FR 67380',)),
        ), (
            Source('91 FR 67380', 'Cost-of-Living Increase and Other Determinations for 2027',
                   'https://www.govinfo.gov/content/pkg/FR-2026-10-26/html/2026-21796.htm'),
        ), '2027', 'cp5-h1-4', (
            'Each monthly amount is rounded to the nearest $10. The yearly amount is twelve times it. After 2027 the plan estimates both from '
            'its own prices. The law follows national average wages.',), USED),
    Block(
        'senior_deduction', 'Deduction for people aged 65 or over', 504, ('Value',), (
            Row('Amount per person', (6_000,), ('26 USC 151(d)(5)(C)',)),
            Row('Phase-out rate', (0.06,), ('26 USC 151(d)(5)(C)',), 'published_percent'),
            Row('Phase-out start, Single', (75_000,), ('26 USC 151(d)(5)(C)',)),
            Row('Phase-out start, Joint', (150_000,), ('26 USC 151(d)(5)(C)',)),
            Row('First tax year', (2025,), ('Public Law 119-21',), 'whole'),
            Row('Last tax year', (2028,), ('26 USC 151(d)(5)(C)',), 'whole'),
        ), (
            Source('26 USC 151(d)(5)(C)', 'deduction for seniors', f'{CODE}26/151'),
            Source('Public Law 119-21', 'section 70103(c), effective date',
                   'https://www.congress.gov/119/plaws/publ21/PLAW-119publ21.pdf'),
        ), '2025 to 2028', 'cp5-m1', (
            'Each person aged 65 or over by the end of the year gets the amount, less the rate on modified adjusted gross income above '
            'the start. A married couple must file jointly. No figure follows prices. A valid Social Security number is assumed.',), USED),
    Block(
        'rmd_start_age', 'Age at which required distributions start', 518, ('First birth year', 'Last birth year', 'Start age'), (
            Row('Born 1950 or earlier', (None, 1950, 72), ('26 CFR 1.401(a)(9)-2',), 'whole'),
            Row('Born 1951 to 1958', (1951, 1958, 73), ('26 CFR 1.401(a)(9)-2',), 'whole'),
            Row('Born 1959', (1959, 1959, 73), ('89 FR 58644',), 'whole'),
            Row('Born 1960 or later', (1960, None, 75), ('26 CFR 1.401(a)(9)-2',), 'whole'),
            Row('Status of born 1959: 0 Law, 1 Provisional', (1,), ('89 FR 58644',), 'whole'),
        ), (
            Source('26 CFR 1.401(a)(9)-2', 'paragraph (b)(2), applicable age', f'{REGULATION}26/1.401(a)(9)-2'),
            Source('89 FR 58644', 'Required Minimum Distributions, proposed rule',
                   'https://www.govinfo.gov/content/pkg/FR-2024-07-19/html/2024-14543.htm'),
        ), 'all', 'cp5-h7-a', (
            'Age 72 is for births from 1 July 1949 to 31 December 1950. Births before 1 July 1949 started at 70 1/2.',
            'Provisional: the regulation leaves births in 1959 open and the proposed rule gives them age 73.'), USED),
    Block(
        'uniform_lifetime', 'Uniform Lifetime Table, age 72', 532, ('Divisor',), (
            Row('Age 72', (27.4,), ('26 CFR 1.401(a)(9)-9',), 'cents'),
        ), (
            Source('26 CFR 1.401(a)(9)-9', 'paragraph (c), Uniform Lifetime Table', f'{REGULATION}26/1.401(a)(9)-9'),
        ), 'all', 'cp5-h7-a', ('Ages 73 and over are in the table further up this sheet.',), USED),
)
BLOCKS = {block.id: block for block in _BLOCKS}
# Every figure by its address, in the order of the blocks, and the area that holds them all.
FIGURES: dict[str, Figure] = {place: value for block in _BLOCKS for place, value in block.figures.items()}
LAST_ROW = max(block.last for block in _BLOCKS)
AREA = f'${COLUMNS[0]}${FIRST_ROW}:${COLUMNS[-1]}${LAST_ROW}'


def configure(put: Callable[[str, str, str | int | float, str | None], None]) -> None:
    """Write every block on Tax_Tables, and the published 2026 Part B amount of tier 4 where the template has 446.40."""
    put(SHEET, OLDER_TIER_4, BLOCKS['medicare_surcharge'].figures['B454'], None)
    for block in BLOCKS.values():
        for number, cells in enumerate(block.rows, block.first):
            for column, value in zip(COLUMNS, cells, strict=True):
                if value is not None:
                    put(SHEET, f'{column}{number}', value, block.styles[f'{column}{number}'])
