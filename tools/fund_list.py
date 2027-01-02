"""The sheet ``Fund_List``: 35 US funds with the figures a plan needs, and where each figure comes from.

Every figure is read from ``fund_data``: fees, yields and benchmark returns from ``facts.csv``, volatility from
``risk.csv``, correlations from ``correlations.csv`` and long-run history from ``yearly-returns.csv``. The starting
returns are the one exception. They are planning assumptions, set once for each type of fund in ``RETURNS``.

A person may put a figure of their own beside a listed one (columns I to L), answer for its state tax (column Q) and add up to eight funds (rows 40 to
47). ``fund_plan`` writes those cells, the checks and the figures the plan uses. Both engines read columns A to Q
and the correlations. They read no history and no formula.
"""

from __future__ import annotations

import csv
import math
from collections.abc import Callable, Mapping
from dataclasses import dataclass
from datetime import date
from pathlib import Path

from openpyxl.utils import get_column_letter

from fund_layout import CORRELATION_COLUMN, FUND_ROW, FUND_SHEET, LAST_FUND_ROW, LISTED
from fund_risk import FIRST_FULL, FOLDER, FUNDS, FundDataError
from start_here import EDUCATIONAL

SHEET = FUND_SHEET
FACTS, RISK, CORRELATIONS, YEARLY = 'facts.csv', 'risk.csv', 'correlations.csv', 'yearly-returns.csv'
HEAD_ROW, FIRST_ROW = FUND_ROW - 1, FUND_ROW
# The notes stand below the person's own funds, one line each, and the history below the notes.
NOTE_LINES = 21
NOTES_ROW = LAST_FUND_ROW + 2
HISTORY_ROW = NOTES_ROW + NOTE_LINES + 2
NOT_AVAILABLE = 'Not available'
NO_QUALIFIED_SHARE = 'The report gives no qualified share, so all of it counts as ordinary income. That overstates tax.'
# The starting return of each type of fund, a year, before fees.
RETURNS = {
    'US stocks': 0.075, 'Developed-market stocks': 0.075, 'International stocks': 0.075, 'Emerging-market stocks': 0.075,
    'Global stocks': 0.075, 'US bonds': 0.0475, 'Global bonds, hedged': 0.0475, 'International bonds, hedged': 0.0475, 'T-bills': 0.035,
    'Short-term Treasuries': 0.035, 'Intermediate-term Treasuries': 0.0475, 'US property (REITs)': 0.065,
}
# The types whose funds lose value in the early-loss tests: stocks and property.
EARLY_LOSS = frozenset(kind for kind in RETURNS if kind.endswith(' stocks')) | {'US property (REITs)'}
# The listed funds that hold US Treasury bills and notes. State income tax leaves out the interest they pay on.
TREASURY_INTEREST = frozenset({'SGOV', 'VBIL', 'VGSH', 'VGIT'})
# The rows of plain text, each laid across the first eight columns.
TEXT_ROWS = (2, 3, *range(NOTES_ROW, NOTES_ROW + NOTE_LINES + 1), HISTORY_ROW, HISTORY_ROW + 4, HISTORY_ROW + 5)
# A fund of these types cannot pay more interest than it earns, year after year.
CAPPED = ('T-bills', 'Short-term Treasuries')
HEADS = {
    'A': 'Ticker', 'B': 'Fund', 'C': 'Type', 'D': 'Expected return before fees', 'E': 'Fund fee', 'F': 'Volatility',
    'G': 'Ordinary income yield', 'H': 'Qualified dividend yield', 'S': 'Months of its own data', 'T': 'Borrowed history',
    'U': 'How much one-year returns varied', 'V': 'Benchmark', 'W': 'Benchmark, 1 year', 'X': 'Benchmark, 5 years a year',
    'Y': 'Benchmark, 10 years a year', 'Z': 'Benchmark since fund start, a year', 'AA': 'Benchmark period', 'AB': 'Yield note',
    'AC': 'Annual report', 'AD': 'Prospectus',
}
WIDTHS = (11, 58, 25, 14, 10, 12, 14, 14, 14, 14, 14, 14, 14, 14, 14, 18, 14, 110, 12, 34, 16, 50, 13, 13, 13, 15, 38, 62, 60, 60,
          14, *[11] * LISTED)
Put = Callable[..., None]
Row = Mapping[str, str]


@dataclass(frozen=True)
class Yields:
    """A fund's yields as decimals. ``reported`` is the ordinary yield before the cap, if the cap applies."""

    ordinary: float
    qualified: float
    reported: float
    note: str


def _rows(name: str, folder: Path) -> list[dict[str, str]]:
    """Read one data file."""
    with (folder / name).open(encoding='utf-8', newline='') as source:
        return list(csv.DictReader(source))


def _by_fund(name: str, key: str, folder: Path) -> dict[str, dict[str, str]]:
    """Read a file that has one row for each fund, in the order of ``FUNDS``."""
    rows = _rows(name, folder)
    if [row[key] for row in rows] != list(FUNDS):
        raise FundDataError(f'{name} does not hold each fund once, in order.')
    return {row[key]: row for row in rows}


def number(row: Row, name: str) -> float:
    """Return a figure that may not be missing."""
    try:
        value = float(row[name])
    except ValueError:
        value = math.nan
    if not math.isfinite(value):
        raise FundDataError(f'{row["ticker"]} has no {name.replace("_", " ")}.')
    return value


def percent(text: str) -> float | str:
    """Return a percentage as a decimal, or ``Not available``. A missing figure is never zero."""
    return round(float(text) / 100, 4) if text else NOT_AVAILABLE


def yields(row: Row) -> Yields:
    """Work out a fund's yields from the distributions of its last fiscal year.

    The yield is the income distributions a share, scaled to a full year, over the mean of the opening and closing
    price. Capital-gain distributions and returned capital are left out: they are not income.
    """
    total = number(row, 'income_distributions') * 365 / number(row, 'days')
    total = round(total / ((number(row, 'price_start') + number(row, 'price_end')) / 2), 4)
    note = ''
    if row['qualified_source'].startswith('https://'):
        note = f'The qualified share comes from the fund company: {row["qualified_source"]}'
    if row['qualified_dollars']:
        share = number(row, 'qualified_dollars') / number(row, 'taxable_dollars')
        if row['qualified_year']:
            note = (f'The report gives its qualified dividends for calendar year {row["qualified_year"]}. '
                    'They are divided by the distributions of the fiscal year.')
    elif row['qualified_share']:
        share = number(row, 'qualified_share') / 100
    else:
        share = 0.0
        note = NO_QUALIFIED_SHARE
    if not 0 <= share <= 1:
        raise FundDataError(f'{row["ticker"]} has a qualified share outside 0 to 100%.')
    qualified = round(total * share, 4)
    reported = ordinary = round(total - qualified, 4)
    if row['type'] in CAPPED:
        most = math.floor(((1 + RETURNS[row['type']]) * (1 - number(row, 'fund_fee') / 100) - 1) * 10_000) / 10_000
        if ordinary > most:
            ordinary = most
            note = f'Limited to the expected return after the fund fee. The fund paid {reported:.2%} a year.'
    return Yields(ordinary, qualified, reported, note)


def all_ordinary(ticker: str) -> bool:
    """Whether a stock or property fund's report gives no qualified share, so that its dividends all count as ordinary income."""
    row = facts()[ticker]
    return row['type'] in EARLY_LOSS and yields(row).note == NO_QUALIFIED_SHARE


def facts(folder: Path = FOLDER) -> dict[str, dict[str, str]]:
    """Return the fact row of each fund."""
    rows = _by_fund(FACTS, 'ticker', folder)
    for ticker, row in rows.items():
        if row['type'] not in RETURNS:
            raise FundDataError(f'{ticker} has the type {row["type"]!r}, which has no starting return.')
        for name in ('annual_report', 'fee_source'):
            if not row[name].startswith('https://www.sec.gov/Archives/'):
                raise FundDataError(f'{ticker} has no address for its {name.replace("_", " ")}.')
    return rows


def compound(yearly: list[dict[str, str]], name: str) -> float:
    """Return the compound yearly return of one column of the long-run table, as a decimal."""
    return round(math.prod(1 + float(row[name]) / 100 for row in yearly) ** (1 / len(yearly)) - 1, 4)


def _period(row: Row) -> str:
    """Say which years the benchmark returns cover."""
    since = f'; fund start {row["since"]}' if row['since'] else ''
    short = f'. The figure covers {row["days"]} days, not a full year' if int(row['days']) < 365 else ''
    return f'Periods ending {row["fiscal_year_end"]}{since}{short}'


def notes(risk: Mapping[str, Row]) -> tuple[str, ...]:
    """Return the lines a person needs to judge the figures. Each borrowed history is named."""
    borrowed = '; '.join(f'{fund} takes {row["months_borrowed"]} months from {row["borrowed_from"]}'
                         for fund, row in risk.items() if row['borrowed_from'])
    return (
        'These funds are examples, not recommendations. Being listed says nothing about whether a fund suits you.',
        'Expected returns are planning assumptions by type of fund. They are not forecasts or measured averages.',
        'The 7.5% for US stocks is below their long-run history, shown below.',
        'VGSH uses the T-bill return, which is probably low for a fund of one- to three-year Treasuries.',
        'VGIT uses the return of US bond funds, which is probably a little high for a fund of Treasuries alone.',
        'VXF holds the US companies outside the S&P 500. With a fund of the S&P 500 it covers nearly the same market as VTI.',
        'BNDX paid $2.15 of income a share in its last fiscal year and earned $1.26 of net investment income, so its yield may be high for later years.',
        'AVUS and DFAC get no extra return for their strategies.',
        'Benchmark returns are for comparison only. They cover different periods, so do not compare one row with another.',
        'Fees come from each fund’s newest prospectus on SEC.gov, up to November 2026.',
        'Yields are income distributions over the fund’s last fiscal year, divided by the mean of its opening and closing price.',
        'They leave out capital-gain distributions and returned capital. A first year shorter than that is scaled to a full one.',
        'Volatility and correlations come from monthly returns in SEC filings, October 2019 to July 2026, after fund fees.',
        f'Some funds are newer: {borrowed}.',
        f'SGOV’s figures start in {date.fromisoformat(FIRST_FULL["SGOV"] + "-01"):%B %Y}, and VBIL borrows from it, so both miss the fall of March 2020.',
        'The period holds no crisis as long as that of 2008. A worse market than any in these months is possible.',
        'Funds that hold nearly the same investments add little diversification. Their correlation is close to 1.',
        'Mark Y only for a fund of US Treasury bills, notes or bonds, not a municipal fund. State income tax then leaves out its interest. Federal tax still counts it.',
        'Y leaves out all of a fund’s interest and N leaves out none. The true share is often between: SGOV reported 95.14% for 2025.',
        'BND and other bond funds hold some Treasuries but are marked N, so their state tax is too high in Kansas, Oregon and Missouri.',
        'California allows it only if at least half of a fund’s assets qualify at the end of every quarter. Repurchase agreements do not count.',
    )


def configure(put: Put, folder: Path = FOLDER) -> None:
    """Write the sheet."""
    rows, risk = facts(folder), _by_fund(RISK, 'fund', folder)
    put(SHEET, 'A1', 'Funds', 'title')
    put(SHEET, 'A2', EDUCATIONAL, 'note')
    for column, text in HEADS.items():
        put(SHEET, f'{column}{HEAD_ROW}', text, 'header')
    for index, (ticker, row) in enumerate(rows.items(), FIRST_ROW):
        found, spread = yields(row), risk[ticker]
        lent = f'{spread["months_borrowed"]} months from {spread["borrowed_from"]}' if spread['borrowed_from'] else 'None'
        text = {'A': ticker, 'B': row['name'], 'C': row['type'], 'M': 'Y' if row['type'] in EARLY_LOSS else 'N',
                'P': 'Y' if ticker in TREASURY_INTEREST else 'N', 'T': lent, 'V': row['benchmark'], 'AA': _period(row), 'AB': found.note,
                'AC': row['annual_report'], 'AD': row['fee_source']}
        share = {'D': RETURNS[row['type']], 'E': round(number(row, 'fund_fee') / 100, 4), 'F': percent(spread['volatility_pct']),
                 'G': found.ordinary, 'H': found.qualified, 'U': percent(spread['yearly_spread_pct']), 'W': percent(row['one_year']),
                 'X': percent(row['five_years']), 'Y': percent(row['ten_years']),
                 'Z': percent(row['since_start']) if row['since'] else ''}
        for column, value in text.items():
            if value:
                put(SHEET, f'{column}{index}', value, 'report_label')
        for column, figure in share.items():
            if figure != '':
                put(SHEET, f'{column}{index}', figure, 'report_percent')
        put(SHEET, f'S{index}', int(spread['months']) - int(spread['months_borrowed']), 'report_case_age')
    put(SHEET, f'A{NOTES_ROW}', 'About these figures', 'band')
    if len(notes(risk)) != NOTE_LINES:
        raise FundDataError(f'The sheet has room for {NOTE_LINES} notes, not {len(notes(risk))}.')
    for index, line in enumerate(notes(risk), NOTES_ROW + 1):
        put(SHEET, f'A{index}', line, 'note')
    _history(put, _rows(YEARLY, folder))
    _correlations(put, _by_fund(CORRELATIONS, 'fund', folder))


def _history(put: Put, yearly: list[dict[str, str]]) -> None:
    """Write the long-run history. The engine never reads it."""
    years = f'{yearly[0]["year"]} to {yearly[-1]["year"]}'
    put(SHEET, f'A{HISTORY_ROW}', 'Long-run history, for comparison', 'band')
    for column, text in {'B': 'Investment', 'C': 'Years', 'D': 'Compound return a year'}.items():
        put(SHEET, f'{column}{HISTORY_ROW + 1}', text, 'header')
    for index, (label, name) in enumerate((('S&P 500, with dividends', 'sp500_pct'), ('3-month US T-bills', 'tbill_pct')), HISTORY_ROW + 2):
        put(SHEET, f'B{index}', label, 'report_label')
        put(SHEET, f'C{index}', years, 'report_label')
        put(SHEET, f'D{index}', compound(yearly, name), 'report_percent')
    put(SHEET, f'A{HISTORY_ROW + 4}', 'Source: Aswath Damodaran, NYU Stern, https://pages.stern.nyu.edu/~adamodar/', 'note')
    put(SHEET, f'A{HISTORY_ROW + 5}', 'Other types have no long history here. Use the benchmark returns beside each fund.', 'note')


def _correlations(put: Put, table: Mapping[str, Row]) -> None:
    """Write the correlation of each pair of funds."""
    label = get_column_letter(CORRELATION_COLUMN)
    put(SHEET, f'{label}{HEAD_ROW}', 'Correlation of monthly returns', 'header')
    for offset, ticker in enumerate(FUNDS):
        column = get_column_letter(CORRELATION_COLUMN + 1 + offset)
        put(SHEET, f'{column}{HEAD_ROW}', ticker, 'header')
        put(SHEET, f'{label}{FIRST_ROW + offset}', ticker, 'report_label')
        for index, other in enumerate(FUNDS, FIRST_ROW):
            put(SHEET, f'{column}{index}', float(table[other][ticker]), 'report_correlation')
