"""Rebuild each listed fund's volatility and correlations from the monthly returns in its SEC filings.

``fund_data/returns-by-filing.csv`` holds three monthly returns for each Form N-PORT filing, with the filing's
address. ``tables`` checks them and works out the three derived files beside it. Nobody edits a derived file by
hand: ``python tools/fund_risk.py --write`` rebuilds them, and a test compares them with a rebuild.

The period is October 2019 to July 2026, the months every older fund has. A fund that starts later takes the
months before its first full month from the fund ``FILL`` names. SGOV has no older match in the list, so its
figures use its own months only.
"""

from __future__ import annotations

import csv
import io
import math
import re
import sys
from collections.abc import Mapping, Sequence
from hashlib import sha256
from pathlib import Path
from statistics import median

FOLDER = Path(__file__).resolve().parent / 'fund_data'
SOURCE = 'returns-by-filing.csv'
START, END = '2019-10', '2026-07'
FIRST_FULL = {'BKLC': '2020-05', 'BKAG': '2020-05', 'SGOV': '2020-06', 'VBIL': '2025-03', 'DFAC': '2021-05'}
FILL = {'DFAC': 'AVUS', 'BKLC': 'IVV', 'BKAG': 'AGG', 'VBIL': 'SGOV'}
FUNDS = ('VTI', 'ITOT', 'SCHB', 'SPTM', 'AVUS', 'DFAC', 'VOO', 'IVV', 'SPYM', 'BKLC', 'VXF', 'VEA', 'SCHF', 'SPDW', 'IEFA',
         'VXUS', 'VWO', 'SCHE', 'SPEM', 'IEMG', 'VT', 'SPGM', 'BND', 'AGG', 'SPAB', 'SCHZ', 'BKAG', 'BNDW', 'BNDX', 'SGOV', 'VBIL',
         'VGSH', 'VGIT', 'VNQ', 'SCHH')
# What each fund is compared with every month, and how far it may stand from it, in percentage points. A group compares
# each fund with the middle of the others. A blend compares one fund with a mix of others that follows nearly the same
# market. VGSH and VGIT have no close match: their blends find a gross error only. VXF and BNDX are each the rest of a
# fund that holds them: VTI is about 85% VOO and 15% VXF, and BNDW is about half BND and half BNDX.
PEERS: tuple[tuple[tuple[str, ...], float], ...] = (
    (('VTI', 'ITOT', 'SCHB'), 0.3),
    (('VTI', 'ITOT', 'SCHB', 'SPTM', 'AVUS', 'DFAC'), 3.0),
    (('VOO', 'IVV', 'SPYM'), 0.3),
    (('VOO', 'IVV', 'SPYM', 'BKLC'), 3.0),
    (('VEA', 'SCHF', 'SPDW', 'IEFA'), 3.0),
    (('VWO', 'SCHE', 'SPEM', 'IEMG'), 3.0),
    (('VT', 'SPGM'), 3.0),
    (('BND', 'AGG', 'SPAB', 'SCHZ', 'BKAG'), 0.5),
    (('SGOV', 'VBIL'), 0.1),
    (('VNQ', 'SCHH'), 3.0),
)
BLENDS: tuple[tuple[str, dict[str, float], float], ...] = (
    ('VXUS', {'VEA': 0.75, 'VWO': 0.25}, 0.5),
    ('BNDW', {'BND': 1.0}, 1.6),
    ('VGSH', {'BND': 0.3, 'SGOV': 0.7}, 1.4),
    ('VXF', {'VTI': 20 / 3, 'VOO': -17 / 3}, 1.5),
    ('BNDX', {'BNDW': 2.0, 'BND': -1.0}, 1.6),
    ('VGIT', {'BND': 0.7, 'VGSH': 0.3}, 1.2),
)
# A T-bill fund's return moves slowly, so each month is also compared with the month before.
SLOW = {'SGOV': 0.15, 'VBIL': 0.15}
# The filing table this release was checked with. A yearly refresh changes it on purpose.
SOURCE_SHA256 = '4bd66e25f38cc7031d12b22587316c538ab4a0893af9d494c341d09a0ad57399'
_KOREA = 'MSCI counts South Korea as an emerging market and FTSE Russell counts it as developed. {} That is the likely cause, not a confirmed one.'
_IEFA = _KOREA.format('IEFA follows MSCI, so it leaves South Korea out and its peers hold it.')
_IEMG = _KOREA.format('IEMG follows MSCI, so it holds South Korea and its peers leave it out.')
# A month in which a fund stands further from its peers than the limit, and why it is kept.
_VGIT = ('In March 2020 Treasury prices rose and corporate bonds fell. VGIT holds Treasuries only and BND holds both. '
         'That is the likely cause, not a confirmed one.')
REASONS = {('IEFA', '2026-04'): _IEFA, ('IEMG', '2026-05'): _IEMG, ('IEMG', '2026-07'): _IEMG, ('VGIT', '2020-03'): _VGIT}

# A month whose return a corrected filing changed, and why. None did up to July 2026.
CORRECTIONS: dict[tuple[str, str], str] = {}

Series = dict[str, float]


class FundDataError(ValueError):
    """The filing data is incomplete, contradicts itself, or holds a return that needs an explanation."""


def month_before(period: str, back: int) -> str:
    """Return the month that is ``back`` months before a period-end date."""
    number = int(period[:4]) * 12 + int(period[5:7]) - 1 - back
    return f'{number // 12}-{number % 12 + 1:02}'


def read_filings(folder: Path = FOLDER) -> list[dict[str, str]]:
    """Return the rows of the filing table. A table other than the checked one is refused."""
    content = (folder / SOURCE).read_bytes()
    if sha256(content).hexdigest() != SOURCE_SHA256:
        raise FundDataError(f'{SOURCE} is not the file that was checked. If you refreshed it on purpose, update SOURCE_SHA256.')
    return list(csv.DictReader(io.StringIO(content.decode('utf-8'))))


def own_returns(rows: Sequence[Mapping[str, str]]) -> dict[str, Series]:
    """Return each fund's own monthly returns in percent, in the order of ``FUNDS``.

    A corrected filing (NPORT-P/A) outranks an ordinary one whatever their dates, and the latest correction wins. One
    that changes a return needs its reason in ``CORRECTIONS``. Two ordinary filings that disagree on a month are
    refused, and so is a fund with more than one series or share class.
    """
    for ticker in FUNDS:
        ids = {(row['series'], row['class']) for row in rows if row['ticker'] == ticker}
        if len(ids) != 1:
            raise FundDataError(f'{ticker} has {len(ids)} share classes. Expected one.')
    if unknown := sorted({row['ticker'] for row in rows} - set(FUNDS)):
        raise FundDataError(f'Not in the list: {", ".join(unknown)}.')
    funds: dict[str, Series] = {ticker: {} for ticker in FUNDS}
    changed: set[tuple[str, str]] = set()
    for row in sorted(rows, key=lambda item: (item['form'] != 'NPORT-P', item['filed'], item['url'])):
        if row['form'] not in ('NPORT-P', 'NPORT-P/A'):
            raise FundDataError(f'{row["ticker"]}: {row["form"]} is not a form this reads.')
        if not re.fullmatch(r'\d{4}-\d\d-\d\d', row['period']) or not row['url'].startswith('https://www.sec.gov/Archives/'):
            raise FundDataError(f'{row["ticker"]}: a filing has no valid period or address.')
        for back, name in ((2, 'rtn1'), (1, 'rtn2'), (0, 'rtn3')):
            if row[name] == 'N/A':
                continue
            month, value, series = month_before(row['period'], back), float(row[name]), funds[row['ticker']]
            if not math.isfinite(value) or not -100 < value < 100:
                raise FundDataError(f'{row["ticker"]} {month}: {row[name]} is not a monthly return.')
            if series.get(month, value) != value:
                if row['form'] == 'NPORT-P':
                    raise FundDataError(f'{row["ticker"]} {month} is given twice: {series[month]} and {value}.')
                changed.add((row['ticker'], month))
            series[month] = value
    if changed != CORRECTIONS.keys():
        raise FundDataError('Corrected filings changed a return, or CORRECTIONS names one that did not change: '
                            + ', '.join(f'{fund} {month}' for fund, month in sorted(changed ^ CORRECTIONS.keys())) + '.')
    return funds


def months() -> list[str]:
    """Return every month of the period."""
    count = (int(END[:4]) - int(START[:4])) * 12 + int(END[5:]) - int(START[5:]) + 1
    return [month_before(f'{END}-01', back) for back in range(count - 1, -1, -1)]


def fill(own: Mapping[str, Series]) -> tuple[dict[str, Series], dict[str, int]]:
    """Return the returns of the period with late starts filled, and how many months of each fund are filled."""
    period = months()
    result: dict[str, Series] = {}
    counts: dict[str, int] = {}
    for fund in FUNDS:
        first = FIRST_FULL.get(fund, START)
        if missing := [month for month in period if month >= first and month not in own[fund]]:
            raise FundDataError(f'{fund} has no return for {", ".join(missing)}.')
        kept = {month: own[fund][month] for month in period if month >= first}
        donor = own.get(FILL.get(fund, ''), {})
        start = FIRST_FULL.get(FILL.get(fund, ''), START)
        extra = {month: donor[month] for month in period if start <= month < first and month in donor}
        result[fund], counts[fund] = extra | kept, len(extra)
    return result, counts


def far_from_peers(data: Mapping[str, Series]) -> dict[tuple[str, str], float]:
    """Return each month in which a fund stands further from its match than the limit. Borrowed months are left out."""
    own = {fund: {month: value for month, value in series.items() if month >= FIRST_FULL.get(fund, START)}
           for fund, series in data.items()}
    found: dict[tuple[str, str], float] = {}

    def judge(fund: str, month: str, gap: float, limit: float) -> None:
        """Keep the gap when it is over its limit."""
        if abs(gap) > limit:
            found[fund, month] = gap

    for month in months():
        for group, limit in PEERS:
            held = {fund: own[fund][month] for fund in group if month in own[fund]}
            for fund, value in held.items():
                if others := [other for name, other in held.items() if name != fund]:
                    judge(fund, month, value - median(others), limit)
        for fund, mix, limit in BLENDS:
            if all(month in own[name] for name in (fund, *mix)):
                judge(fund, month, own[fund][month] - math.fsum(weight * own[name][month] for name, weight in mix.items()), limit)
        for fund, limit in SLOW.items():
            before = month_before(f'{month}-01', 1)
            if month in own[fund] and before in own[fund]:
                judge(fund, month, own[fund][month] - own[fund][before], limit)
    return found


def moments(a: Series, b: Series) -> tuple[float, float, float]:
    """Return two monthly standard deviations and the covariance over the months both series have."""
    shared = sorted(a.keys() & b.keys())
    x, y = [a[month] for month in shared], [b[month] for month in shared]
    middle_x, middle_y, count = math.fsum(x) / len(x), math.fsum(y) / len(y), len(shared) - 1
    return (math.sqrt(math.fsum((v - middle_x) ** 2 for v in x) / count),
            math.sqrt(math.fsum((v - middle_y) ** 2 for v in y) / count),
            math.fsum((v - middle_x) * (w - middle_y) for v, w in zip(x, y, strict=True)) / count)


def correlation(a: Series, b: Series) -> float:
    """Return the correlation of two series over the months both have."""
    first, second, covariance = moments(a, b)
    return covariance / (first * second)


def yearly_spread(series: Series) -> float:
    """Return the standard deviation of the returns over every 12 months in a row, in percent."""
    order = sorted(series)
    years = [100 * (math.prod(1 + series[month] / 100 for month in order[i:i + 12]) - 1) for i in range(len(order) - 11)]
    middle = math.fsum(years) / len(years)
    return math.sqrt(math.fsum((value - middle) ** 2 for value in years) / (len(years) - 1))


def smallest_pivot(matrix: Sequence[Sequence[float]]) -> float:
    """Return the smallest Cholesky pivot. Zero or less means the market simulation cannot use the table."""
    low = [[0.0] * len(matrix) for _ in matrix]
    least = math.inf
    for i in range(len(matrix)):
        for j in range(i + 1):
            rest = matrix[i][j] - math.fsum(low[i][k] * low[j][k] for k in range(j))
            if i != j:
                low[i][j] = rest / low[j][j]
                continue
            least = min(least, rest)
            if rest <= 0:
                return rest
            low[i][i] = math.sqrt(rest)
    return least


def _table(heads: Sequence[str], rows: Sequence[Sequence[object]]) -> str:
    """Return one derived file as text."""
    out = io.StringIO()
    writer = csv.writer(out, lineterminator='\n')
    writer.writerow(heads)
    writer.writerows(rows)
    return out.getvalue()


def tables(rows: Sequence[Mapping[str, str]]) -> dict[str, str]:
    """Check the filing data and return the text of each derived file by its name."""
    data, counts = fill(own_returns(rows))
    gaps = far_from_peers(data)
    if gaps.keys() != REASONS.keys():
        new = [f'{fund} {month} ({gaps[fund, month]:+.2f} points)' for fund, month in sorted(gaps.keys() - REASONS.keys())]
        old = [f'{fund} {month}' for fund, month in sorted(REASONS.keys() - gaps.keys())]
        raise FundDataError(f'Far from its peers with no reason: {", ".join(new) or "none"}. '
                            f'A reason with no such month: {", ".join(old) or "none"}.')
    matrix = [[1.0 if a == b else round(correlation(data[a], data[b]), 6) for b in FUNDS] for a in FUNDS]
    if smallest_pivot(matrix) <= 0:
        raise FundDataError('The correlations cannot be used together in a market simulation.')
    risk = [(fund, f'{moments(data[fund], data[fund])[0] * math.sqrt(12):.2f}', f'{yearly_spread(data[fund]):.2f}',
             len(data[fund]), counts[fund], FILL.get(fund, '')) for fund in FUNDS]
    return {
        'monthly-returns.csv': _table(('month', *FUNDS), [(m, *(data[f].get(m, '') for f in FUNDS)) for m in months()]),
        'risk.csv': _table(('fund', 'volatility_pct', 'yearly_spread_pct', 'months', 'months_borrowed', 'borrowed_from'), risk),
        'correlations.csv': _table(('fund', *FUNDS), [(f, *(f'{v:.6f}' for v in row)) for f, row in zip(FUNDS, matrix, strict=True)]),
    }


def main(arguments: Sequence[str]) -> int:
    """Rebuild the derived files, or compare them with a rebuild and name each one that differs."""
    if list(arguments) not in (['--write'], ['--check']):
        print('Use --write or --check.')
        return 2
    built = tables(read_filings())
    if arguments[0] == '--write':
        for name, text in built.items():
            (FOLDER / name).write_text(text, encoding='utf-8')
        return 0
    different = [name for name, text in built.items()
                 if not (FOLDER / name).exists() or (FOLDER / name).read_text(encoding='utf-8') != text]
    print('Different from a rebuild: ' + ', '.join(different) if different else f'{len(built)} files equal a rebuild.')
    return 1 if different else 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
