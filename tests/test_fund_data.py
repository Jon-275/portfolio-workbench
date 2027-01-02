"""Hold the listed funds' return data to its checks, and the derived tables to a rebuild from the filings."""

from __future__ import annotations

from collections.abc import Callable
from contextlib import nullcontext
import csv
from hashlib import sha256
import http.client
from itertools import combinations
import math
from random import Random
import shutil
import urllib.error
import urllib.request
import zipfile
from io import BytesIO, StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from types import SimpleNamespace
from unittest.mock import patch

import collect_fund_data
import fund_layout
import fund_list
import fund_risk

Rows = list[dict[str, str]]


def find(rows: Rows, ticker: str, period: str) -> dict[str, str]:
    """Return the first filing of a fund for one period."""
    return next(row for row in rows if (row['ticker'], row['period']) == (ticker, period))


class FundRisk(TestCase):
    """The stored tables are what the filings give, and a planted error in the filings is refused by name."""

    @classmethod
    def setUpClass(cls) -> None:
        """Read the filings once."""
        cls.rows = fund_risk.read_filings()

    def refused(self, words: str, change: Callable[[Rows], None]) -> None:
        """Plant one error in a copy of the filings and expect a refusal that says these words."""
        rows = [dict(row) for row in self.rows]
        change(rows)
        self.assertNotEqual(rows, self.rows)
        with self.assertRaisesRegex(fund_risk.FundDataError, words):
            fund_risk.tables(rows)

    def test_every_stored_table_equals_a_rebuild(self) -> None:
        """Nobody can edit a volatility or a correlation by hand."""
        built = fund_risk.tables(self.rows)
        self.assertEqual({path.name for path in fund_risk.FOLDER.glob('*.csv')} & {*built}, {*built})
        for name, text in built.items():
            with self.subTest(file=name):
                self.assertEqual((fund_risk.FOLDER / name).read_text(encoding='utf-8'), text)

    def test_the_order_of_the_filings_does_not_matter(self) -> None:
        """The later filing wins by its date, not by its place in the file."""
        self.assertEqual(fund_risk.tables(self.rows[::-1]), fund_risk.tables(self.rows))

    def test_the_period_and_the_borrowed_months_are_these(self) -> None:
        """82 months, 74 for the two T-bill funds, and four funds with borrowed months. The layout lists as many funds."""
        built = fund_risk.tables(self.rows)
        risk = {row['fund']: row for row in csv.DictReader(StringIO(built['risk.csv']))}
        self.assertEqual((len(fund_risk.months()), len(risk), fund_layout.LISTED), (82, 35, 35))
        self.assertEqual({fund: row['months'] for fund, row in risk.items() if row['months'] != '82'}, {'SGOV': '74', 'VBIL': '74'})
        self.assertEqual({fund: (row['months_borrowed'], row['borrowed_from']) for fund, row in risk.items() if row['months_borrowed'] != '0'},
                         {'DFAC': ('19', 'AVUS'), 'BKLC': ('7', 'IVV'), 'BKAG': ('7', 'AGG'), 'VBIL': ('57', 'SGOV')})

    def test_the_correlations_can_be_used_together(self) -> None:
        """The table is symmetric with ones on its diagonal, and one false value makes it unusable."""
        table = [[float(value) for value in row[1:]] for row in csv.reader(StringIO(fund_risk.tables(self.rows)['correlations.csv']))
                 if row[0] != 'fund']
        self.assertEqual(table, [list(column) for column in zip(*table, strict=True)])
        self.assertEqual({table[i][i] for i in range(35)}, {1.0})
        self.assertGreater(fund_risk.smallest_pivot(table), 0)
        first, second = fund_risk.FUNDS.index('VTI'), fund_risk.FUNDS.index('VOO')
        table[first][second] = table[second][first] = 0.98
        self.assertLessEqual(fund_risk.smallest_pivot(table), 0)

    def test_the_funds_listed_before_keep_their_figures(self) -> None:
        """Without the three funds added on January 1, 2027, every table is the one of the 32 funds, to the last digit."""
        added = {'VXF', 'BNDX', 'VGIT'}
        for name, digest in BEFORE.items():
            rows = list(csv.reader(StringIO(fund_risk.tables(self.rows)[name])))
            kept = [place for place, head in enumerate(rows[0]) if head not in added]
            out = StringIO()
            csv.writer(out, lineterminator='\n').writerows([row[place] for place in kept] for row in rows if row[0] not in added)
            with self.subTest(file=name):
                self.assertEqual(sha256(out.getvalue().encode('utf-8')).hexdigest(), digest)

    def test_ten_funds_of_one_market_can_be_used_together(self) -> None:
        """VTI is nearly VOO and VXF together, and BNDW nearly BND and BNDX. Six decimals still keep every such plan usable."""
        table = {row[0]: dict(zip(fund_risk.FUNDS, map(float, row[1:]), strict=True))
                 for row in csv.reader(StringIO(fund_risk.tables(self.rows)['correlations.csv'])) if row[0] != 'fund'}

        def pivot(funds: tuple[str, ...]) -> float:
            """The smallest pivot of the funds' own table, in the order a person lists them."""
            return fund_risk.smallest_pivot([[table[a][b] for b in funds] for a in funds])
        stocks = fund_risk.FUNDS[:fund_risk.FUNDS.index('VXF') + 1]
        for count in range(3, 11):
            for funds in combinations(stocks, count):
                self.assertGreater(pivot(funds), 0, funds)
        bonds = ('BND', 'AGG', 'SPAB', 'SCHZ', 'BKAG', 'BNDW', 'BNDX', 'VGIT', 'VGSH', 'SGOV')
        self.assertGreater(min(pivot(bonds), pivot(bonds[::-1])), 0)
        chance = Random(2027)
        for _ in range(4000):
            funds = tuple(chance.sample(fund_risk.FUNDS, 10))
            self.assertGreater(pivot(funds), 0, funds)

    def test_a_missing_month_is_refused(self) -> None:
        """A quarter without a filing leaves three months out."""
        self.refused('VTI has no return for 2024-01, 2024-02, 2024-03',
                     lambda rows: rows.remove(find(rows, 'VTI', '2024-03-31')))

    def test_a_month_given_twice_is_refused(self) -> None:
        """Two filings of the same kind may not disagree."""
        def change(rows: Rows) -> None:
            """Add the quarter again with another return."""
            rows.append({**find(rows, 'BND', '2024-03-31'), 'rtn2': '-1.0'})
        self.refused('BND 2024-02 is given twice', change)

    def test_a_shifted_quarter_is_refused(self) -> None:
        """The months of one filing in the wrong order put the fund far from its peers."""
        def change(rows: Rows) -> None:
            """Move the three returns of March 2020 back by one month."""
            row = find(rows, 'IVV', '2020-03-31')
            row['rtn1'], row['rtn2'], row['rtn3'] = row['rtn2'], row['rtn3'], row['rtn1']
        self.refused('IVV 2020-01', change)

    def test_a_flipped_sign_is_refused(self) -> None:
        """A bond fund that rises when its peers fall."""
        def change(rows: Rows) -> None:
            """Drop the minus sign of one month."""
            row = find(rows, 'AGG', '2022-08-31')
            self.assertTrue(row['rtn3'].startswith('-'))
            row['rtn3'] = row['rtn3'][1:]
        self.refused('AGG 2022-08', change)

    def test_a_second_share_class_is_refused(self) -> None:
        """Vanguard funds have several classes with nearly the same returns, so the returns alone would not show it."""
        self.refused('VOO has 2 share classes', lambda rows: find(rows, 'VOO', '2024-03-31').update({'class': 'C000000001'}))

    def test_funds_without_a_close_match_are_checked_too(self) -> None:
        """One return ten times too large, or with its sign flipped, is refused in each fund that no peer group covers."""
        for ticker, month, factor in (('SGOV', '2023-06', 10), ('BNDW', '2023-11', 10), ('VGSH', '2023-03', 10), ('VXUS', '2020-03', -1),
                                      ('VXF', '2024-03', 10), ('VXF', '2020-03', -1), ('VGIT', '2023-03', 10), ('BNDX', '2023-03', 10)):
            def change(rows: Rows, ticker: str = ticker, month: str = month, factor: int = factor) -> None:
                """Multiply one month's return."""
                for row in rows:
                    for back, name in ((2, 'rtn1'), (1, 'rtn2'), (0, 'rtn3')):
                        if row['ticker'] == ticker and fund_risk.month_before(row['period'], back) == month:
                            row[name] = str(factor * float(row[name]))
            with self.subTest(fund=ticker):
                self.refused(f'{ticker} {month}', change)

    def test_a_small_error_in_a_near_copy_is_refused(self) -> None:
        """VOO, IVV and SPYM follow one index, so they may not differ by one point."""
        def change(rows: Rows) -> None:
            """Add one point to one month."""
            row = find(rows, 'VOO', '2024-03-31')
            row['rtn1'] = str(float(row['rtn1']) + 1)
        self.refused('VOO 2024-01', change)

    def test_a_correction_outranks_an_ordinary_filing_and_needs_a_reason(self) -> None:
        """A later ordinary filing does not undo a correction, and a changed return is never taken in silence."""
        def add(form: str, filed: str, value: str) -> Callable[[Rows], None]:
            """Return a change that files the first quarter of 2024 again."""
            return lambda rows: rows.append({**find(rows, 'VXUS', '2024-01-31'), 'form': form, 'filed': filed, 'rtn3': value})
        self.refused('Corrected filings changed a return.*VXUS 2024-01', add('NPORT-P/A', '2024-05-01', '-1.2'))
        rows = [dict(row) for row in self.rows]
        add('NPORT-P/A', '2024-05-01', '-1.2')(rows)
        rows.append({**find(self.rows, 'VXUS', '2024-01-31'), 'filed': '2024-09-01'})
        with patch.dict(fund_risk.CORRECTIONS, {('VXUS', '2024-01'): 'a test'}):
            self.assertEqual(fund_risk.own_returns(rows)['VXUS']['2024-01'], -1.2)

    def test_an_edited_filing_table_is_refused(self) -> None:
        """An edit below every limit is still found: the table has a checksum."""
        with TemporaryDirectory() as folder:
            text = (fund_risk.FOLDER / fund_risk.SOURCE).read_text(encoding='utf-8')
            (Path(folder) / fund_risk.SOURCE).write_text(text.replace('1.44628099', '1.44628098'), encoding='utf-8')
            with self.assertRaisesRegex(fund_risk.FundDataError, 'is not the file that was checked'):
                fund_risk.read_filings(Path(folder))

    def test_a_reason_must_belong_to_a_gap(self) -> None:
        """A gap that a corrected filing removes takes its reason with it."""
        def change(rows: Rows) -> None:
            """Give IEMG its peers' July 2026."""
            find(rows, 'IEMG', '2026-08-31')['rtn2'] = '-0.4'
        self.refused('A reason with no such month: IEMG 2026-07', change)


READ_BY_A_PERSON = {
    'facts.csv': '63bfe5fd32d1558765282d33bdb54c36510930982f2c7019027e81921a22fb54',
    'prospectus-returns.csv': '024f58360f29f55349875a53f9064fbc76535d3a34705b9acf644c044db43ac0',
}
# The derived tables of the 32 funds listed before VXF, BNDX and VGIT, as commit 2de24438 held them.
BEFORE = {
    'risk.csv': 'ef9c304384ebc44762a7719aef681e1a0ae0b681024ee24700efa75d7f199905',
    'correlations.csv': 'f1340eaf9cb48d23af4a4481d952b5dc3ebcf58b330144a9c9449dda14324ea4',
    'monthly-returns.csv': 'ecc97788a88d1ef9442687c4cad9173dc3d06fafae33fc2036c991e749455fc8',
}
# How many stated returns the filings can be compared with. A lost row lowers a count.
COMPARED = {'year': 191, 'quarter': 60, 'part year': 17}


def filed_return(own: dict[str, float], first: str, months: int) -> float | None:
    """Compound a fund's monthly returns in percent, or return None when the filings do not cover the period."""
    start = int(first[:4]) * 12 + int(first[5:7]) - 1
    names = [f'{number // 12}-{number % 12 + 1:02}' for number in range(start, start + months)]
    if any(name not in own for name in names):
        return None
    return 100 * (math.prod(1 + own[name] / 100 for name in names) - 1)


class FundFacts(TestCase):
    """The filings agree with each fund's prospectus and annual report, which other people wrote."""

    # The two SEC filings disagree about IEMG in the first quarter of 2020: -24.66% from the monthly returns and -24.40%
    # in the prospectus. The whole gap of the year comes from that quarter. No filing says why, so the monthly return stays.
    IEMG_2020 = {('IEMG', '2020'), ('IEMG', 'worst quarter')}
    NO_2025 = {'SCHB', 'AVUS', 'SCHF', 'SCHE', 'IEMG', 'BNDW', 'VGSH', 'VGIT'}

    @classmethod
    def setUpClass(cls) -> None:
        """Read the data once."""
        cls.own = fund_risk.own_returns(fund_risk.read_filings())
        cls.facts = fund_list.facts()
        with (fund_risk.FOLDER / 'prospectus-returns.csv').open(encoding='utf-8', newline='') as source:
            cls.stated = list(csv.DictReader(source))

    def test_the_read_figures_are_the_reviewed_ones(self) -> None:
        """A person read these two files out of the reports, and a second reader checked them. Review an edit, then change its digest."""
        self.assertEqual({name: sha256((fund_risk.FOLDER / name).read_bytes()).hexdigest() for name in READ_BY_A_PERSON}, READ_BY_A_PERSON)

    def test_each_fund_is_the_one_in_the_filings(self) -> None:
        """The series and share class beside each fund are those its monthly returns come from."""
        filed = {(row['ticker'], row['series'], row['class']) for row in fund_risk.read_filings()}
        self.assertEqual({(ticker, row['series'], row['share_class']) for ticker, row in self.facts.items()}, filed)

    def test_each_year_and_quarter_equals_the_prospectus(self) -> None:
        """Years find a wrong month. The best and worst quarter and the part year find months in the wrong order."""
        far, compared = set(), dict.fromkeys(('year', 'quarter', 'part year'), 0)
        for row in self.stated:
            own, period, stated = self.own[row['fund']], row['period'], float(row['return_pct'])
            if period.endswith('quarter'):
                last = max(other['period'] for other in self.stated if other['fund'] == row['fund'] and len(other['period']) == 4)
                every = [filed_return(own, f'{year}-{month:02}', 3) for year in range(2020, int(last) + 1) for month in (1, 4, 7, 10)]
                if row['fund'] in ('DFAC', 'BKLC', 'BKAG') or None in every:
                    continue  # The stated quarter may come before the fund's own months.
                kind, value = 'quarter', (max if period.startswith('best') else min)(every)
            elif len(period) == 4:
                kind, value = 'year', filed_return(own, f'{period}-01', 12)
            else:
                kind, value = 'part year', filed_return(own, f'{period[:4]}-01', int(period[5:7]))
            if value is None:
                self.assertIn(row['fund'], fund_risk.FIRST_FULL, period)
                continue
            compared[kind] += 1
            if abs(value - stated) > 0.05:
                far.add((row['fund'], period))
        self.assertEqual(far, self.IEMG_2020)
        self.assertEqual(compared, COMPARED)

    def test_the_years_without_a_prospectus_figure_are_known(self) -> None:
        """Eight funds had no 2025 figure yet, and VBIL has no full year before 2026."""
        years = {(row['fund'], row['period']) for row in self.stated}
        missing = {(fund, str(year)) for fund in fund_risk.FUNDS for year in range(2020, 2026)
                   if filed_return(self.own[fund], f'{year}-01', 12) is not None and (fund, str(year)) not in years}
        self.assertEqual(missing, {(fund, '2025') for fund in self.NO_2025})

    def test_each_fiscal_year_equals_the_annual_report(self) -> None:
        """This also shows that the prices and distributions beside it belong to the right fund and share class."""
        for ticker, row in self.facts.items():
            year, month = int(row['fiscal_year_end'][:4]), int(row['fiscal_year_end'][5:7])
            value = filed_return(self.own[ticker], f'{year - 1}-{month + 1:02}' if month < 12 else f'{year}-01', 12)
            if ticker == 'VBIL':
                self.assertIsNone(value)
                continue
            with self.subTest(fund=ticker):
                self.assertAlmostEqual(value, float(row['fund_return']), delta=0.05)

    def test_prices_and_distributions_explain_the_total_return(self) -> None:
        """Price change plus income comes close to the total return. A slip in one of the three figures does not."""
        for ticker, row in self.facts.items():
            start, end, paid = (float(row[name]) for name in ('price_start', 'price_end', 'income_distributions'))
            other = {'VNQ': 0.852}.get(ticker, 0)  # Returned capital is not income, but it is part of the return.
            with self.subTest(fund=ticker):
                gap = float(row['fund_return']) - 100 * ((end + paid + other) / start - 1)
                # Reinvested income earns part of the year's return, so the gap is at most that share of the income.
                self.assertLess(abs(gap), 0.08 + (paid + other) / start * abs(float(row['fund_return'])))

    def test_volatility_against_long_history(self) -> None:
        """US stocks sit between two long periods. T-bills do not, because a century of rate changes is not a year's risk."""
        with (fund_risk.FOLDER / fund_list.YEARLY).open(encoding='utf-8', newline='') as source:
            yearly = [float(row['sp500_pct']) for row in csv.DictReader(source)]

        def spread(values: list[float]) -> float:
            """Return the sample standard deviation."""
            mean = math.fsum(values) / len(values)
            return math.sqrt(math.fsum((value - mean) ** 2 for value in values) / (len(values) - 1))
        with (fund_risk.FOLDER / fund_list.RISK).open(encoding='utf-8', newline='') as source:
            risk = {row['fund']: float(row['volatility_pct']) for row in csv.DictReader(source)}
        for ticker in ('VOO', 'IVV', 'SPYM'):
            self.assertTrue(spread(yearly[-50:]) < risk[ticker] < spread(yearly), ticker)


SEC = 'https://www.sec.gov/Archives/edgar/data/'
# Four rows of the sheet, typed from the reports: an ordinary fund, one with a short history, a Treasury fund and one with returned capital.
SHOWN = {
    4: ('Ticker', 'Fund', 'Type', 'Expected return before fees', 'Fund fee', 'Volatility', 'Ordinary income yield',
        'Qualified dividend yield', 'Months of its own data', 'Borrowed history', 'How much one-year returns varied', 'Benchmark',
        'Benchmark, 1 year', 'Benchmark, 5 years a year', 'Benchmark, 10 years a year', 'Benchmark since fund start, a year',
        'Benchmark period', 'Yield note', 'Annual report', 'Prospectus'),
    5: ('VTI', 'Vanguard Total Stock Market ETF', 'US stocks', 0.075, 0.0003, 0.1729, 0.0008, 0.0112, 82, 'None', 0.1689,
        'CRSP US Total Market Index', 0.1715, 0.1308, 0.1425, None, 'Periods ending 2025-12-31', None,
        SEC + '36405/000110465926021502/tm263123d1_ncsr.htm', SEC + '36405/000003640526000181/'),
    35: ('VBIL', 'Vanguard 0-3 Month Treasury Bill ETF', 'T-bills', 0.035, 0.0006, 0.0063, 0.0343, 0.0, 17, '57 months from SGOV', 0.0213,
         'Bloomberg US Treasury Bills 0-3 Months', 'Not available', 'Not available', 'Not available', 0.0291,
         'Periods ending 2025-12-31; fund start 2025-02-07. The figure covers 328 days, not a full year',
         'Limited to the expected return after the fund fee. The fund paid 3.48% a year.',
         SEC + '862084/000110465926021504/tm263123d2_ncsr.htm', SEC + '862084/000086208426000057/'),
    37: ('VGIT', 'Vanguard Intermediate-Term Treasury ETF', 'Intermediate-term Treasuries', 0.0475, 0.0003, 0.0492, 0.0384, 0.0, 82, 'None', 0.0556,
         'Spliced Bloomberg U.S. Treasury 3–10 Year Index', 0.0072, -0.0014, 0.0118, None, 'Periods ending 2026-08-31', None,
         SEC + '1021882/000110465926121051/tm2624997d5_ncsr.htm', SEC + '1021882/000102188226000437/'),
    38: ('VNQ', 'Vanguard Real Estate ETF', 'US property (REITs)', 0.065, 0.0013, 0.1941, 0.0282, 0.0007, 82, 'None', 0.1752,
         'Real Estate Spliced Index', 0.0431, 0.0531, 0.0589, None, 'Periods ending 2026-01-31',
         'The report gives its qualified dividends for calendar year 2025. They are divided by the distributions of the fiscal year.',
         SEC + '734383/000110465926036013/tm265717d2_ncsr.htm', None),
}


class FundSheet(TestCase):
    """``Fund_List`` shows the stored figures and says what they are."""

    @staticmethod
    def written(folder: Path = fund_risk.FOLDER) -> dict[str, str | float]:
        """Return the cells the sheet is written with."""
        cells: dict[str, str | float] = {}

        def put(sheet: str, address: str, value: str | float, style: str | None = None) -> None:
            """Keep one cell. No cell is written twice."""
            assert sheet == fund_list.SHEET and address not in cells and style, address
            cells[address] = value
        fund_list.configure(put, folder)
        return cells

    def changed(self, name: str, old: str, new: str) -> dict[str, str | float]:
        """Return the sheet after one edit of a data file."""
        with TemporaryDirectory() as folder:
            copy = Path(folder) / 'data'
            shutil.copytree(fund_risk.FOLDER, copy)
            text = (copy / name).read_text(encoding='utf-8')
            self.assertEqual(text.count(old), 1, old)
            (copy / name).write_text(text.replace(old, new), encoding='utf-8')
            return self.written(copy)

    def test_rows_and_words(self) -> None:
        """Each fund has one row in the stated order, no cell holds a formula, and the free columns stay free."""
        cells = self.written()
        self.assertEqual([cells[f'A{row}'] for row in range(5, 40)], list(fund_risk.FUNDS))
        self.assertEqual([a for a, value in cells.items() if isinstance(value, str) and value.startswith('=')], [])
        self.assertEqual([a for a in cells if a[0] in 'IJKLNOQR' and a[1:].isdigit() and int(a[1:]) < 49], [])
        self.assertEqual([a for a in cells if a.lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ') in map(str, range(40, 49))], [])
        self.assertEqual({cells[f'A{row}'] for row in range(5, 40) if cells[f'P{row}'] == 'Y'}, {'SGOV', 'VBIL', 'VGSH', 'VGIT'})
        self.assertEqual({cells[f'P{row}'] for row in range(5, 40)}, {'Y', 'N'})
        losers = {str(cells[f'C{row}']) for row in range(5, 40) if cells[f'M{row}'] == 'Y'}
        self.assertEqual(losers, {'US stocks', 'Developed-market stocks', 'International stocks', 'Emerging-market stocks', 'Global stocks',
                                  'US property (REITs)'})
        self.assertEqual({cells[f'M{row}'] for row in range(5, 40) if cells[f'C{row}'] not in losers}, {'N'})
        returns = {cells[f'C{row}']: set() for row in range(5, 40)}
        for row in range(5, 40):
            returns[cells[f'C{row}']].add(cells[f'D{row}'])
        self.assertEqual({kind: values for kind, values in returns.items()}, {kind: {value} for kind, value in fund_list.RETURNS.items()})
        words = '\n'.join(str(value) for value in cells.values())
        for said in ('not recommendations', 'planning assumptions by type of fund', 'not forecasts or measured averages',
                     'leave out capital-gain distributions and returned capital', 'mean of its opening and closing price', 'below their long-run history', 'probably low',
                     'probably a little high for a fund of Treasuries alone', 'nearly the same market as VTI', 'its yield may be high for later years',
                     'DFAC takes 19 months from AVUS; BKLC takes 7 months from IVV; BKAG takes 7 months from AGG; VBIL takes 57 months from SGOV',
                     'both miss the fall of March 2020', 'no crisis as long as that of 2008', 'add little diversification',
                     'do not compare one row with another', 'Aswath Damodaran', '1928 to 2025'):
            self.assertIn(said, words)

    def test_these_rows_show_these_cells(self) -> None:
        """Every column shows its own figure under its own heading."""
        cells = self.written()
        for row, shown in SHOWN.items():
            with self.subTest(row=row):
                found = tuple(cells.get(f'{column}{row}') for column in (*'ABCDEFGHSTUVWXYZ', 'AA', 'AB', 'AC', 'AD'))
                if row == 38:
                    self.assertTrue(str(found[-1]).startswith(SEC + '734383/'))
                    found = (*found[:-1], None)
                self.assertEqual(found, shown)
        self.assertEqual(fund_list.RETURNS, {
            'US stocks': 0.075, 'Developed-market stocks': 0.075, 'International stocks': 0.075, 'Emerging-market stocks': 0.075,
            'Global stocks': 0.075, 'US bonds': 0.0475, 'Global bonds, hedged': 0.0475, 'International bonds, hedged': 0.0475, 'T-bills': 0.035,
            'Short-term Treasuries': 0.035, 'Intermediate-term Treasuries': 0.0475, 'US property (REITs)': 0.065})

    def test_figures_come_from_the_files(self) -> None:
        """The correlation block and the history equal their files, and one edited figure changes one cell."""
        cells = self.written()
        self.assertEqual((cells['D74'], cells['D75']), (0.1002, 0.0337))
        self.assertEqual((cells['AE5'], cells['AF4'], cells['AF5'], cells['AG5'], cells['BN4'], cells['BN39'], cells['AP5']), ('VTI', 'VTI', 1.0, 0.999978, 'SCHH', 1.0, 0.93242))
        edited = self.changed('facts.csv', ',17.15,13.08,14.25,', ',17.15,,14.25,')
        self.assertEqual({a: value for a, value in edited.items() if cells[a] != value}, {'X5': 'Not available'})
        edited = self.changed('risk.csv', 'VTI,17.29,', 'VTI,17.30,')
        self.assertEqual({a: value for a, value in edited.items() if cells[a] != value}, {'F5': 0.173})

    def test_yields(self) -> None:
        """The two yields add up, a T-bill fund's yield is capped and says so, and an unknown qualified share says so."""
        facts = fund_list.facts()
        found = {ticker: fund_list.yields(row) for ticker, row in facts.items()}
        for ticker, row in facts.items():
            with self.subTest(fund=ticker):
                paid = float(row['income_distributions']) * 365 / float(row['days'])
                mean = (float(row['price_start']) + float(row['price_end'])) / 2
                self.assertAlmostEqual(found[ticker].reported + found[ticker].qualified, paid / mean, delta=0.00005001)
        capped = {ticker for ticker, item in found.items() if item.ordinary < item.reported}
        self.assertEqual(capped, {'SGOV', 'VBIL', 'VGSH'})
        for ticker in capped:
            net = 1.035 * (1 - float(facts[ticker]['fund_fee']) / 100) - 1
            self.assertTrue(net - 0.0001 < found[ticker].ordinary <= net, ticker)
            self.assertIn('Limited to the expected return', found[ticker].note)
        self.assertEqual({ticker for ticker, item in found.items() if 'no qualified share' in item.note},
                         {'SPTM', 'SPYM', 'SPDW', 'SPEM', 'SPGM'})
        self.assertEqual({ticker: item.note.split('.')[0].split()[-1] for ticker, item in found.items() if 'calendar year' in item.note},
                         {'VXUS': '2024', 'VWO': '2024', 'VT': '2024', 'VNQ': '2025'})
        self.assertEqual({ticker for ticker, item in found.items() if 'avantisinvestors.com' in item.note}, {'AVUS'})
        self.assertEqual((found['VOO'].ordinary, found['VOO'].qualified), (0.0003, 0.0118))
        # The three funds added on January 1, 2027. A Treasury fund marked Y pays no qualified dividends.
        self.assertEqual({ticker: (found[ticker].ordinary, found[ticker].qualified, found[ticker].note) for ticker in ('VXF', 'BNDX', 'VGIT')},
                         {'VXF': (0.0034, 0.0085, ''), 'BNDX': (0.0432, 0.0, ''), 'VGIT': (0.0384, 0.0, '')})
        self.assertEqual({ticker for ticker in fund_list.TREASURY_INTEREST if found[ticker].qualified}, set())
        self.assertEqual(float(facts['BKLC']['qualified_share']), 92.7)  # Not 100: that is another fund of the same report.

    def test_a_missing_figure_is_refused(self) -> None:
        """A fund cannot be listed without a fee, a distribution or a source, and never shows zero in its place."""
        for name, old, new, words in (
            ('facts.csv', 'C000007808,0.03,', 'C000007808,,', 'VTI has no fund fee'),
            ('facts.csv', ',335.26,3.757,', ',335.26,,', 'VTI has no income distributions'),
            ('facts.csv', ',21726272000,', ',31726272000,', 'VTI has a qualified share outside'),
            ('facts.csv', 'VTI,Vanguard Total Stock Market ETF,US stocks', 'VTI,Vanguard Total Stock Market ETF,Stocks', "type 'Stocks'"),
            ('risk.csv', 'VTI,17.29,', 'XXX,17.29,', 'risk.csv does not hold each fund once'),
        ):
            with self.subTest(words=words), self.assertRaisesRegex(fund_risk.FundDataError, words):
                self.changed(name, old, new)


def page(body: bytes, promised: int | None = None, broken: bool = False) -> SimpleNamespace:
    """Return a made-up reply. ``promised`` is the length its header gives."""
    held = BytesIO(body)
    reply = SimpleNamespace(length=(promised or len(body)) - len(body))

    def read(size: int) -> bytes:
        """Give the next part, or break off as a cut chunked reply does."""
        part = held.read(size)
        if broken and not part:
            raise http.client.IncompleteRead(body)
        return part
    reply.read = read
    return reply


class FakeSec(collect_fund_data.Sec):
    """An SEC with made-up pages. An address without one is refused, as the SEC does with a busy reader."""

    def __init__(self, pages: dict[str, bytes]) -> None:
        """Keep the pages and a list of what was asked."""
        super().__init__('person@example.com')
        self.pages, self.asked = pages, []

    def text(self, url: str, stop: bytes | None = None) -> str:
        """Return a page, or refuse."""
        self.asked.append(url)
        if url not in self.pages:
            raise urllib.error.HTTPError(url, 403, 'Forbidden', http.client.HTTPMessage(), None)
        return self.pages[url].decode()


class Collector(TestCase):
    """The parts that read the SEC's pages, on made-up pages. No test opens a connection."""

    def test_only_the_sec_is_asked(self) -> None:
        """The contact address never goes to another site, also when the SEC sends the request on."""
        sec = collect_fund_data.Sec('person@example.com')
        with patch.object(sec._opener, 'open') as opened, self.assertRaisesRegex(ValueError, 'Not an SEC address'):
            sec.text('https://www.sec.gov.example.com/')
        opened.assert_not_called()
        guard, = (item for item in sec._opener.handlers if isinstance(item, urllib.request.HTTPRedirectHandler))
        first, head = urllib.request.Request('https://www.sec.gov/a', headers={'User-Agent': 'x'}), http.client.HTTPMessage()
        with self.assertRaisesRegex(OSError, 'another site'):
            guard.redirect_request(first, BytesIO(), 302, 'Found', head, 'https://example.com/b')
        self.assertEqual(guard.redirect_request(first, BytesIO(), 302, 'Found', head, 'https://www.sec.gov/b').full_url, 'https://www.sec.gov/b')

    def test_a_reply_that_is_cut_short_is_an_error(self) -> None:
        """A part of a file is never taken for the whole file."""
        sec = collect_fund_data.Sec('person@example.com')
        for name, reply, good in (('whole', page(b'abc'), True), ('short', page(b'abc', 1000), False), ('broken', page(b'abc', broken=True), False)):
            with self.subTest(name), patch.object(sec, 'open', return_value=nullcontext(reply)):
                if good:
                    self.assertEqual(sec.text('https://www.sec.gov/a'), 'abc')
                    continue
                with self.assertRaisesRegex(OSError, 'cut short'):
                    sec.save('https://www.sec.gov/a', BytesIO())

    def test_a_refusal_stops_the_run_and_the_next_run_carries_on(self) -> None:
        """What was read before a refusal is kept, and only the rest is asked for again."""
        entry = ('<entry><filing-date>2026-0{0}-02</filing-date><filing-href>https://www.sec.gov/a/{0}/x-index.htm</filing-href>'
                 '<filing-type>NPORT-P</filing-type></entry>')
        feed = f'{collect_fund_data.FEED}&type=NPORT-P&count=100&CIK=S1&start=0'
        filing = '<repPdDate>2026-0{}-28</repPdDate><monthlyTotReturn classId="C1" rtn1="1" rtn2="2" rtn3="3"/>'
        one, two = (f'https://www.sec.gov/a/{number}/primary_doc.xml' for number in (1, 2))
        pages = {feed: (entry.format(1) + entry.format(2)).encode(), one: filing.format(1).encode()}
        problems: list[str] = []
        with TemporaryDirectory() as folder, patch('builtins.print'):
            with self.assertRaises(urllib.error.HTTPError):
                collect_fund_data.collect_returns(FakeSec(pages), {'VTI': ('S1', 'C1')}, Path(folder), problems)
            again = FakeSec({**pages, two: filing.format(2).encode()})
            collect_fund_data.collect_returns(again, {'VTI': ('S1', 'C1')}, Path(folder), problems)
            with (Path(folder) / fund_risk.SOURCE).open(encoding='utf-8', newline='') as source:
                rows = list(csv.DictReader(source))
        self.assertEqual((again.asked, problems), ([feed, two], []))
        self.assertEqual([(row['period'], row['rtn3'], row['url']) for row in rows], [('2026-01-28', '3', one), ('2026-02-28', '3', two)])

    def test_a_report_without_pages_is_named(self) -> None:
        """A fund whose report cannot be read is a problem, not a silent gap."""
        feed = ('<entry><filing-date>2026-01-02</filing-date><filing-href>https://www.sec.gov/a/1/x-index.htm</filing-href>'
                '<filing-type>N-CSR</filing-type></entry>')
        sec = FakeSec({f'{collect_fund_data.FEED}&type=N-CSR&count=40&CIK=S1': feed.encode(),
                       'https://www.sec.gov/a/1/index.json': b'{"directory": {"item": []}}'})
        problems: list[str] = []
        with TemporaryDirectory() as folder, patch('builtins.print'):
            collect_fund_data.collect_reports(sec, {'VTI': ('S1', 'C1')}, Path(folder), problems)
        self.assertEqual(problems, ['VTI: no pages in https://www.sec.gov/a/1'])

    def test_ids_filings_and_returns(self) -> None:
        """A renamed fund keeps its ids, a feed gives its filings, and a filing gives the returns of the right class."""
        table = {'fields': ['cik', 'seriesId', 'classId', 'symbol'], 'data': [['1', 'S1', 'C1', 'VTI'], ['2', 'S2', 'C2', 'SPLG']]}
        self.assertEqual(collect_fund_data.match(table), {'VTI': ('S1', 'C1'), 'SPYM': ('S2', 'C2')})
        # A run for named funds asks for those alone, also for one that is not in the list yet.
        table['data'].append(['3', 'S3', 'C3', 'ZZNEW'])
        self.assertEqual(collect_fund_data.match(table, ('ZZNEW', 'SPYM')), {'ZZNEW': ('S3', 'C3'), 'SPYM': ('S2', 'C2')})
        self.assertEqual(collect_fund_data.match(table), {'VTI': ('S1', 'C1'), 'SPYM': ('S2', 'C2')})
        self.assertEqual(collect_fund_data.chosen(None), collect_fund_data.FUNDS)
        self.assertEqual(collect_fund_data.chosen(['ZZNEW', 'VTI']), ('ZZNEW', 'VTI'))
        for wrong in (['vti'], ['VTI', 'VTI'], ['VT I'], [''], ['TOOLONG']):
            with self.subTest(wrong=wrong), self.assertRaises(ValueError):
                collect_fund_data.chosen(wrong)
        entry = ('<entry><filing-date>2026-01-02</filing-date><filing-href>http://www.sec.gov/a/1/x-index.htm</filing-href>'
                 '<filing-type>{}</filing-type></entry>')
        feed = entry.format('NPORT-P') + entry.format('NPORT-P/A') + entry.format('N-CSR')
        self.assertEqual(collect_fund_data.listed(feed, 'NPORT-P'), [('2026-01-02', 'NPORT-P', 'https://www.sec.gov/a/1'),
                                                                   ('2026-01-02', 'NPORT-P/A', 'https://www.sec.gov/a/1')])
        page = ('<repPdDate>2026-01-31</repPdDate><monthlyTotReturn classId="C9" rtn1="9" rtn2="9" rtn3="9"/>'
                '<monthlyTotReturn classId="C1" rtn1="1.5" rtn2="-2" rtn3="N/A"/>')
        self.assertEqual(collect_fund_data.returns(page, 'C1'), ('2026-01-31', '1.5', '-2', 'N/A'))
        with self.assertRaisesRegex(ValueError, 'no returns for class C3'):
            collect_fund_data.returns(page, 'C3')

    def test_a_data_set_keeps_only_the_listed_funds(self) -> None:
        """Rows of other funds are dropped, and so are the pages the SEC generates."""
        held = BytesIO()
        with zipfile.ZipFile(held, 'w') as archive:
            archive.writestr('num.tsv', 'adsh\tseries\tvalue\nA1\tS1\t0.03\nA2\tS2\t0.5\n')
            archive.writestr('txt.tsv', 'adsh\tseries\tvalue\nA3\tS1\t2026-06-30\nA2\tS2\t2026-03-31\n')
            archive.writestr('sub.tsv', 'adsh\tfiled\nA1\t20260102\nA2\t20260103\nA3\t20260104\n')
        with zipfile.ZipFile(held) as archive:
            kept = collect_fund_data.select(archive, {'S1'})
        self.assertEqual((kept['num'], kept['sub'], kept['scn']),
                         ([{'adsh': 'A1', 'series': 'S1', 'value': '0.03'}], [{'adsh': 'A1', 'filed': '20260102'}, {'adsh': 'A3', 'filed': '20260104'}], []))
        self.assertEqual([row['value'] for row in kept['txt']], ['2026-06-30'])
        listing = '{"directory": {"item": [{"name": "report.htm"}, {"name": "R1.htm"}, {"name": "x-index.html"}, {"name": "a.xml"}]}}'
        self.assertEqual(collect_fund_data.pages(listing), ['report.htm'])
