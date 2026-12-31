"""Hold the listed funds' return data to its checks, and the derived tables to a rebuild from the filings."""

from __future__ import annotations

from collections.abc import Callable
import csv
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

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
        """82 months, 74 for the two T-bill funds, and four funds with borrowed months."""
        built = fund_risk.tables(self.rows)
        risk = {row['fund']: row for row in csv.DictReader(StringIO(built['risk.csv']))}
        self.assertEqual((len(fund_risk.months()), len(risk)), (82, 32))
        self.assertEqual({fund: row['months'] for fund, row in risk.items() if row['months'] != '82'}, {'SGOV': '74', 'VBIL': '74'})
        self.assertEqual({fund: (row['months_borrowed'], row['borrowed_from']) for fund, row in risk.items() if row['months_borrowed'] != '0'},
                         {'DFAC': ('19', 'AVUS'), 'BKLC': ('7', 'IVV'), 'BKAG': ('7', 'AGG'), 'VBIL': ('57', 'SGOV')})

    def test_the_correlations_can_be_used_together(self) -> None:
        """The table is symmetric with ones on its diagonal, and one false value makes it unusable."""
        table = [[float(value) for value in row[1:]] for row in csv.reader(StringIO(fund_risk.tables(self.rows)['correlations.csv']))
                 if row[0] != 'fund']
        self.assertEqual(table, [list(column) for column in zip(*table, strict=True)])
        self.assertEqual({table[i][i] for i in range(32)}, {1.0})
        self.assertGreater(fund_risk.smallest_pivot(table), 0)
        first, second = fund_risk.FUNDS.index('VTI'), fund_risk.FUNDS.index('VOO')
        table[first][second] = table[second][first] = 0.98
        self.assertLessEqual(fund_risk.smallest_pivot(table), 0)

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
        for ticker, month, factor in (('SGOV', '2023-06', 10), ('BNDW', '2023-11', 10), ('VGSH', '2023-03', 10), ('VXUS', '2020-03', -1)):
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
