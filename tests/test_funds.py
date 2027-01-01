"""The Python resolver of funds and mixes: every refusal, each boundary and the arithmetic. ``test_fund_parity`` holds VBA to it."""

from __future__ import annotations

import math
import unittest

import fund_cases
import fund_layout as layout
from fund_cases import CASES, LIST, Case
from risk_engine import funds


def solve(case: Case) -> funds.Assets:
    """The assets of a case."""
    return funds.resolve(fund_cases.raw(case.edits), case.working, case.retirement)


def named(name: str) -> funds.Assets:
    """The assets of the case with this name."""
    return solve(next(case for case in CASES if case.name == name))


class FundTests(unittest.TestCase):
    """A plan is resolved from raw cells or refused with one sentence."""

    def test_each_case_is_accepted_or_refused_in_the_written_words(self) -> None:
        """Every case gives its refusal, or assets of one shape whose accounts add to 100%."""
        self.assertEqual(len({case.name for case in CASES}), len(CASES))
        for case in CASES:
            with self.subTest(case.name):
                try:
                    found = solve(case)
                except funds.FundError as error:
                    self.assertEqual(str(error), case.refusal)
                    self.assertTrue(str(error).isascii())
                    continue
                self.assertEqual(case.refusal, '')
                size = len(found.names)
                for row in (found.means, found.volatilities, found.ordinary, found.qualified, found.early_loss, found.state_exempt,
                            *found.correlation, *found.working, *found.retirement):
                    self.assertEqual(len(row), size)
                self.assertEqual((len(found.correlation), len(found.working), len(found.retirement)), (size, 4, 4))
                for account in (*found.working, *found.retirement):
                    self.assertAlmostEqual(math.fsum(account), 1, places=8)

    def test_a_blank_mix_and_a_name_are_refused(self) -> None:
        """Only the reader turns a name into a number."""
        for value in (None, '', True, 'My mix 1'):
            with self.subTest(value=value), self.assertRaises(funds.FundError):
                funds.mix_number(value)

    def test_the_fee_comes_off_once_and_no_fee_leaves_the_return_as_entered(self) -> None:
        """The return used is after the fund fee; with none it is the entered number to the last digit."""
        row = fund_cases.listed_row('VTI')
        fee = fund_cases.BASE[LIST, f'E{row}']
        self.assertIsInstance(fee, float)
        self.assertEqual(named('base').means[0], (1 + .075) * (1 - fee) - 1)
        self.assertEqual(funds.net_return(.0475, 0), .0475)
        self.assertNotEqual((1 + .0475) * (1 - 0) - 1, .0475)
        self.assertEqual(named('your return').means[0], (1 + .05) * (1 - fee) - 1)

    def test_the_state_tax_answer_is_yours_or_else_the_listed_one(self) -> None:
        """SGOV is listed Y and the rest N. An own fund has one answer, in the column of the listed ones."""
        listed = (False, False, False, False, True)
        for name, marks in (('base', listed), ('your state-tax answer is N', (False,) * 5), ('your state-tax answer is Y', (False, False, False, True, True)),
                            ('your state-tax answer is cleared', listed), ('own fund', (*listed, False)), ('own fund of Treasuries', (*listed, True)),
                            ('own fund answered in the column of listed funds', (*listed, False))):
            with self.subTest(name):
                self.assertEqual(named(name).state_exempt, marks)

    def test_a_fund_keeps_its_row_when_a_row_before_it_is_empty(self) -> None:
        """An empty row is an asset without return, risk or early loss that moves with nothing."""
        found = named('gap before the last fund')
        self.assertEqual(found.names, ('VTI', 'Empty', 'VWO', 'BND', 'SGOV'))
        self.assertEqual((found.means[1], found.volatilities[1], found.ordinary[1], found.qualified[1], found.early_loss[1], found.state_exempt[1]),
                         (0, 0, 0, 0, False, False))
        self.assertEqual(found.correlation[1], (0, 1, 0, 0, 0))
        self.assertEqual(found.early_loss, (True, False, True, False, False))

    def test_an_own_fund_takes_the_correlations_of_the_fund_it_follows(self) -> None:
        """Its figure is the listed one times how closely it follows; with its model it is that closeness."""
        base, found = named('base'), named('own fund')
        self.assertEqual(found.correlation[5][0], .95)
        self.assertEqual(found.correlation[5][5], 1)
        for place in range(1, 5):
            self.assertEqual(found.correlation[5][place], base.correlation[0][place] * .95)
            self.assertEqual(found.correlation[place][5], found.correlation[5][place])

    def test_starter_mixes_hold_the_same_shares_in_every_account(self) -> None:
        """Each adds to 100% and splits stocks and bonds as its name says."""
        for number in range(4, 9):
            found = funds.resolve(fund_cases.raw({}), number, number)
            stocks = 100 - 20 * (number - 4)
            self.assertEqual(layout.MIX_NAMES[number - 1], f'Starter {stocks}/{100 - stocks}')
            self.assertAlmostEqual(sum(found.working[0][:3]) * 100, stocks)
            self.assertEqual(found.working, (found.working[0],) * 4)

    def test_a_share_is_written_the_same_way_everywhere(self) -> None:
        """Up to six decimals, no trailing zeros, no exponent."""
        for value, text in ((.95, '95%'), (1.1012345, '110.12345%'), (-.05, '-5%'), (0.0, '0%'), (1e-12, '0%'), (-1e-12, '0%'),
                            (.1 + .2, '30%'), (.12345678, '12.345678%'), (9999.99, '999999%'), (10000.0, 'over 1000000%')):
            self.assertEqual(funds.percent_text(value), text)


if __name__ == '__main__':
    unittest.main()
