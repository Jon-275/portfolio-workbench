"""The year-by-year price of a whole plan, against years worked by hand, and what it refuses. Standard library only."""
from __future__ import annotations

from dataclasses import replace
from fractions import Fraction as F
from unittest import TestCase

import annual
import law

LAW = law.load()
NONE = (F(0), F(0))
# Single, 70, retired, with 10,000 in a brokerage account that earns 10% and pays no income. Prices do not rise.
RETIRED = annual.Plan(
    age=70, retirement_age=65, end_age=74, returns=(F(0), F('0.1')), interest=NONE, dividends=NONE, inflation=F(0),
    medical_inflation=F(0), wage_growth=F(0), salary=F(0), working_spending=F(0), retired_spending=F(4_000), budgets=NONE,
    budget_shares=NONE, brokerage=F(10_000), basis=F(10_000), traditional=F(0), roth=F(0), roth_access=F(0),
    hsa=F(0), deferral=F(0), match=F(0), hsa_saving=F(0), roth_saving=F(0), benefit=F(0), claim_age=67, other_income=F(0), care=(999, F(0), 0), care_share=F(0), past_income=NONE)
# Single, 35, with the Example plan's pay and saving.
WORKING = replace(
    RETIRED, age=35, retirement_age=60, end_age=36, inflation=F('0.025'), wage_growth=F('0.035'), salary=F(95_000),
    working_spending=F(58_000), interest=(F('0.013'), F(0)), dividends=(F('0.01375'), F(0)), brokerage=F(15_000),
    basis=F(15_000), traditional=F(20_000), roth=F(8_000), roth_access=F(5_000), deferral=F(5_000), match=F(2_000), roth_saving=F(4_000))
COUPLE = replace(RETIRED, age=65, end_age=66, spouse_age=65, oregon=True, brokerage=F(0), basis=F(0), traditional=F(760),
                 other_income=F(199_250), retired_spending=F(160_063))


def never(_: F) -> bool:
    """Say that no draw is past a cutoff."""
    return False


class Years(TestCase):
    """Years worked by hand."""

    def test_a_sale_takes_its_share_of_the_basis_and_what_is_unpaid_stays_unpaid(self) -> None:
        """6,000 grows to 6,600. The second 4,000 has a gain of 4,000 x 600 / 6,600, and 2,600 grows to 2,860, 1,140 short of 4,000."""
        years = annual.project(LAW, RETIRED)
        self.assertEqual([year.brokerage for year in years], [6_600, 2_860, 0, 0])
        self.assertEqual([year.tax for year in years], [0, 0, 0, 0])
        self.assertAlmostEqual(float(years[1].agi), 4_000 * 600 / 6_600, 9)
        self.assertEqual([year.unpaid for year in years], [0, 0, 1_140, 5_140])
        self.assertEqual(annual.first_gap(years), 73)
        self.assertIsNone(annual.first_gap(years[:2]))

    def test_a_working_year(self) -> None:
        """Pay 98,325, saved 5,125. AGI 93,200 + 195 + 206.25.

        Ordinary taxable 93,395 - 16,600 = 76,795: 1,280 + 12% x 39,225 + 22% x 24,770 = 11,436.40. Dividends 15% x 206.25 = 30.9375.
        Payroll 7.65% x 98,325 = 7,521.8625. Cash left 93,200 - 18,989.20 - 59,450 = 14,760.80: 4,100 to the Roth, the rest invested.
        """
        year = annual.project(LAW, WORKING)[0]
        self.assertEqual((year.wages, year.deferral, year.match, year.agi, year.tax), (98_325, 5_125, 2_050, F('93601.25'), F('18989.20')))
        self.assertEqual((year.draw, year.roth_saved, year.deposit), (0, 4_100, F('10660.80')))
        self.assertEqual((year.traditional, year.roth, year.basis), (27_175, 12_100, F('15000') + F('10660.80') + F('401.25')))

    def test_the_gain_rates_only_cap_the_tax(self) -> None:
        """Ordinary taxable 51,900, in the 12% bracket and above the 0% limit of 51,050, with 100 of dividends: 12% is less than 15%."""
        plan = replace(RETIRED, age=50, end_age=51, retirement_age=50, other_income=F(68_500), dividends=(F(0), F('0.01')))
        self.assertEqual(annual.project(LAW, plan)[0].tax, 1_280 + F('0.12') * (52_000 - 12_800))

    def test_the_smallest_legal_draw(self) -> None:
        """Draws are whole dollars, an account's own end, or a cent beside a cutoff that takes 520 away."""
        ends = [F(0), F('1000.5')]
        self.assertEqual(annual.smallest(ends, lambda draw: draw - F('52.71'), never), 53)
        self.assertEqual(annual.smallest(ends, lambda draw: draw, never), 0)
        self.assertEqual(annual.smallest(ends, lambda draw: draw - F('1000.2'), never), F('1000.5'))
        self.assertEqual(annual.smallest(ends, lambda draw: draw - 2_000, never), F('1000.5'))
        limit = F('80.555')
        self.assertEqual(annual.smallest(ends, lambda draw: draw - F('80.4') - 520 * (draw > limit), lambda draw: draw > limit), F('80.55'))
        self.assertEqual(annual.smallest(ends, lambda draw: draw - F('80.6') - 520 * (draw > limit), lambda draw: draw > limit), 601)

    def test_the_oregon_couple_pays_without_a_draw(self) -> None:
        """The worked case H3 with the senior deduction: income 199,250, tax 38,354.45, spending 160,063."""
        year = annual.project(LAW, COUPLE)[0]
        self.assertEqual((year.draw, year.tax, year.deposit), (0, F('38354.45'), 199_250 - F('38354.45') - 160_063))


class Refusals(TestCase):
    """A plan outside the rules held here fails. It is never estimated."""

    def test_each_rule_not_held_is_refused(self) -> None:
        for words, plan in (
                ('capital loss', replace(RETIRED, basis=F(12_000))),
                ('Social Security limit', replace(WORKING, salary=F(200_000))),
                ('a couple with pay', replace(COUPLE, oregon=False, retirement_age=70, salary=F(50_000))),
                ('a couple with pay or a Roth target', replace(COUPLE, roth_saving=F(1_000))),
                ('limits on Roth saving', replace(WORKING, roth_saving=F(9_000))),
                ('limits on Roth saving', replace(WORKING, other_income=F(80_000))),
                ('minimum tax', replace(RETIRED, retired_spending=F(3_000_000), brokerage=F(9_000_000), basis=F(1))),
                ('Oregon tax', replace(COUPLE, spouse_age=None)), ('Oregon tax', replace(COUPLE, inflation=F('0.02'))),
                ('Oregon tax', replace(COUPLE, spouse_age=60))):
            with self.subTest(words), self.assertRaisesRegex(ValueError, words):
                annual.project(LAW, plan)
