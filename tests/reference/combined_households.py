"""The first year of the six combined households, priced from the law fixtures. Standard library only.

The facts are fictional and chosen here. Prices do not change, so a year after 2027 uses the 2027
amounts. State income tax is priced for Oregon only (on 2026 amounts): no fixture holds the
California, Kansas or Missouri tax, nor the size of the Marketplace credit below its income limit.
"""
from __future__ import annotations

from collections.abc import Iterator
from fractions import Fraction as F

import cash
import contributions as limits
import medicare
import rmd
import social_security as ss
from law import Law

Case = tuple[str, F | int | str]


def credit_allowed(law: Law, income: F) -> bool:
    """Say whether two people may have a premium tax credit: income at most 400% of the poverty line."""
    return income <= F(law.value('aca.poverty_line.two_people')) * F(law.value('aca.credit_income_limit')) / 100


def cx1(law: Law) -> Iterator[Case]:
    """CX1. Oregon, joint, 73 and 66, 2027: a required withdrawal, a loss sale and a conversion across 150,000.

    Pension 110,000; traditional opening balance 530,000 owned by the person of 73; shares sold at a loss of 8,000; conversion 30,000.
    530,000 / 26.5 = 20,000; AGI 110,000 + 20,000 - 3,000 + 30,000 = 157,000
    senior 2 x (6,000 - 6% x 7,000) = 11,160; taxable 157,000 - 36,600 - 11,160 = 109,240
    federal 2,560 + 9,414 + 22% x 5,190 = 13,115.80
    Oregon taxable 157,000 - 7,800 - 8,750 = 140,450; 1,357 + 8.75% x 117,650 - 520 = 11,131.375
    """
    due = rmd.required(law, 73, rmd.start(law, 1954).age, F(530_000))
    lost = F(8_000)
    agi = 110_000 + due - min(lost, F(law.value('fed.capital_loss_limit'))) + 30_000
    federal = cash.federal_tax(law, 'mfj', agi, 2, 2027)
    yield 'cx1.rmd', due
    yield 'cx1.agi', agi
    yield 'cx1.senior', cash.senior_deduction(law, 'mfj', agi, 2, 2027)
    yield 'cx1.senior_without_conversion', cash.senior_deduction(law, 'mfj', agi - 30_000, 2, 2027)
    yield 'cx1.federal', federal
    yield 'cx1.oregon', cash.oregon_joint_tax(law, agi, federal, 'dor')
    yield 'cx1.loss_carried', cash.loss_carry(law, 'mfj', agi + 3_000, lost, 2, 2027)


def cx2(law: Law) -> Iterator[Case]:
    """CX2. California, joint, 74 and 63, 2027: a required withdrawal, a sale and a conversion across the 400% limit.

    Pension 50,000; traditional opening balance 510,000 owned by the person of 74; long-term gain 10,000; conversion 10,000;
    joint income of 2025 230,000. Only the person of 74 has Medicare; the person of 63 has Marketplace cover.
    510,000 / 25.5 = 20,000; AGI 90,000, over 4 x 21,640 = 86,560, so no credit; 80,000 without the conversion is under it
    senior 6,000; ordinary taxable 80,000 - 34,900 - 6,000 = 39,100; tax 2,560 + 12% x 13,500 = 4,180; the gain is in the 0% band
    surcharge: joint floor 1 is 224,000, so tier 1 for one person, 1,189.20
    """
    due = rmd.required(law, 74, rmd.start(law, 1953).age, F(510_000))
    ordinary, gain = 50_000 + due + 10_000, F(10_000)
    covered = medicare.covered(law, [74, 63], True)
    income, status = medicare.tested(law, {2025: (F(230_000), 'mfj')}, 2027)
    yield 'cx2.agi', ordinary + gain
    yield 'cx2.credit', 'allowed' if credit_allowed(law, ordinary + gain) else 'none'
    yield 'cx2.credit_without_conversion', 'allowed' if credit_allowed(law, ordinary + gain - 10_000) else 'none'
    yield 'cx2.credit_at_86560', 'allowed' if credit_allowed(law, F(86_560)) else 'none'
    yield 'cx2.credit_at_86560.01', 'allowed' if credit_allowed(law, F('86560.01')) else 'none'
    yield 'cx2.senior', cash.senior_deduction(law, 'mfj', ordinary + gain, 1, 2027)
    yield 'cx2.federal', cash.federal_tax(law, 'mfj', ordinary, 1, 2027, gain)
    yield 'cx2.surcharge', medicare.surcharge(law, status, income, covered)


def cx3(law: Law) -> Iterator[Case]:
    """CX3. Missouri, Single, 74, 2028: a required withdrawal across 75,000.

    Pension 65,000; traditional opening balance 510,000; 510,000 / 25.5 = 20,000; AGI 85,000
    senior 6,000 - 6% x 10,000 = 5,400; taxable 85,000 - 18,700 - 5,400 = 60,900; 1,280 + 4,707 + 22% x 8,875 = 7,939.50
    """
    agi = 65_000 + rmd.required(law, 74, rmd.start(law, 1954).age, F(510_000))
    yield 'cx3.agi', agi
    yield 'cx3.senior', cash.senior_deduction(law, 'single', agi, 1, 2028)
    yield 'cx3.federal', cash.federal_tax(law, 'single', agi, 1, 2028)


def cx4(law: Law) -> Iterator[Case]:
    """CX4. Kansas, joint, 70 and 68 in 2028, pension 120,000: the last year of the senior deduction and the next.

    2028: taxable 120,000 - 36,600 - 12,000 = 71,400; 2,560 + 12% x 45,800 = 8,056
    2029: taxable 83,400; 2,560 + 12% x 57,800 = 9,496
    """
    for year in (2028, 2029):
        yield f'cx4.senior.{year}', cash.senior_deduction(law, 'mfj', F(120_000), 2, year)
        yield f'cx4.federal.{year}', cash.federal_tax(law, 'mfj', F(120_000), 2, year)


def cx6(law: Law) -> Iterator[Case]:
    """CX6. Missouri, joint, 62 and 66, 2027: withholding, received split, senior deduction and employer limits.

    Both were born in July. The person of 62 earns 90,000 (as in 2026), saves 30,000 and claimed 40,000 at 62. A match of 70,000 is asked for.
    The person of 66 claimed 20,000 and earns nothing.
    withheld (90,000 - 25,560) / 2 = 32,220; received 7,780 and 20,000; other income 60,000
    provisional 60,000 + 13,890 = 73,890; 85% x 29,890 + 6,000 = 31,406.50, over 85% x 27,780 = 23,613, so taxable 23,613
    split 23,613 x 7,780 / 27,780 = 6,613 and 17,000; AGI 83,613; senior 6,000
    taxable 83,613 - 34,900 - 6,000 = 42,713; 2,560 + 12% x 17,113 = 4,613.56; payroll 7.65% x 90,000 = 6,885
    match room 75,000 - 25,500 = 49,500; Missouri wages of the person of 62: 90,000 - 30,000 = 60,000
    CX5 is the Oregon twin, m1.oregon.twin_732 and twin_731 in worked_cases.
    """
    year, wages = limits.limits(law), F(90_000)
    saved, excess = limits.deferral(law, year, 62, wages, F(30_000), wages)
    held = ss.withheld(law, ss.exempt(law), gross=F(40_000), wages=wages, birth_year=1965, age=62, claimed=62, birth_month=7)
    received = 40_000 - held, 20_000 - ss.withheld(law, ss.exempt(law), gross=F(20_000), wages=F(0), birth_year=1961, age=66, claimed=62,
                                                    birth_month=7)
    taxable = cash.taxable_benefits(law, 'mfj', sum(received, F(0)), wages - saved)
    agi = wages - saved + taxable
    split = ss.split_taxable(taxable, *received)
    made = limits.match(year, wages, saved, F(70_000))
    yield 'cx6.saved', f'{saved} / {excess}'
    yield 'cx6.received', f'{received[0]} {received[1]}'
    yield 'cx6.taxable_split', f'{split[0]} {split[1]}'
    yield 'cx6.agi', agi
    yield 'cx6.senior', cash.senior_deduction(law, 'mfj', agi, cash.aged_people(law, [62, 66]), 2027)
    yield 'cx6.federal', cash.federal_tax(law, 'mfj', agi, 1, 2027)
    yield 'cx6.payroll', wages * F(law.value('payroll.social_security_rate.employee') + law.value('payroll.medicare_rate.employee'))
    yield 'cx6.match', f'{made[0]} {made[1]}'
    yield 'cx6.missouri_wages', limits.missouri_wages(wages, saved, F(0))


def cases(law: Law) -> Iterator[Case]:
    """Price the households. CX5 is priced with the senior-deduction cases."""
    for household in (cx1, cx2, cx3, cx4, cx6):
        yield from household(law)
