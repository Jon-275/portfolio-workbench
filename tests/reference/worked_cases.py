"""The worked cases of the v1.8.0 policy rules, priced from the law fixtures. Standard library only.

`cases(law)` prices each case; worked_cases.json holds the figure worked by hand, typed there and
checked by a second, separate calculation. A figure with decimals is compared at the decimals it shows (a half up); a whole number,
a fraction or a word must be equal. A name starts with the unit that brings the rule: h7a, h7b, c1, h5a,
h5b, h41 to h45, h11 to h15, m1. 'law' marks a control total of a published table. People and
amounts are fictional.
"""
from __future__ import annotations

import json
from collections.abc import Callable, Iterator, Sequence
from decimal import Decimal
from fractions import Fraction as F
from pathlib import Path

import cash
import contributions as limits
import hsa
import medicare
import rmd
import social_security as ss
from combined_households import cases as combined_cases
from law import Law

Case = tuple[str, F | int | str]
GROWTH = F('1.0587215625')  # the yearly return of the RMD cases, 5.872156%


def refused(call: Callable[[], object]) -> str:
    """Say whether a call refuses its input."""
    try:
        call()
    except ValueError:
        return 'refused'
    return 'accepted'


def plain(value: F) -> str:
    """Write an exact value that ends as a plain decimal."""
    return format((Decimal(value.numerator) / Decimal(value.denominator)).normalize(), 'f')


def words(values: Sequence[F], between: str = ' ') -> str:
    """Join exact values."""
    return between.join(map(plain, values))


def withdrawals(law: Law, birth: int, entered: F | None = None) -> list[F]:
    """Return the first three required withdrawals, 2027 to 2029, on 1,000,000 with nothing else drawn."""
    balance, paid = F(1_000_000), []
    begins = rmd.start(law, birth, entered).age
    for year in (2027, 2028, 2029):
        due = rmd.required(law, year - birth, begins, balance)
        paid.append(due)
        balance = (balance - due) * GROWTH
    return paid


def rmd_cases(law: Law) -> Iterator[Case]:
    """h7-a and h7-b: start ages, first withdrawals and forced cash once."""
    for year, due in zip((2027, 2028, 2029), withdrawals(law, 1954), strict=True):
        yield f'h7a.born_1954.{year}', due
    for year, due in zip((2027, 2028, 2029), withdrawals(law, 1954, F(75)), strict=True):
        yield f'h7a.born_1954_entered_75.{year}', due
    for birth in (1948, 1950, 1951, 1958, 1959, 1960):
        found = rmd.start(law, birth)
        yield f'h7a.start.born_{birth}', f'{found.age} {found.basis}, first due {birth + found.age}'
    yield 'h7a.start.entered_equals_law', rmd.start(law, 1954, F(73)).basis
    yield 'h7a.start.entered_75', rmd.start(law, 1954, F(75)).basis
    yield 'h7a.start.born_1960_entered_73', rmd.start(law, 1960, F(73)).basis
    yield 'h7a.start.entered_75_as_float', rmd.start(law, 1954, 75.0).age
    yield 'h7a.entered.72.5_as_float', refused(lambda: rmd.start(law, 1954, 72.5))
    for text in ('71', '72.5', '121'):
        yield f'h7a.entered.{text}', refused(lambda value=text: rmd.start(law, 1954, F(value)))
    yield 'h7a.entered.120', refused(lambda: rmd.start(law, 1954, F(120)))
    # Joint, primary 72 and spouse 70 in 2026. The account owner's birth year and age count.
    for owner, birth in (('spouse', 1956), ('primary', 1954)):
        begins = rmd.start(law, birth).age
        yield f'h7a.joint_{owner}_owner.first_year', birth + begins
        yield f'h7a.joint_{owner}_owner.first_withdrawal', rmd.required(law, begins, begins, F(1_000_000))
    yield 'law.divisors_72_to_80', sum(rmd.divisor(law, age) for age in range(72, 81))
    yield 'law.divisors_81_to_120', sum(rmd.divisor(law, age) for age in range(81, 121))
    yield 'h7a.divisor_121', rmd.divisor(law, 121)
    due = rmd.required(law, 73, 73, F(1_000_000))
    drawn = rmd.draw(F(1_000_000), rmd.forced(F(1_000_000), F(0), due), F(0))
    tax = cash.ordinary_tax(law, 'single', 60_000 + drawn - cash.deduction(law, 'single', 1))
    yield 'h7b.surplus_before_m1', 60_000 + drawn - 42_000 - tax
    yield 'h7b.larger_of_two', rmd.forced(F(1_000_000), F(30_000), due)
    yield 'h7b.balance_is_the_most', rmd.forced(F(20_000), F(30_000), due)
    yield 'h7b.request_above_forced', rmd.draw(F(1_000_000), due, F(50_000))
    yield 'h7b.request_above_balance', rmd.draw(F(20_000), F(0), F(50_000))
    yield 'h7b.conversion_room', rmd.conversion_room(F(1_000_000), drawn)


def hsa_cases(law: Law) -> Iterator[Case]:
    """c1: qualified care and what the account pays."""
    def priced(budget: F, care: F, account: int, surcharge: F = F(0), owner: int | None = 60, reserve: int = 0) -> str:
        """Return 'qualified / paid / cash gap' for total healthcare 50,000 plus surcharge and reserve."""
        total = 50_000 + surcharge + reserve
        cost = hsa.qualified(law, total, budget, care, surcharge, owner)
        used = hsa.paid(F(account), cost)
        return words((cost, used, total - used), ' / ')
    for share in (0, 50, 100):
        yield f'c1.care_share_{share}', priced(F(0), F(50_000) * share / 100, 50_000)
    yield 'c1.small_account', priced(F(0), F(50_000), 10_000)
    half = hsa.budget_portion(law, [60], (F(20_000), F(1, 2)), (F(0), F(0)))
    yield 'c1.budget_and_care', half + F(30_000) / 2
    yield 'c1.budget_at_medical_index_1.1', hsa.budget_portion(law, [60], (F(20_000), F(1, 2)), (F(0), F(0)), index=F('1.1'))
    yield 'c1.at_most_all_healthcare', hsa.qualified(law, F(10_000), F(8_000), F(5_000), F(0), 60)
    pair = (F(16_000), F(1, 4)), (F(24_000), F(3, 4))
    couple = hsa.budget_portion(law, [64, 66], *pair)
    yield 'c1.couple_64_66', hsa.qualified(law, F(25_000), couple, F(5_000) * F(2, 5), F(0), 64)
    for owner in (64, 65):
        yield f'c1.surcharge_owner_{owner}', hsa.qualified(law, F(60_000), F(0), F(0), F('1189.20'), owner)
    yield 'c1.survivor_64', hsa.budget_portion(law, [64], (F(20_000), F(1, 2)), (F(24_000), F(3, 4)), F(3, 5))
    # After a spouse-owner dies the account is the survivor's, so the survivor's age decides on the surcharge.
    yield 'c1.transferred_to_survivor_66', hsa.qualified(law, F(60_000), F(0), F(0), F('1189.20'), 66)
    yield 'c1.reserve_is_not_qualified', priced(F(0), F(25_000), 50_000, reserve=10_000)


def medicare_cases(law: Law) -> Iterator[Case]:
    """h5-a and h5-b: tiers, forecast floors, covered people and the return tested."""
    for text in ('112000', '112000.01', '140500', '141000', '499999.99', '500000'):
        yield f'h5a.single_2027.{text}', medicare.surcharge(law, 'single', F(text), 1)
    for table in (2026, 2027):
        amounts = medicare.yearly_amounts(law, table=table)[1:]
        yield f'h5a.yearly_{table}', words(amounts)
        for status in ('single', 'mfj'):
            yield f'h5a.floors_{table}.{status}', words(medicare.floors(law, status, table=table))
            yield f'law.floors_{table}.{status}', sum(map(F, law.values(f'medicare.surcharge.{table}.floors.{status}')))
    yield 'law.statutory_floors', sum(map(F, law.values('medicare.surcharge.statutory_floors')))
    later = F('1.025')
    yield 'h5a.floors_2028.single', words(medicare.floors(law, 'single', later))
    yield 'h5a.floors_2028.mfj', words(medicare.floors(law, 'mfj', later))
    for text in ('115000', '115000.01', '512999.99', '513000'):
        yield f'h5a.single_2028.{text}', medicare.surcharge(law, 'single', F(text), 1, later)
    yield 'h5a.floors_at_half_the_prices', words(medicare.floors(law, 'single', F(1, 2)))
    # 112,000 x f = 112,500 exactly: a tie, which goes up.
    yield 'h5a.tie_goes_up', medicare.floors(law, 'single', F(112_500, 112_000))[0]
    # 112,499.996 is 112,500.00 to the cent first, and then a tie.
    yield 'h5a.cents_before_thousands', medicare.floors(law, 'single', F('112499.996') / 112_000)[0]
    for joint in (220_000, 230_000):
        yield f'h5b.joint_two_covered.{joint}', medicare.surcharge(law, 'mfj', F(joint), 2)
    # Spouse dies at the end of 2027; income 140,500 every year from 2025.
    returns: dict[int, tuple[F | None, str]] = {year: (F(140_500), 'mfj' if year < 2028 else 'single') for year in range(2025, 2031)}
    for year in (2027, 2028, 2029, 2030):
        income, status = medicare.tested(law, returns, year)
        yield f'h5b.survivor.{year}', medicare.surcharge(law, status, income, medicare.covered(law, [66], True))
    # Single, 66 in 2027: each premium year tests the income of two years before, never its own.
    earned: dict[int, tuple[F | None, str]] = {2025: (F(140_500), 'single'), 2026: (F(90_000), 'single'), 2027: (F(300_000), 'single')}
    for year in (2027, 2028, 2029):
        yield f'h5b.changing_income.{year}', medicare.surcharge(law, 'single', medicare.tested(law, earned, year)[0], 1)
    yield 'h5b.missing', refused(lambda: medicare.tested(law, {2025: (None, 'single')}, 2027))
    yield 'h5b.confirmed_zero', medicare.surcharge(law, 'single', medicare.tested(law, {2025: (F(0), 'single')}, 2027)[0], 1)
    yield 'h5b.covered', ' '.join(str(medicare.covered(law, ages, retired)) for ages, retired in (
        ([64], True), ([65], True), ([66, 64], True), ([66, 65], True), ([66, 65], False)))


def contribution_cases(law: Law) -> Iterator[Case]:
    """h4-1 to h4-5: yearly limits by owner."""
    now, low = limits.limits(law), F(0)

    def saved(age: int, wages: int, request: int, prior: F = low, table: int = 2027) -> str:
        """Return 'saved / excess' of one owner."""
        return words(limits.deferral(law, limits.limits(law, table=table), age, F(wages), F(request), prior), ' / ')
    for text in ('1.02', '1.0196', '1.025', '1.1'):
        yield f'h41.limits_at_{text}', words(limits.limits(law, F(text)))
    yield 'h41.limits_do_not_fall', words(limits.limits(law, F('0.9'), limits.limits(law, F('1.02')))[:1])
    yield 'h41.no_limit_falls', words(limits.limits(law, F('0.9'), limits.limits(law, F('1.1'))))
    yield 'h41.limits_2026', words(limits.limits(law, table=2026))
    yield 'h41.age_36', saved(36, 98_325, 30_750)
    # The excess of 5,250 stays in pay and is taxed: 72,825 of pay after saving 25,500. Saving all 30,750 would give 5,861.
    yield 'h41.age_36.federal', cash.federal_tax(
        law, 'single', F(98_325) - limits.deferral(law, now, 36, F(98_325), F(30_750), low)[0], 0, 2027)
    yield 'h41.at_the_limit', saved(36, 98_325, 25_500)
    yield 'h41.one_over', saved(36, 98_325, 25_501)
    yield 'h41.wages_below_request', saved(36, 20_000, 25_000)
    halves = limits.owner_split(F(300_000), F(1, 2), True), limits.owner_split(F(60_000), F(1, 2), True)
    yield 'h41.joint_each', ', '.join(saved(40, int(wages), int(request)) for wages, request in zip(*halves, strict=True))
    for age in (49, 50, 59, 60, 63, 64):
        yield f'h42.age_{age}', saved(age, 200_000, 50_000)
    yield 'h42.joint_52_45', f'{saved(52, 150_000, 30_000)}, {saved(45, 150_000, 30_000)}'
    yield 'h42.age_61_in_2026', saved(61, 200_000, 50_000, table=2026)
    yield 'h42.age_55_in_2026', saved(55, 200_000, 50_000, table=2026)
    for name, wages, own, request in (('ordinary', 200_000, 25_500, 60_000), ('wages_40000', 40_000, 25_500, 60_000),
                                      ('no_wages', 0, 0, 5_000), ('catch_up_outside', 200_000, 34_000, 60_000)):
        yield f'h43.match.{name}', words(limits.match(now, F(wages), F(own), F(request)))
    first, second = limits.owner_split(F(200_000), F(7, 10), True)
    yield 'h43.missouri', words((limits.missouri_wages(first, F(25_500), low), limits.missouri_wages(second, F(15_000), F(4_500))))
    for prior in ('120000', '155000', '155000.01'):
        yield f'h44.prior_{prior}', saved(55, 200_000, 40_000, F(prior))
    yield 'h44.prior_150001_in_2026', saved(55, 200_000, 40_000, F(150_001), 2026)
    yield 'h44.joint_each', f'{saved(55, 200_000, 40_000, F(180_000))}, {saved(61, 200_000, 40_000, F(100_000))}'
    for name, entered in (('blank_uses_this_salary', None), ('typed_zero', F(0))):
        used, estimated = limits.first_year_prior_wages(entered, F(200_000), F(3, 5))
        yield f'h44.{name}', f'{plain(used)} {"estimated" if estimated else "entered"}'
    # Wages pass the threshold in year 1: the catch-up is still allowed in year 1 and stops in year 2.
    yield 'h44.wages_rise', f'{saved(55, 160_000, 40_000, F(150_000))}, {saved(55, 160_000, 40_000, F(160_000))}'
    # Share 0.6, wages 200,000 in both years, spouse dies at the end of year 1: year 2 tests 120,000.
    before = limits.owner_split(F(200_000), F(3, 5), True)[0]
    yield 'h44.first_survivor_year', saved(55, 200_000, 40_000, before)

    def account(request: int, owner: int | None, joint: bool = False, family: bool | None = None, pay: int = 90_000,
                until: int | None = None, inherited: bool = False, working: bool = True) -> str:
        """Return 'saved / excess' of the health savings account."""
        made = limits.hsa(law, now, request=F(request), pay_left=F(pay), owner_age=owner, family=family, joint=joint,
                          medicare_age=until, inherited=inherited, working=working)
        return words(made, ' / ')
    yield 'h45.single_36', account(10_250, 36, family=False)
    yield 'h45.family_36', account(10_250, 36, family=True)
    for age in (54, 55, 64, 65):
        yield f'h45.self_only_{age}', account(20_000, age, family=False)
    yield 'h45.family_55', account(20_000, 55, family=True)
    yield 'h45.blank_joint', account(20_000, 40, joint=True)
    yield 'h45.blank_survivor', account(20_000, 40)
    yield 'h45.pay_left_3000', account(20_000, 40, pay=3_000)
    yield 'h45.medicare_age_entered_67', account(20_000, 66, until=67)
    yield 'h45.owner_died', account(20_000, None)
    raised = limits.limits(law, F('1.1'))
    yield 'h45.family_55_at_1.1', limits.hsa(law, raised, request=F(20_000), pay_left=F(90_000), owner_age=55, family=True, joint=True)[0]
    yield 'h45.inherited', account(20_000, 50, inherited=True)
    yield 'h45.not_working', account(4_000, 50, pay=3_000, working=False)


def benefit_cases(law: Law) -> Iterator[Case]:
    """h1-1 to h1-3, h1-5: claim ages, streams, factors and the split of taxable benefits."""
    for text in ('61', '62', '62.5', '70', '71'):
        yield f'h11.claim_{text}', refused(lambda value=text: ss.claim_age(law, F(value)))
    yield 'h11.claim_67_as_float', ss.claim_age(law, 67.0)
    yield 'h11.claim_62.5_as_float', refused(lambda: ss.claim_age(law, 62.5))
    rising = [F(102, 100) ** step for step in range(12)]
    yield 'h12.first_years', ' '.join(str(2026 + next(step for step in range(12) if ss.price_index(rising, claimed, opening, step)))
                                      for claimed, opening in ((67, 62), (70, 60)))
    yield 'h12.own_index', ss.price_index(rising, 67, 62, 6) / rising[6]
    yield 'h12.already_claimed', ss.price_index(rising, 66, 68, 1)
    yield 'h12.before_the_claim', ss.price_index(rising, 70, 60, 9)
    yield 'h12.peak_before_the_claim', ss.price_index([F(1), F('1.2'), F(1), F('1.05')], 64, 62, 3)
    yield 'h12.prices_fall', ss.price_index([F(1), F('1.1'), F('0.9')], 66, 66, 2)
    yield 'h12.survivor', ss.survivor_amount(F(3, 5), F(30_000), F(10_000))
    for claimed in range(62, 71):
        yield f'h13.numerator_{claimed}', 3600 * ss.factor(law, 1960, claimed)
    for birth in (1957, 1958, 1959):
        yield f'h13.born_{birth}_claim_70', ss.factor(law, birth, 70)
    for claimed in (62, 67, 70):
        yield f'h13.40000_claim_{claimed}', ss.yearly_amount(law, F(40_000), 2, 1970, claimed, 56)
    yield 'h13.basis_1', ss.yearly_amount(law, F(40_000), 1, 1970, 62, 56)
    yield 'h13.blank_basis', refused(lambda: ss.yearly_amount(law, F(40_000), None, 1970, 62, 56))
    yield 'h13.blank_basis_no_amount', refused(lambda: ss.yearly_amount(law, F(0), None, 1970, 62, 56))
    yield 'h13.basis_2_in_payment', refused(lambda: ss.yearly_amount(law, F(40_000), 2, 1963, 63, 63))
    yield 'h13.survivor', ss.survivor_amount(F(3, 5), 30_000 * ss.factor(law, 1960, 62), 10_000 * ss.factor(law, 1960, 70))
    for name, first, second in (('both', 5_000, 15_000), ('spouse_none', 5_000, 0), ('none', 0, 0)):
        taxable = F(11_100 if first else 0)
        yield f'h15.{name}', words(ss.split_taxable(taxable, F(first), F(second)))


def by_month(law: Law, wages: int, gross: int) -> list[F]:
    """Return what is withheld in the year of 67 for each birth month from January, person born in 1964, year 2031, zero inflation."""
    return [ss.withheld(law, ss.exempt(law), gross=F(gross), wages=F(wages), birth_year=1964, age=67, claimed=62, birth_month=month)
            for month in range(1, 13)]


def earnings_cases(law: Law) -> Iterator[Case]:
    """h1-4: benefits withheld for wages, and tax on what is received."""
    def held(gross: int, wages: int, age: int = 62, claimed: int = 62, month: int | None = 7) -> F:
        """Return the benefit withheld for a person born in July 1965, or in another month."""
        return ss.withheld(law, ss.exempt(law), gross=F(gross), wages=F(wages), birth_year=1965, age=age, claimed=claimed, birth_month=month)
    for name, gross, wages in (('employed62', 40_000, 95_000), ('odd_wages', 40_000, 95_001), ('all', 28_000, 95_000),
                               ('at_the_exempt_amount', 28_000, 25_560), ('wages_105560', 40_000, 105_560), ('no_wages', 40_000, 0)):
        yield f'h14.{name}', held(gross, wages)
    yield 'h14.before_the_claim', held(40_000, 95_000, 62, 63)
    yield 'h14.after_67', held(40_000, 95_000, 68)
    yield 'h14.claimed_at_67', held(40_000, 300_000, 67, 67)
    yield 'h14.year_of_67_born_in_july', held(30_000, 141_840, 67, month=7)
    yield 'h14.blank_month', refused(lambda: held(30_000, 141_840, 67, month=None))
    # A blank month is fine while nothing can be withheld.
    yield 'h14.blank_month_no_wages', held(30_000, 0, 67, month=None)
    yield 'h14.blank_month_no_benefit', held(0, 141_840, 67, month=None)
    yield 'h14.blank_month_claim_at_67', held(30_000, 141_840, 67, 67, month=None)
    yield 'h14.month_13', refused(lambda: held(30_000, 141_840, 67, month=13))
    yield 'h14.december_capped', held(3_000, 300_000, 67, month=12)
    yield 'h14.exempt_2027', words(ss.exempt(law))
    yield 'h14.exempt_2028', words(ss.exempt(law, F('1.025')))
    yield 'h14.exempt_does_not_fall', words(ss.exempt(law, F('0.9')))
    yield 'h14.exempt_keeps_the_year_before', words(ss.exempt(law, F(1), (F(26_160), F(69_600))))
    yield 'h14.exempt_tie_goes_up', ss.exempt(law, F(2_145, 2_130))[0]
    for wages in (141_840, 95_000):
        yield f'h14.year_of_67_by_month.{wages}', words(by_month(law, wages, 30_000))
    yield 'h14.born_1959_in_a_year_before_67', refused(lambda: ss.withheld(
        law, ss.exempt(law), gross=F(1), wages=F(1), birth_year=1959, age=67, claimed=62, birth_month=7))
    received = 40_000 - held(40_000, 95_000)
    other = 95_000 - 5_000 + 195 + F('206.25')
    taxable = cash.taxable_benefits(law, 'single', received, other)
    tax = cash.federal_tax(law, 'single', other - F('206.25') + taxable, 0, 2027, F('206.25'))
    payroll = 95_000 * F(law.value('payroll.social_security_rate.employee') + law.value('payroll.medicare_rate.employee'))
    yield 'h14.employed62.received', received
    yield 'h14.employed62.taxable', taxable
    yield 'h14.employed62.agi', other + taxable
    yield 'h14.employed62.federal', tax
    yield 'h14.employed62.payroll', payroll
    yield 'h14.employed62.total', tax + payroll
    yield 'h14.employed62.cash_change', received + F(cash.e5_income_dividend_and_payroll_tax(law)) - 40_000 - tax - payroll


def senior_cases(law: Law) -> Iterator[Case]:
    """m1: the senior deduction, 2027 unless the name says otherwise."""
    def both(status: str, income: F | int, aged: int, year: int = 2027) -> str:
        """Return 'deduction / federal tax' on ordinary income."""
        amount = F(income)
        return words((cash.senior_deduction(law, status, amount, aged, year), cash.federal_tax(law, status, amount, aged, year)), ' / ')
    for year in (2024, 2025, 2027, 2028, 2029):
        yield f'm1.single_60000.{year}', both('single', 60_000, 1, year)
    for income in (75_000, 75_001):
        yield f'm1.single.{income}', cash.federal_tax(law, 'single', F(income), 1, 2027)
    for status, aged, incomes in (('single', 1, (75_000, 75_001, 174_999, 175_000, 200_000)), ('mfj', 2, (150_000, 249_999, 250_000))):
        for income in incomes:
            yield f'm1.deduction_{status}.{income}', cash.senior_deduction(law, status, F(income), aged, 2027)
    for ages, income in (([66, 64], 160_000), ([66, 65], 160_000), ([66, 65], 200_000), ([66, 64], 200_000)):
        yield f'm1.joint_{ages[0]}_{ages[1]}.{income}', both('mfj', income, cash.aged_people(law, ages))
    yield 'm1.joint_66_64.before', cash.ordinary_tax(law, 'mfj', 160_000 - cash.deduction(law, 'mfj', 1))
    due = 60_000 + rmd.required(law, 73, 73, F(1_000_000))
    yield 'm1.with_required_withdrawal.deduction', cash.senior_deduction(law, 'single', due, 1, 2027)
    yield 'm1.with_required_withdrawal.tax', cash.federal_tax(law, 'single', due, 1, 2027)
    yield 'm1.conversion_20000', both('single', 90_000, 1)
    yield 'm1.conversion_20000.cost', cash.federal_tax(law, 'single', F(90_000), 1, 2027) - cash.federal_tax(law, 'single', F(70_000), 1, 2027)
    # The gain counts in the income that reduces the deduction, and takes the deductions that ordinary income leaves.
    yield 'm1.gain_80000', cash.federal_tax(law, 'single', F(10_000), 1, 2027, F(80_000))
    yield 'm1.loss_carry', cash.loss_carry(law, 'single', F(20_000), F(5_000), 1, 2027)
    yield 'm1.survivor_2028', both('single', 85_000, cash.aged_people(law, [74]), 2028)
    yield 'm1.oregon.federal', cash.h3_taxes_in(law, F(0), 'dor', 2027)[0]
    for name, spending, drawn in (('margin_160063', 160_063, 0), ('margin_159600', 159_600, 0), ('twin_732', 161_383, 732), ('twin_731', 161_383, 731)):
        yield f'm1.oregon.{name}', F(cash.h3_margin(law, Decimal(drawn), spending, basis='dor', senior_year=2027))


def differs(found: F | int | str, expected: str) -> bool:
    """Say whether a priced case misses its hand figure, compared at the decimals the figure shows (a half up)."""
    if isinstance(found, str):
        return found != expected
    if '.' not in expected:
        return found != F(expected)
    unit = F(1, 10 ** len(expected.partition('.')[2]))
    return (F(found) / unit + F(1, 2)) // 1 * unit != F(expected)


def hand_figures() -> dict[str, str]:
    """Read the figures worked by hand."""
    return dict(json.loads(Path(__file__).with_suffix('.json').read_text(encoding='utf-8')))


def cases(law: Law) -> dict[str, F | int | str]:
    """Price every worked case and the combined households from one set of fixtures."""
    groups = (rmd_cases, hsa_cases, medicare_cases, contribution_cases, benefit_cases, earnings_cases, senior_cases, combined_cases)
    found: dict[str, F | int | str] = {}
    for group in groups:
        for name, value in group(law):
            if name in found:
                raise ValueError(f'{name} is priced twice')
            found[name] = value
    return found
