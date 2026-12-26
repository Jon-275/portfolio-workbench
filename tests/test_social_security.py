"""The Social Security functions of both engines against the independent reference, and against each other.

``risk_engine.social_security`` and ``EngineSocialSecurity.bas`` are pure: law figures arrive as arguments. A plan
takes its gross benefits from them; tasks cp5-h1-3 and cp5-h1-4 wire the rest. Here:

- ``Law`` holds the tables of ``Tax_Tables`` to the rule of the reference, and both modules to no law figure of their own.
- ``Rule`` prices the worked cases of cp5-h1-2, h1-3 and h1-4 that these functions can hold, and wider grids.
- ``Sweep`` shows which births need a factor and which reach the earnings test.
- ``Reversal`` plants the registered mistakes of these tasks in a copy of the Python module.
- ``Offline`` runs the VBA source in an interpreter, and ``InCalc`` the whole grid in LibreOffice, equal by hex.

The reference prices in fractions. A result that is one rounding away from the exact figure is compared for
equality with the nearest double. A product of several rounded steps is held to ``rounded``: the bound that those
steps have in double arithmetic, which is no allowance for an error of the rule.
"""
from __future__ import annotations

import ast
import re
import unittest
from collections import Counter
from collections.abc import Callable, Iterator, Mapping, Sequence
from fractions import Fraction
from functools import cache
from pathlib import Path
from tempfile import TemporaryDirectory
from types import ModuleType
from typing import Any

import engine_parity as parity
import law_sources
import mutation_cp5
from engine_fixture import write_ledger, write_values
from policy_reference import LAW, social_security as reference, worked_cases
from pyopenvba.interpreter import Interpreter, VBAArray, VBARuntimeError
from risk_engine import social_security as engine

ROOT = Path(__file__).resolve().parents[1]
PYTHON = ROOT / 'tools' / 'risk_engine' / 'social_security.py'
VBA = ROOT / 'tools' / 'vba' / 'engine' / 'EngineSocialSecurity.bas'
DRIVER = ROOT / 'tests' / 'social_security_calc.bas'
ENTRY = 'Standard.SocialSecurityCalc.SocialSecurity_Run'
FAULT = 20735
F = Fraction

# The functions in the order of their numbers in social_security_calc.bas, by the end of their VBA name.
CALLS = {'full_retirement_months': 'FullRetirementMonths', 'claim_numerator': 'ClaimNumerator', 'claim_amount': 'ClaimAmount',
         'gross': 'Gross', 'survivor_gross': 'SurvivorGross', 'monthly_exempt': 'MonthlyExempt', 'tested': 'Tested',
         'withheld': 'Withheld', 'received': 'Received', 'primary_share': 'PrimaryShare'}
FIELDS = (*CALLS, 'refused')
Call = tuple[str, tuple[float, ...]]


def figures(block: str) -> dict[str, float]:
    """Return the first figure of each row of a source block of Tax_Tables, by its label."""
    return {row.label: float(row.figures[0]) for row in law_sources.BLOCKS[block].table}


CLAIMS = figures('social_security_claim_factors')
MONTHS = {int(re.findall(r'\d{4}', label)[0]): value for label, value in CLAIMS.items() if label.startswith('Full')}
NUMERATORS = {int(re.findall(r'\d+', label)[0]): value for label, value in CLAIMS.items() if label.startswith('Claim')}
TABLE_MONTHS = MONTHS[max(MONTHS)]
RETIREMENT_AGE = int(TABLE_MONTHS) // 12
MONTHLY = tuple(figures('earnings_test_exempt').values())
YEARLY = (12 * MONTHLY[0], 12 * MONTHLY[1])
# No block of Tax_Tables holds these three. The task that wires the earnings test must place them.
STEP = float(LAW.value('ss.earnings_test.exempt_rounding'))
PER_DOLLAR = tuple(map(float, LAW.values('ss.earnings_test.dollars_per_dollar')))


def rounded(exact: Fraction, steps: int) -> Fraction:
    """Return how far a positive result of ``steps`` correctly rounded products and sums can be from the exact one."""
    return abs(exact) * ((1 + F(1, 2 ** 53)) ** steps - 1)


def refuses(call: Callable[[], object]) -> bool:
    """Return whether a call refuses its arguments."""
    try:
        call()
    except ValueError:
        return True
    return False


def numerator(module: Any, birth_year: int, claimed: int, numerators: Mapping[int, float] = NUMERATORS) -> float:
    """Price a claim factor's numerator the way an engine will: the months first, then the table."""
    own = module.full_retirement_months(birth_year, MONTHS)
    return float(module.claim_numerator(claimed, own, TABLE_MONTHS, numerators))


def held(module: Any, gross: float, wages: float, age: int, claimed: int, month: int = 7,
         exempt: Sequence[float] = YEARLY) -> float:
    """Price what is withheld at the 2027 amounts, or at others."""
    return float(module.withheld(gross, wages, age, claimed, RETIREMENT_AGE, month, *exempt, *PER_DOLLAR))


def expected_held(gross: float, wages: float, age: int, claimed: int, month: int | None = 7, birth_year: int = 1965,
                  exempt: Sequence[float] = YEARLY) -> Fraction:
    """Price the same with the reference."""
    return reference.withheld(LAW, (F(exempt[0]), F(exempt[1])), gross=F(gross), wages=F(wages), birth_year=birth_year, age=age,
                              claimed=claimed, birth_month=month)


def unequal(name: str, got: float, exact: Fraction | int | str) -> Iterator[str]:
    """Name a result that is not the double nearest to the exact figure."""
    if got != float(F(exact)):
        yield f'{name}: {got!r}, not {float(F(exact))!r}'


def apart(name: str, got: float, exact: Fraction, steps: int) -> Iterator[str]:
    """Name a result that lies further from the exact figure than its roundings can put it."""
    if abs(F(got) - exact) > rounded(exact, steps):
        yield f'{name}: {got!r}, not {float(exact)!r}'


def stream_problems(module: Any) -> Iterator[str]:
    """cp5-h1-2: the gross benefit of each person, each on an index of their own, and the survivor's."""
    hand = worked_cases.hand_figures()
    yield from unequal('h12.survivor', module.survivor_gross(.6, 30_000., 10_000., 1.), hand['h12.survivor'])
    rising = [F(102, 100) ** step for step in range(12)]
    index = {who: float(reference.price_index(rising, claimed, opening, 11)) for who, claimed, opening in
             (('primary', 67, 62), ('spouse', 70, 60))}
    for who, amount in (('primary', 30_000.), ('spouse', 10_000.)):
        yield from apart(f'h12.{who}_own_index', module.gross(amount, 1, 0., index[who]), F(amount) * F(index[who]), 1)
    yield from apart('h12.survivor_index', module.survivor_gross(.6, 30_000., 10_000., index['primary']),
                     reference.survivor_amount(F(.6), F(30_000), F(10_000)) * F(index['primary']), 3)
    # The index of the reference: a benefit in payment, the claim after a peak, and falling prices.
    for name in ('h12.already_claimed', 'h12.before_the_claim', 'h12.peak_before_the_claim', 'h12.prices_fall'):
        yield from apart(name, module.gross(40_000., 1, 0., float(F(hand[name]))), 40_000 * F(float(F(hand[name]))), 1)
    for share in (0., .5, .6, 1.):
        for primary in (0., 28_000., 41_234.56):
            for spouse in (0., 12_400., 7_777.77):
                for factor in (0., 1., 1.1, 1.7324):
                    exact = reference.survivor_amount(F(share), F(primary), F(spouse)) * F(factor)
                    yield from apart(f'survivor {share} {primary} {spouse} {factor}',
                                     module.survivor_gross(share, primary, spouse, factor), exact, 3)


def factor_problems(module: Any, numerators: Mapping[int, float] = NUMERATORS) -> Iterator[str]:
    """cp5-h1-3: full retirement ages, claim factors and the basis of an amount."""
    hand = worked_cases.hand_figures()
    for birth in range(1957, 2011):
        yield from unequal(f'months born {birth}', module.full_retirement_months(birth, MONTHS),
                           reference.full_retirement_months(LAW, birth))
        for claimed in range(62, 71):
            yield from unequal(f'numerator born {birth} claim {claimed}', numerator(module, birth, claimed, numerators),
                               3600 * reference.factor(LAW, birth, claimed))
    for claimed in range(62, 71):
        yield from unequal(f'h13.numerator_{claimed}', numerator(module, 1960, claimed, numerators), hand[f'h13.numerator_{claimed}'])
    for birth in (1957, 1958, 1959):
        yield from unequal(f'h13.born_{birth}_claim_70', numerator(module, birth, 70, numerators) / 3600, hand[f'h13.born_{birth}_claim_70'])
    for claimed in (62, 67, 70):
        yield from unequal(f'h13.40000_claim_{claimed}', module.claim_amount(40_000., 2, numerator(module, 1970, claimed, numerators)),
                           hand[f'h13.40000_claim_{claimed}'])
    yield from unequal('h13.basis_1', module.claim_amount(40_000., 1, 0.), hand['h13.basis_1'])
    first, second = (module.claim_amount(amount, 2, numerator(module, 1960, claimed, numerators))
                     for amount, claimed in ((30_000., 62), (10_000., 70)))
    yield from unequal('h13.survivor', module.survivor_gross(.6, first, second, 1.), hand['h13.survivor'])
    for name, amount, basis in (('blank_basis', 40_000., 0), ('blank_basis_no_amount', 0., 0), ('basis 3', 40_000., 3)):
        if refuses(lambda: module.claim_amount(amount, basis, 3600.)) != (hand.get(f'h13.{name}', 'refused') == 'refused'):  # noqa: B023
            yield f'h13.{name}: refused or accepted wrongly'
    for claimed in (61, 71):
        if not refuses(lambda: numerator(module, 1960, claimed, numerators)):  # noqa: B023
            yield f'claim at {claimed}: accepted'
    if not refuses(lambda: module.full_retirement_months(1956, MONTHS)):
        yield 'born 1956: accepted'
    for amount in (12_345.67, 28_001., 40_000.):
        for claimed in range(62, 71):
            for factor in (1., 1.1, 1.7324):
                exact = reference.yearly_amount(LAW, F(amount), 2, 1970, claimed, 56) * F(factor)
                yield from apart(f'gross {amount} claim {claimed} x {factor}',
                                 module.gross(amount, 2, numerator(module, 1970, claimed, numerators), factor), exact, 3)


def earnings_problems(module: Any) -> Iterator[str]:
    """cp5-h1-4: exempt amounts, and what is withheld and received."""
    hand = worked_cases.hand_figures()

    def yearly(index: float, base_index: float = 1., previous: Sequence[float] = MONTHLY) -> list[float]:
        """Price both yearly exempt amounts from the monthly ones."""
        return [12 * module.monthly_exempt(base, index, base_index, STEP, before) for base, before in zip(MONTHLY, previous, strict=True)]

    for name, got in (('2027', yearly(1.)), ('2028', yearly(1.025)), ('does_not_fall', yearly(.9)),
                      ('keeps_the_year_before', yearly(1., 1., (2_180., 5_800.))), ('tie_goes_up', yearly(2_145., 2_130.)[:1])):
        for place, (amount, want) in enumerate(zip(got, hand[f'h14.exempt_{name}'].split(), strict=True)):
            yield from unequal(f'h14.exempt_{name}[{place}]', amount, want)
    before: Sequence[float] = MONTHLY
    known = tuple(map(F, YEARLY))
    for step in range(1, 1_000):
        index, base_index = 1 + step * .0037, 1.0125
        now = yearly(index, base_index, before)
        known = reference.exempt(LAW, F(index) / F(base_index), known)
        for place in (0, 1):
            yield from unequal(f'exempt {step}[{place}]', now[place], known[place])
        before = [amount / 12 for amount in now]
    for name, gross, wages, age, claimed, month in (
            ('employed62', 40_000., 95_000., 62, 62, 7), ('odd_wages', 40_000., 95_001., 62, 62, 7), ('all', 28_000., 95_000., 62, 62, 7),
            ('at_the_exempt_amount', 28_000., 25_560., 62, 62, 7), ('wages_105560', 40_000., 105_560., 62, 62, 7),
            ('no_wages', 40_000., 0., 62, 62, 7), ('before_the_claim', 40_000., 95_000., 62, 63, 7), ('after_67', 40_000., 95_000., 68, 62, 7),
            ('claimed_at_67', 40_000., 300_000., 67, 67, 7), ('year_of_67_born_in_july', 30_000., 141_840., 67, 62, 7),
            ('december_capped', 3_000., 300_000., 67, 62, 12), ('blank_month_no_wages', 30_000., 0., 67, 62, 0),
            ('blank_month_no_benefit', 0., 141_840., 67, 62, 0), ('blank_month_claim_at_67', 30_000., 141_840., 67, 67, 0)):
        try:
            yield from unequal(f'h14.{name}', held(module, gross, wages, age, claimed, month), hand[f'h14.{name}'])
        except ValueError:
            yield f'h14.{name}: refused'
    for name, month in (('blank_month', 0), ('month_13', 13)):
        if not refuses(lambda: held(module, 30_000., 141_840., 67, 62, month)):  # noqa: B023
            yield f'h14.{name}: accepted'
    for wages in (141_840., 95_000.):
        for month, want in enumerate(hand[f'h14.year_of_67_by_month.{wages:.0f}'].split(), 1):
            yield from unequal(f'h14.year_of_67 {wages} month {month}', held(module, 30_000., wages, 67, 62, month), want)
    yield from unequal('h14.employed62.received', module.received(40_000., held(module, 40_000., 95_000., 62, 62)),
                       hand['h14.employed62.received'])


def split_problems(module: Any) -> Iterator[str]:
    """cp5-h1-5: the primary's part of what a couple receives, and the split of taxable benefits it gives."""
    hand = worked_cases.hand_figures()
    for name, taxable, primary, spouse in (('h15.both', 11_100, 5_000., 15_000.), ('h15.spouse_none', 11_100, 7_000., 0.), ('h15.none', 0, 0., 0.),
                                           ('cx6.taxable_split', 23_613, 7_780., 20_000.)):
        wanted = [F(part) for part in hand[name].split()]
        own = module.primary_share(primary, spouse) * taxable
        yield from apart(f'{name} primary', own, wanted[0], 2)
        yield from apart(f'{name} spouse', taxable - own, wanted[1], 3)
    for primary in GROSS:
        for spouse in GROSS:
            share = module.primary_share(primary, spouse)
            yield from apart(f'share {primary} {spouse}', share, reference.split_taxable(F(1), F(primary), F(spouse))[0], 2)
            if (primary == 0 or spouse == 0) and share != float(primary > 0):
                yield f'share {primary} {spouse}: {share!r} is not exact'


WAGES = (0., 1., 25_560., 25_561., 25_562., 67_920., 95_000., 95_001., 105_560., 141_840., 300_000.)
GROSS = (0., 1., 12_000., 28_000., 40_000.)


def withheld_grid() -> Iterator[tuple[float, ...]]:
    """Yield gross, wages, age, claim age and birth month: every claim age, every month and the ages around them."""
    for claimed in range(62, 71):
        for month in range(1, 13):
            for age in range(61, 72):
                for wages in WAGES:
                    for gross in GROSS:
                        yield gross, wages, age, claimed, month


def withheld_problems(module: Any) -> Iterator[str]:
    """cp5-h1-4: the grid of claim ages, birth months, ages, wages and benefits against the reference."""
    for gross, wages, age, claimed, month in withheld_grid():
        got = held(module, gross, wages, int(age), int(claimed), int(month))
        yield from unequal(f'withheld {gross} {wages} at {age}, claim {claimed}, month {month}', got,
                           expected_held(gross, wages, int(age), int(claimed), int(month)))
        if not 0 <= module.received(gross, got) <= gross:
            yield f'received {gross} {wages} at {age}: outside 0 to the gross benefit'


@cache
def grid() -> tuple[Call, ...]:
    """Return the calls both engines answer: the worked cases, the grids above and the refusals."""
    calls: list[Call] = [('full_retirement_months', (birth,)) for birth in range(1955, 1966)]
    for birth in range(1957, 1961):
        calls += [('claim_numerator', (claimed, MONTHS[birth], TABLE_MONTHS)) for claimed in range(60, 73)]
    amounts = (0., .01, 12_345.67, 28_001., 40_000., 1e6 / 3)
    factors = (0., 1., 1.02 ** 9, 1.7324, 2 / 3)
    for amount in amounts:
        for figure in (*NUMERATORS.values(), 4_608., 0.):
            calls += [('claim_amount', (amount, basis, figure)) for basis in (0, 1, 2, 3)]
            calls += [('gross', (amount, basis, figure, factor)) for basis in (0, 1, 2) for factor in factors]
        calls += [('survivor_gross', (share, amount, other, factor)) for share in (0., .5, .6, 2 / 3, 1.) for other in amounts
                  for factor in factors]
    for base in MONTHLY:
        calls += [('monthly_exempt', (base, 1 + step * .0037, base_index, STEP, base + 10 * (step % 3)))
                  for step in range(-30, 1_000) for base_index in (1., 1.0125)]
        calls += [('monthly_exempt', (base, base + tie, base, STEP, base)) for tie in range(-20, 41)]
    for gross, wages, age, claimed, month in withheld_grid():
        calls.append(('withheld', (gross, wages, age, claimed, RETIREMENT_AGE, month, *YEARLY, *PER_DOLLAR)))
        if month == 1:
            calls.append(('tested', (gross, wages, age, claimed, RETIREMENT_AGE)))
    # Cents, later exempt amounts, and a month that is not one of the twelve.
    for month in range(14):
        for wages in (95_000.01, 87_654.32, 141_840.99, 1e6 / 7):
            for age in range(62, 69):
                calls.append(('withheld', (33_333.33, wages, age, 62, RETIREMENT_AGE, month, 26_160., 69_600., *PER_DOLLAR)))
    calls += [('received', (gross, taken)) for gross in GROSS for taken in (0., 1 / 3, gross / 3, gross)]
    calls += [('primary_share', (primary, spouse)) for primary in (*GROSS, *amounts) for spouse in (*GROSS, *amounts)]
    return tuple(calls)


def arguments(name: str, given: Sequence[float]) -> tuple[Any, ...]:
    """Return the arguments of a Python call: ages, years, months and bases as whole numbers, and the table it needs."""
    whole = {'full_retirement_months': (0,), 'claim_numerator': (0,), 'claim_amount': (1,), 'gross': (1,), 'tested': (2, 3, 4),
             'withheld': (2, 3, 4, 5)}.get(name, ())
    table = {'full_retirement_months': (MONTHS,), 'claim_numerator': (NUMERATORS,)}.get(name, ())
    return (*(int(value) if place in whole else value for place, value in enumerate(given)), *table)


def answer(name: str, given: Sequence[float]) -> tuple[int, float]:
    """Return the field and value of one call in Python: the function's own field, or the refusal."""
    try:
        return FIELDS.index(name) + 1, float(getattr(engine, name)(*arguments(name, given)))
    except ValueError:
        return len(FIELDS), float(FAULT)


def expected_ledger(calls: Sequence[Call]) -> dict[tuple[int, int, int, int], float]:
    """Return Python's answers under the keys the driver writes."""
    ledger = {}
    for number, (name, given) in enumerate(calls, 1):
        place, value = answer(name, given)
        ledger[0, 0, number, place] = value
    return ledger


def changed(source: str, old: str, new: str) -> str:
    """Return a source with one place replaced."""
    if source.count(old) != 1:
        raise ValueError(f'The text occurs {source.count(old)} times: {old}')
    return source.replace(old, new)


def planted(old: str, new: str) -> ModuleType:
    """Return a copy of the Python module with one mistake in it."""
    module = ModuleType('planted')
    exec(compile(changed(PYTHON.read_text(encoding='utf-8'), old, new), str(PYTHON), 'exec'), module.__dict__)  # noqa: S102
    return module


class Law(unittest.TestCase):
    """What the functions are given, and that they hold no figure of their own."""

    def test_the_tables_are_the_rule(self) -> None:
        self.assertEqual({born: int(months) for born, months in MONTHS.items()},
                         {born: reference.full_retirement_months(LAW, born) for born in range(1957, 1961)})
        self.assertEqual({claimed: F(figure) for claimed, figure in NUMERATORS.items()},
                         {claimed: 3600 * reference.factor(LAW, 1960, claimed) for claimed in range(62, 71)})
        self.assertEqual(MONTHLY, tuple(map(float, LAW.values('ss.earnings_test.monthly_exempt'))))
        self.assertEqual((TABLE_MONTHS, RETIREMENT_AGE), (804., 67))

    def test_no_law_figure_in_either_module(self) -> None:
        """Months a year, the scale of the printed factors, a half, the two codes of the basis, 0 and 1: nothing else."""
        allowed = {0, 1, 2, 12, 3600, .5}
        found = {node.value for node in ast.walk(ast.parse(PYTHON.read_text(encoding='utf-8')))
                 if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)) and not isinstance(node.value, bool)}
        self.assertLessEqual(found, allowed)
        code = '\n'.join(re.sub(r'"[^"]*"', '', line).split("'", 1)[0] for line in VBA.read_text(encoding='ascii').splitlines()
                         if not line.startswith('Attribute'))
        numbers = {float(text) for text in re.findall(r'(?<![\w.])\d+(?:\.\d+)?', code)}
        self.assertEqual(numbers - allowed, {float(FAULT)})

    def test_both_modules_have_the_same_functions(self) -> None:
        public = [node.name for node in ast.parse(PYTHON.read_text(encoding='utf-8')).body if isinstance(node, ast.FunctionDef)
                  and not node.name.startswith('_')]
        self.assertEqual(public, list(CALLS))
        self.assertEqual(re.findall(r'(?m)^Public Function EngineSocialSecurity_(\w+)\(', VBA.read_text(encoding='ascii')),
                         list(CALLS.values()))


class Rule(unittest.TestCase):
    """The Python functions against the reference."""

    def holds(self, problems: Iterator[str]) -> None:
        """Require that no case differs, and name the first that do."""
        found = list(problems)
        self.assertEqual(found[:10], [], f'{len(found)} cases differ')

    def test_h1_2_streams(self) -> None:
        self.holds(stream_problems(engine))

    def test_h1_3_factors(self) -> None:
        self.holds(factor_problems(engine))

    def test_h1_4_earnings_test(self) -> None:
        self.holds(earnings_problems(engine))

    def test_h1_4_every_claim_age_and_birth_month(self) -> None:
        self.assertEqual(sum(1 for _ in withheld_grid()), 9 * 12 * 11 * 11 * 5)
        self.holds(withheld_problems(engine))

    def test_h1_5_split(self) -> None:
        self.holds(split_problems(engine))


class Sweep(unittest.TestCase):
    """What the plan says never happens."""

    def test_births_before_1957_never_need_a_factor(self) -> None:
        """A factor applies only to a benefit that has not started at the opening, in 2026 or later."""
        births = Counter(opening - age for opening in range(2026, 2061) for age in range(18, 111) for claimed in range(62, 71)
                         if age < claimed)
        self.assertEqual((min(births), sum(births.values())), (1957, 35 * sum(claimed - 18 for claimed in range(62, 71))))
        for birth in births:
            for claimed in range(62, 71):
                self.assertGreater(numerator(engine, birth, claimed), 0)

    def test_births_before_1960_never_reach_the_earnings_test(self) -> None:
        reached: Counter[int] = Counter()
        years = 0
        for opening in range(2026, 2061):
            for opening_age in range(18, 111):
                for claimed in range(62, 71):
                    for step in range(1, 126 - opening_age):
                        years += 1
                        if engine.tested(1., 1., opening_age + step, claimed, RETIREMENT_AGE):
                            reached[opening - opening_age] += 1
        self.assertEqual((min(reached), years), (1960, 35 * 9 * sum(125 - age for age in range(18, 111))))

    def test_the_month_is_needed_exactly_when_the_reference_asks_for_it(self) -> None:
        """The caller refuses a blank month where ``tested`` holds in the year of 67. The reference refuses it in the same years."""
        counts: Counter[bool] = Counter()
        for gross, wages, age, claimed, month in withheld_grid():
            if month == 1:
                needed = age == RETIREMENT_AGE and engine.tested(gross, wages, int(age), int(claimed), RETIREMENT_AGE)
                self.assertEqual(needed, refuses(lambda: expected_held(gross, wages, int(age), int(claimed), None)))  # noqa: B023
                counts[needed] += 1
        self.assertEqual(sum(counts.values()), 9 * 11 * 11 * 5)
        self.assertGreater(min(counts.values()), 100)


# Registered mistakes (tests/mutants_cp5.json) that a function of the module can hold: the text, the mistake, its check.
_TESTED = '    if not tested(gross, wages, age, claim_age, retirement_age):'
_NO_MONTH = "raise ValueError(f'The earnings test needs a birth month from 1 to 12, not {birth_month}.')"
_NO_FACTOR = "raise ValueError(f'No claim factor for age {claim_age} and a full retirement age of {own_months} months.')"
MUTANTS: dict[str, tuple[str, str, Callable[[Any], Iterator[str]]]] = {
    'h12.two_streams': ('return share * (primary + spouse) * index', 'return (primary + spouse) * index', stream_problems),
    'h12.index_twice': ('numerator) * index', 'numerator) * index * index', stream_problems),
    'h13.month_off': ('(table_months - own_months) * step', '(table_months - own_months + 1) * step', factor_problems),
    'h13.one_rate': ('(numerators[start + 1] - numerators[start]) / 12', '(numerators[max(start, 66) + 1] - numerators[max(start, 66)]) / 12',
                     factor_problems),
    'h13.credit_past_70': (_NO_FACTOR, f"if claim_age < min(numerators):\n            {_NO_FACTOR}\n"
                           '        return numerators[max(numerators)] + 288 * (claim_age - max(numerators))', factor_problems),
    'h13.blank_basis_accepted': ('if basis != 2:', 'if basis not in (0, 2):', factor_problems),
    'h14.half_at_67': ('exempt_during, dollars_during))', 'exempt_during, dollars_before))', earnings_problems),
    'h14.cap_dropped': ('min(gross * months / 12, ', 'min(gross, ', earnings_problems),
    'h14.half_to_even': ('floor(base * index / base_index / step + 0.5)', 'round(base * index / base_index / step)', earnings_problems),
    'h14.exempt_falls': ('max(previous, step * floor(base * index / base_index / step + 0.5))',
                         'step * floor(base * index / base_index / step + 0.5)', earnings_problems),
    'h14.cents_kept': ('float(floor(max(0.0, wages - exempt) / dollars))', 'max(0.0, wages - exempt) / dollars', earnings_problems),
    'h14.blank_month_accepted': (_NO_MONTH, 'birth_month = 7', earnings_problems),
    'h14.withheld_after_a_claim_at_67': ('claim_age < retirement_age', 'claim_age <= retirement_age', earnings_problems),
    'h14.blank_month_refused_too_early': (_TESTED, f"    if not 1 <= birth_month <= 12:\n        {_NO_MONTH}\n{_TESTED}", earnings_problems),
    'h15.half_each': ('primary / total if total else 0.0', '0.5 if total else 0.0', split_problems),
    'own.no_test_for_nothing': ('primary / total if total else 0.0', 'primary / total if total else 1.0', split_problems),
    'own.wages_of_the_whole_year': ('_excess(wages * months / 12, ', '_excess(wages, ', earnings_problems),
    'own.birth_month_counts': ('months = birth_month - 1', 'months = birth_month', earnings_problems),
}


class Reversal(unittest.TestCase):
    """Each mistake planted in a copy of the Python module is seen."""

    def test_each_mutant_is_seen(self) -> None:
        registered = {item['id'] for item in mutation_cp5.load()}
        self.assertLessEqual({name for name in MUTANTS if not name.startswith('own.')}, registered)
        self.assertGreater(len(MUTANTS), 0)
        for name, (old, new, problems) in MUTANTS.items():
            with self.subTest(mutant=name):
                self.assertTrue(any(problems(planted(old, new))), 'no case differs')

    def test_a_wrong_figure_is_seen(self) -> None:
        """h13.numerator: each numerator of the table, one too high."""
        for claimed in NUMERATORS:
            with self.subTest(claimed=claimed):
                self.assertTrue(any(factor_problems(engine, {**NUMERATORS, claimed: NUMERATORS[claimed] + 1})))


class Offline(unittest.TestCase):
    """The VBA source in an interpreter: every function on a part of the grid, without LibreOffice."""

    def test_vba_equals_python_on_a_part_of_the_grid(self) -> None:
        machine = Interpreter()
        machine.add_module(VBA.read_text(encoding='ascii'), name='EngineSocialSecurity')
        tables = {name: VBAArray([(min(table), max(table))], element_type='Double', items=list(table.values()))
                  for name, table in (('full_retirement_months', MONTHS), ('claim_numerator', NUMERATORS))}
        counts: Counter[str] = Counter()
        for name, given in (*grid()[:60], *grid()[60::37]):
            place, want = answer(name, given)
            values = [int(value) if isinstance(value, int) else value for value in arguments(name, given)[:len(given)]]
            values += [tables[name]] if name in tables else []
            with self.subTest(call=name, given=given):
                if place == len(FIELDS):
                    with self.assertRaisesRegex(VBARuntimeError, str(FAULT)):
                        machine.run(f'EngineSocialSecurity_{CALLS[name]}', values)
                else:
                    got = machine.run(f'EngineSocialSecurity_{CALLS[name]}', values)
                    self.assertEqual(float(bool(got) if name == 'tested' else got).hex(), want.hex())
            counts[FIELDS[place - 1]] += 1
        self.assertEqual(set(counts), set(FIELDS))


class InCalc(unittest.TestCase):
    """The VBA source in LibreOffice on the whole grid, equal by hex."""

    profile: Path
    folder: Path
    created: parity.Outcome

    @classmethod
    def setUpClass(cls) -> None:
        scratch = TemporaryDirectory(prefix='social-security-')
        cls.addClassCleanup(scratch.cleanup)
        root = Path(scratch.name).resolve()
        cls.profile, cls.folder = root / 'profile', root / 'fixture'
        cls.created = parity.create_profile(cls.profile)

    def report(self, source: str) -> tuple[parity.Outcome, parity.ParityReport]:
        """Run the grid through one text of the module and compare the answers with Python's."""
        self.settled(self.created)
        parity.install_profile(self.profile, {**parity.harness_sources(), 'EngineSocialSecurity': source,
                                              'SocialSecurityCalc': DRIVER.read_text(encoding='ascii')})
        values = [value for table in (MONTHS, NUMERATORS) for value in (min(table), max(table), *table.values())]
        for name, given in grid():
            values += [list(CALLS).index(name) + 1, *given]
        write_values(self.folder / 'values.txt', [float(value) for value in values])
        write_ledger(self.folder / 'expected.txt', expected_ledger(grid()))
        (self.folder / 'actual.txt').unlink(missing_ok=True)
        outcome = parity.run_macro(self.profile, ENTRY, {parity.FOLDER_VARIABLE: str(self.folder)}, done=self.folder / 'done.txt',
                                   limit=600., started=self.folder / 'started.txt')
        self.settled(outcome)
        self.assertEqual((outcome.status, outcome.detail), ('done', ''))
        return outcome, parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', FIELDS)

    def settled(self, outcome: parity.Outcome) -> None:
        """Fail when Calc is required and the run did not end; else skip by name."""
        verdict, reason = parity.settle(outcome, required=parity.calc_required())
        if verdict == 'fail':
            self.fail(reason)
        if verdict == 'skip':
            self.skipTest(reason)

    def test_vba_equals_python_on_every_case(self) -> None:
        outcome, report = self.report(VBA.read_text(encoding='ascii'))
        self.assertTrue(report.exact, report.summary() + ''.join(
            f'\n  {grid()[line.year - 1]}: {line.expected} != {line.actual}' for line in report.first))
        self.assertEqual(report.compared, len(grid()))
        self.assertEqual(set(report.compared_by_field), set(FIELDS))
        print(f'\nsocial security: {report.compared:,} calls equal by hex in {outcome.seconds:.1f} s of LibreOffice: '
              + ', '.join(f'{name} {count:,}' for name, count in report.compared_by_field.items()))

    def test_a_different_order_of_arithmetic_is_seen(self) -> None:
        """The comparison sees one changed rounding: the index before the factor."""
        source = changed(VBA.read_text(encoding='ascii'), 'EngineSocialSecurity_ClaimAmount(amount, basis, numerator) * index',
                         'EngineSocialSecurity_ClaimAmount(amount * index, basis, numerator)')
        _, report = self.report(source)
        self.assertEqual(set(report.by_field), {'gross'})
        self.assertFalse(report.exact)


if __name__ == '__main__':
    unittest.main()
