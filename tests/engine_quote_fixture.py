"""The quote fixture: Python's year quote facts, the requests, and what the Python quote answers.

Unit K-4 ports the CP2 quote to VBA (``EngineSchedule``, ``EngineQuote``, ``EngineState``,
``EngineDecimal``). This module is the isolated leg of its parity proof: the quote facts the
Python engine builds for a year travel to VBA as one vector of exact numbers, and both
engines price the same requests.

States, identities and invariants (design ``r2/design-k-4.md``, section 2):

- A case is one ``QuoteFacts`` the Python engine built while it ran a recorded plan
  (``capture``): the year's federal tax, its state facts and schedules, the income and the
  cash. ``flatten`` writes it as ``QUOTE_FACT_FIELDS`` (fixed places) and then its tables
  (two bracket charts and the state schedules), each number exactly.
- A request is a plain quote (op 1) or a local quote (op 2) at one draw, with or without a
  conversion, and for op 2 a side. ``requests`` lists them from the year's own landmarks.
- I1 plain parity: for op 1 every field of ``PLAIN_FIELDS`` equals Python's ``quote_cash``
  and ``quote`` by hex. I2 local parity: for op 2 the margin, the piece, the distance, the
  quadratic flag and every change in emitted order (distance, rule code, jump, owner) are
  equal by hex. I4: a request Python refuses carries the status code of its reason
  (``STATUS``), and VBA must answer the same code; an answer Python gives that VBA refuses,
  or the other way, is counted and named.
- What VBA refuses that Python prices is listed in ``VBA_ONLY_STATUSES`` with its reason
  (states no workbook input reaches; the one case the sign of a zero decides).
- I9 fresh oracle: the manifest records the git tree of ``tools``; ``check_tree`` refuses a
  fixture written from another tree.

    python tests/engine_quote_fixture.py OUT_DIR [--all]

writes a fixture folder (the selected cases, or every captured case with ``--all``).
"""

from __future__ import annotations

import hashlib
import math
import random
import re
import struct
import subprocess
import sys
from collections.abc import Callable, Iterable, Mapping, Sequence
from dataclasses import dataclass, field, replace
from decimal import Decimal
from pathlib import Path
from typing import Any
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))

from engine_fixture import decode, encode  # noqa: E402
from parity_fields import QUOTE_CHANGE_FIELDS, QUOTE_FIELDS, QUOTE_LOCAL_FIELDS, QUOTE_PLAIN_FIELDS, fields_digest  # noqa: E402
from risk_engine import funding, missouri_tax, schedule, state_schedules  # noqa: E402
from risk_engine.allocation import allocation_facts  # noqa: E402
from risk_engine.funding import FundingInputs  # noqa: E402
from risk_engine.missouri_editable_tax import MissouriAtParQuote  # noqa: E402
from risk_engine.owned_brokerage import BrokerageAmounts, BrokerageOwnership  # noqa: E402
from risk_engine.funding_direct import PAYING, REPRICE, REPRICE_ULPS, reprice_threshold, year_scale  # noqa: E402
from risk_engine.quote import QuoteFacts, quote, quote_cash, quote_facts  # noqa: E402
from risk_engine.quote_local import local_quote  # noqa: E402
from risk_engine.schedule import BIG, DENSE_CREDIT_STEPS, JUMP, NEAR, T0, ForecastCredit, NeedsReview, Schedule  # noqa: E402
from risk_engine.schedule_rules import RULES  # noqa: E402
from risk_engine.shared_state_quote import SharedStateQuote  # noqa: E402
from risk_engine.state_quote import CaliforniaQuote, KansasQuote, NoStateIncomeTax  # noqa: E402
from risk_engine.tax import KansasTaxInputs, TaxInputs  # noqa: E402
from risk_engine.kansas_tax import KANSAS_JOINT_AMOUNTS, KANSAS_SINGLE_AMOUNTS  # noqa: E402
from state_policy import CALIFORNIA_POLICY_V1, KANSAS_SHARED_POLICY, MISSOURI_POLICY, OREGON_SHARED_POLICY  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
QUOTE_MODULE = ROOT / 'tools' / 'vba' / 'engine' / 'EngineQuote.bas'
MODE = 'quote'
SCHEMA = 1

# The state kinds the vector names; NOT_PORTED is a state no workbook input reaches.
STATE_NONE, STATE_CALIFORNIA, STATE_KANSAS, STATE_OREGON, STATE_MISSOURI, STATE_NOT_PORTED = range(6)
OWNER_CODES = {'': 0, 'left': 1, 'right': 2}
OP_PLAIN, OP_LOCAL = 1, 2

# The fixed places of the facts vector, in order. EngineQuote.bas holds them as QF_ constants.
QUOTE_FACT_FIELDS: tuple[str, ...] = (
    'STATE_KIND', 'OWNED', 'MISSOURI_AT_PAR',
    'FEDERAL_DEDUCTION', 'LOSS_LIMIT', 'SS_LOW', 'SS_HIGH', 'SS_LOW_RATE', 'SS_HIGH_RATE', 'NIIT_RATE',
    'NIIT_THRESHOLD', 'AMT_EXEMPTION', 'AMT_PHASEOUT', 'AMT_PHASEOUT_RATE', 'AMT_THRESHOLD', 'AMT_RATE',
    'AMT_UPPER_RATE',
    *(f'ACA_{band}_{part}' for band in range(1, 7) for part in ('START', 'END', 'LOW', 'HIGH')),
    'ORDINARY_INCOME', 'QUALIFIED_DIVIDENDS', 'INVESTMENT_INTEREST', 'TAX_EXEMPT_INTEREST', 'SOCIAL_SECURITY',
    'HSA_CONTRIBUTION', 'PAYROLL_TAX', 'SDI', 'OPENING_FEDERAL_LOSS', 'OPENING_CA_LOSS',
    'HAS_HOUSEHOLD', 'HH_PRIMARY_BENEFIT_SHARE', 'HH_PRIMARY_WAGES', 'HH_PRIMARY_DEFERRAL', 'HH_PRIMARY_HSA', 'HH_OTHER_INCOME', 'HH_ACCOUNT_OWNER',
    'HH_ACTUAL', 'HH_BENCHMARK', 'HH_FPL',
    'CASH_INCOME', 'REQUIRED_SPENDING', 'HSA_PAID', 'OPENING_TAX_PAYABLE', 'TAXABLE_AVAILABLE',
    'TRADITIONAL_AVAILABLE', 'ROTH_AVAILABLE', 'MANDATORY', 'HEADROOM', 'OPENING_TRADITIONAL', 'BASIS_RATIO',
    'REQUESTED_CONVERSION', 'ORDER', 'CONVERSION_ALLOWED', 'ACA_ACTUAL', 'ACA_BENCHMARK', 'ACA_FPL',
    'HAS_OPENING_BASIS', 'OPENING_BROKERAGE_BASIS',
    'CA_DEDUCTION', 'CA_SURTAX_THRESHOLD', 'CA_SURTAX_RATE', 'CA_CREDIT', 'CA_CREDIT_COUNT', 'CA_CREDIT_THRESHOLD',
    'CA_CREDIT_REDUCTION', 'CA_CREDIT_STEP', 'CA_HAS_SDI_RATE', 'CA_POLICY_V1', 'CA_STEPS_REVIEW',
    'STATE_YEAR', 'STATE_FIRST_YEAR', 'STATE_JOINT', 'STATE_PRIMARY_AGE', 'STATE_SPOUSE_AGE', 'STATE_TAX_INDEX',
    'STATE_INFLATION', 'STATE_FEDERAL_DEDUCTION', 'KS_DEDUCTION', 'KS_EXEMPTION', 'OR_DEDUCTION',
    'MO_PENSION_CAP', 'MO_PENSION_LIMIT', 'MO_DEDUCTION_CAP',
    'BIG', 'T0', 'JUMP', 'NEAR', 'REPRICE', 'REPRICE_ULPS', 'PAYING',
    'SENIOR_PEOPLE', 'SENIOR_AMOUNT', 'SENIOR_PHASEOUT_RATE', 'SENIOR_PHASEOUT_START', 'STATE_EXEMPT_INTEREST',
)
PLACE = {name: index for index, name in enumerate(QUOTE_FACT_FIELDS, 1)}

# The outputs of a plain quote (op 1), in order: the cash quote, the split and the full tax result.
# The outputs of a plain quote (op 1) and of a local quote (op 2), then the four parts of each change;
# the field list itself lives in parity_fields, whose digest the VBA harness holds.
PLAIN_FIELDS = QUOTE_PLAIN_FIELDS
_TAX_RESULT = PLAIN_FIELDS[16:]
LOCAL_FIELDS = QUOTE_LOCAL_FIELDS
CHANGE_FIELDS = QUOTE_CHANGE_FIELDS
FIELD = {name.split('!', 1)[1]: index for index, name in enumerate(QUOTE_FIELDS, 1)}

# Each reason Python gives for refusing a request, by its start, and the status both engines answer.
STATUS: dict[str, int] = {
    'A brokerage sale must lie between zero and the account value.': 1,
    'The state tax needs finite measures.': 2,
    'The state tax needs non-negative distributions and taxable Social Security.': 3,
    'The shared ': 4,
    'Kansas facts must be finite.': 5, 'Oregon facts must be finite.': 5, 'Missouri facts must be finite.': 5,
    'The shared state rows need the household amounts.': 6,
    'A draw above capacity has no account split.': 7,
    'The side is 1 for the piece after the position': 8,
    'The takeover draws must ascend': 9,
    'A product of local values has a term above degree two.': 10,
    'MarketplaceBands: a ratio needs a positive denominator.': 11,
    'MissouriOwnerShare: a ratio needs a positive denominator.': 11,
    'MarketplaceBands: a sloped piece of a moving ratio': 12,
    'MissouriOwnerShare: a sloped piece of a moving ratio': 12,
    'CaliforniaExemptionSteps: the credit steps need': 13,
    'The Missouri schedules need the household amounts.': 14,
    'Owned brokerage is priced in exact decimals': 15,
    # The plain quote of owned brokerage takes only an exact decimal draw; a binary request is refused (design 9.1).
    'An owned brokerage sale requires an exact decimal request.': 15,
    'The Missouri at-par quote is fixed over the whole range': 16,
}
# What only VBA refuses, by code, and why. Python prices these; each such request is counted and named.
VBA_ONLY_STATUSES: dict[int, str] = {
    17: 'a quote no workbook input reaches: the Kansas candidate (KansasTaxInputs) and the dated California '
        'exemption credit; no module under tools builds their facts from a workbook '
        '(test_no_workbook_input_reaches_the_quotes_vba_refuses)',
    18: 'a local root with a slope of zero and a curvature that is not: Python takes the root from the sign of '
        'that zero (copysign), and VBA arithmetic cannot read the sign of a zero without a division by it',
}
STATUS_NAMES: dict[int, str] = {
    1: 'SaleOutOfRange', 2: 'StateNotFinite', 3: 'StateNegative', 4: 'SharedBeforeFirstYear', 5: 'SharedNotFinite',
    6: 'SharedNoHousehold', 7: 'DrawAboveCapacity', 8: 'BadSide', 9: 'TakeoverOrder', 10: 'NeedsReviewCubic',
    11: 'NeedsReviewRatioDenominator', 12: 'NeedsReviewMovingRatio', 13: 'NeedsReviewCaliforniaSteps',
    14: 'NeedsReviewMissouriHousehold', 15: 'NeedsReviewOwned', 16: 'NeedsReviewMissouriAtPar',
    17: 'NotPorted', 18: 'SignedZeroSlope',
}

Key = tuple[int, int, int, int]   # case, change (0 for the request's own fields), request, field


def rule_code(name: str) -> int:
    """Return a rule's code: its 1-based place in ``schedule_rules.RULES``."""
    for index, rule in enumerate(RULES, 1):
        if rule.name == name:
            return index
    raise ValueError(f'The rule {name} is not in the register.')


def vba_rule_name(name: str) -> str:
    """Return the VBA constant that holds a rule's code: ``RULE_`` and the name in capitals and underscores."""
    words = re.sub(r'([a-z])([A-Z])', r'\1_\2', name).replace(' ', '_')
    return 'RULE_' + words.upper()


def status_of(error: Exception) -> int:
    """Return the status code of a reason Python gave; a reason not in ``STATUS`` is a fault, raised again.

    The longest matching start decides, so a reason that starts like a shorter one keeps its own code.
    """
    text = str(error)
    matched = [start for start in STATUS if text.startswith(start)]
    if not matched:
        raise error
    return STATUS[max(matched, key=len)]


@dataclass
class Case:
    """One year's quote facts as Python built them, with its name and the requests asked of it."""

    name: str
    facts: QuoteFacts
    requests: list[tuple[int, bool, int, float]] = field(default_factory=list)
    # Draws asked besides the year's own landmarks: where a constructed year meets the rule it was built for.
    extra: tuple[float, ...] = ()
    # False for a constructed year built for its extra draws alone: even in the standing fixture it is asked as the
    # review fixture asks a year (the first 3 changes up and 2 seeded draws), so it does not repeat a recorded walk.
    walk: bool = True


# Owner amounts for the Missouri owner percent beyond the populations' own: decimal ties that the
# binary amounts miss (0.3 of 60 is half a percent), signs, zero, the clamps, powers of two (whose
# lower neighbour is nearer) and the extremes of the double.
SYNTHETIC_PAIRS: tuple[tuple[float, float], ...] = (
    (0.3, 59.7), (0.5, 99.5), (2.5, 497.5), (0.15, 29.85), (1.005, 98.995), (45.5, 54.5), (0.7, 139.3),
    (0.0, 0.0), (0.0, 5.0), (5.0, 0.0), (-0.0, 0.0), (5.0, -5.0), (-3.0, 1.0), (3.0, -1.0), (-1.0, -3.0),
    (1e-300, 1.0), (5e-324, 1e-323), (2.2250738585072014e-308, 1.0), (1024.0, 1023.0), (2.0 ** 60, 2.0 ** 61),
    (1.7976931348623157e308, 1.0), (123456.78, 9876543.21), (0.1, 0.2), (1e15 + 0.5, 1e15 - 0.5),
    (99.5, 0.5), (0.000001, 0.0001995), (12345.0049999999, 2456789.0),
    # Half-percent ties at 98.5 and 99.5: the doubles' first guess is one short, so the exact steps climb (to 99,
    # or to the clamp at 100); and the owner amounts of the constructed Missouri tie year (MISSOURI_TIE).
    (0.985, 0.015), (0.995, 0.005), (0.0197, 0.0003), (0.00985, 0.00015), (0.00199, 1e-05), (0.000995, 5e-06),
    (11174.142565, 25462.390435),
)
# Doubles for the shortest decimal of EngineDecimal (the text Python's repr gives) beyond powers of two and their
# neighbours: each reaches a branch of the digit generation that those do not all reach (``shortest_branches``).
DIGIT_BRANCHES: tuple[float, ...] = (
    9470215075720612.0, 1.71426734184352e+19, 1.131035184627304e+18, 1.7534727665923228e+16,   # high end, inclusive
    1.2464970969798013e+17, 1.270641371752624e+18, 1.403868096441214e+17, 8.107846114853613e+16,  # low end, inclusive
    1125899906842624.2, 1888868958384401.2, 77426805301910.12, 14388387255134.562,  # last digit tie, even digit
    2251799813685247.8, 1428707080303535.8, 1773269481930.3438, 10172661037431.188,  # last digit tie, odd digit
)


def capture(populations: Sequence[str] = ('households', 'older_plans'),
            pairs: list[tuple[float, float]] | None = None) -> list[Case]:
    """Run each plan of the recorded populations and keep every year quote facts the engine built, in order.

    With ``pairs``, every pair of owner amounts the plain Missouri state tax reads is kept there too.
    """
    import precision_moves as moves

    found: list[Case] = []
    built = funding.quote_facts
    percent = state_schedules._primary_income_percent
    plan = ['']

    def kept(tax: Any, income: Any, cash: Any) -> QuoteFacts:
        """Build the facts as the engine does, and keep them."""
        facts = built(tax, income, cash)
        found.append(Case(f'{plan[0]} {tax.tax_year} #{len(found)}', facts))
        return facts

    def read(agi: tuple[float, ...]) -> int:
        """Round the owner percent as the engine does, and keep the amounts."""
        if pairs is not None:
            pairs.append((float(agi[0]), float(agi[1])))
        return percent(agi)

    with mock.patch.object(funding, 'quote_facts', kept), mock.patch.object(state_schedules, '_primary_income_percent', read):
        for population in populations:
            for name in moves.names(population):
                plan[0] = f'{population}/{name}'
                moves.computed(population, name)
    return found


def write_percents(out: Path, pairs: Sequence[tuple[float, float]]) -> int:
    """Write each distinct pair of owner amounts and Python's owner percent; return how many."""
    distinct = list(dict.fromkeys((a.hex(), b.hex()) for a, b in (*SYNTHETIC_PAIRS, *pairs)))
    with (out / 'percents.txt').open('w', encoding='ascii', newline='\n') as handle, \
            (out / 'percents_expected.txt').open('w', encoding='ascii', newline='\n') as answers:
        for number, (a, b) in enumerate(distinct, 1):
            owner, spouse = float.fromhex(a), float.fromhex(b)
            handle.write(f'{encode(owner)} {encode(spouse)}\n')
            answers.write(f'{number} {missouri_tax._primary_income_percent((owner, spouse))}\n')
    return len(distinct)


def _parts(x: float) -> tuple[int, int]:
    """A double above zero as m x 2^e with m a whole number below 2^53, as EngineDecimal.Shortest scales it."""
    fraction, exponent = math.frexp(x)
    m, e = int(fraction * 2 ** 53), exponent - 53
    if e < -1074:
        m, e = m >> (-1074 - e), -1074
    return m, e


def shortest_branches(x: float) -> tuple[int, int, frozenset[str]]:
    """Mirror EngineDecimal.Shortest in whole numbers: the digits, the power of ten of the last one, and the branches
    the digit generation took (``low-inclusive``, ``high-inclusive``, ``tie-even``, ``tie-odd``).

    The digits and power equal ``python_digits`` for every double the tests give it; the branches
    show that ``digit_values`` reaches each one.
    """
    m, e = _parts(x)
    even = m % 2 == 0
    if e >= 0:
        r, s_, mp, mm = (m * 2 ** (e + 1), 2, 2 ** e, 2 ** e) if m != 2 ** 52 else (m * 2 ** (e + 2), 4, 2 ** (e + 1), 2 ** e)
    elif e == -1074 or m != 2 ** 52:
        r, s_, mp, mm = m * 2, 2 ** (1 - e), 1, 1
    else:
        r, s_, mp, mm = m * 4, 2 ** (2 - e), 2, 1
    k = 0
    while r + mp > s_ or (even and r + mp == s_):
        s_, k = s_ * 10, k + 1
    while not ((r + mp) * 10 > s_ or (even and (r + mp) * 10 == s_)):
        r, mp, mm, k = r * 10, mp * 10, mm * 10, k - 1
    digits, n, taken = 0, 0, set()
    while True:
        r, mp, mm = r * 10, mp * 10, mm * 10
        digit, r = divmod(r, s_)
        n += 1
        low = r < mm or (even and r == mm)
        high = r + mp > s_ or (even and r + mp == s_)
        taken |= {'low-inclusive'} if even and r == mm else set()
        taken |= {'high-inclusive'} if even and r + mp == s_ else set()
        if low and high:
            if 2 * r == s_:
                taken.add('tie-odd' if digit % 2 else 'tie-even')
            if 2 * r > s_ or (2 * r == s_ and digit % 2):
                digit += 1
        elif high:
            digit += 1
        digits = digits * 10 + digit
        if low or high:
            return digits, k - n, frozenset(taken)


def python_digits(x: float) -> tuple[int, int]:
    """The digits and the power of ten of the last digit of ``repr(x)``, trailing zeros dropped."""
    sign, places, exponent = Decimal(repr(x)).as_tuple()
    digits = int(''.join(map(str, places)))
    assert isinstance(exponent, int) and not sign
    while digits and digits % 10 == 0:
        digits, exponent = digits // 10, exponent + 1
    return digits, exponent


# The powers of two whose shortest decimals the digits check asks, with the doubles either side of each: the
# subnormal and normal edges, every exponent from -64 to 64, every 50th beyond, and the top of the range. VBA's
# whole-number arithmetic takes time in the length of the number, so the far exponents are sampled.
DIGIT_POWERS: tuple[int, ...] = tuple(sorted({*range(-1074, -1069), -1023, -1022, -1021, *range(-1000, 1001, 50),
                                              *range(-64, 65), *range(1020, 1024)}))


def digit_values(seed: int = 2026) -> list[float]:
    """The doubles whose shortest decimal VBA must give as Python's repr does, each once.

    The powers of two in ``DIGIT_POWERS`` and the double either side of each (a mantissa
    boundary), ``DIGIT_BRANCHES``, the largest double, 50 seeded subnormals, 100 seeded doubles over the whole
    range and 100 from 1e-6 to 1e15, and the whole numbers and thousandths from 1 to 99.
    """
    picker = random.Random(seed)
    powers = [math.ldexp(1.0, k) for k in DIGIT_POWERS]
    values = [*powers, *(math.nextafter(x, math.inf) for x in powers), *(math.nextafter(x, 0.0) for x in powers),
              *DIGIT_BRANCHES, sys.float_info.max, *(math.ldexp(float(picker.getrandbits(52) or 1), -1074) for _ in range(50)),
              *(struct.unpack('<d', struct.pack('<Q', picker.getrandbits(63)))[0] for _ in range(100)),
              *(10.0 ** picker.uniform(-6.0, 15.0) for _ in range(100)),
              *(float(k) for k in range(1, 100)), *(k / 1000 for k in range(1, 100))]
    found = [x for x in values if x > 0 and math.isfinite(x)]
    return [float.fromhex(h) for h in dict.fromkeys(x.hex() for x in found)]


def write_digits(out: Path, values: Sequence[float]) -> int:
    """Write the doubles and Python's shortest decimal of each (digits and power); return how many."""
    with (out / 'digits.txt').open('w', encoding='ascii', newline='\n') as handle, \
            (out / 'digits_expected.txt').open('w', encoding='ascii', newline='\n') as answers:
        for number, x in enumerate(values, 1):
            digits, power = python_digits(x)
            handle.write(f'{encode(x)}\n')
            answers.write(f'{number} {digits} {power}\n')
    return len(values)


def compare_digits(folder: Path) -> tuple[int, list[str]]:
    """Compare VBA's shortest decimals with Python's; return how many were compared and each that differs."""
    expected = (folder / 'digits_expected.txt').read_text(encoding='ascii').splitlines()
    path = folder / 'digits_actual.txt'
    actual = path.read_text(encoding='ascii').splitlines() if path.exists() else []
    values = (folder / 'digits.txt').read_text(encoding='ascii').splitlines()
    differing = [f'value {decode(values[k].split()).hex()}: Python {line}, VBA {actual[k] if k < len(actual) else "missing"}'
                 for k, line in enumerate(expected) if k >= len(actual) or actual[k] != line]
    differing += [f'extra line {line}' for line in actual[len(expected):]]
    return len(expected), differing


def compare_percents(folder: Path) -> tuple[int, list[str]]:
    """Compare VBA's owner percents with Python's; return how many were compared and each that differs."""
    expected = (folder / 'percents_expected.txt').read_text(encoding='ascii').splitlines()
    actual = (folder / 'percents_actual.txt').read_text(encoding='ascii').splitlines()
    pairs = (folder / 'percents.txt').read_text(encoding='ascii').splitlines()
    differing = [f'pair {pairs[k]}: Python {line.split()[1]}, VBA {actual[k].split()[1] if k < len(actual) else "missing"}'
                 for k, line in enumerate(expected) if k >= len(actual) or actual[k] != line]
    differing += [f'extra line {line}' for line in actual[len(expected):]]
    return len(expected), differing


def state_kind(facts: QuoteFacts) -> int:
    """Return the state kind of a year: none, the four ported states, or a quote VBA does not port."""
    state, income = facts.tax.state, facts.income
    if isinstance(income, KansasTaxInputs) or isinstance(state, KansasQuote):
        return STATE_NOT_PORTED
    if isinstance(state, NoStateIncomeTax):
        return STATE_NONE
    if isinstance(state, CaliforniaQuote):
        return STATE_NOT_PORTED if state.exemption is not None else STATE_CALIFORNIA
    if isinstance(state, SharedStateQuote):
        return {KANSAS_SHARED_POLICY: STATE_KANSAS, OREGON_SHARED_POLICY: STATE_OREGON,
                MISSOURI_POLICY: STATE_MISSOURI}[state.policy]
    raise ValueError(f'No state kind for {type(state).__name__}.')


def _first_year(state: SharedStateQuote) -> int:
    """Return the first year a shared quote prices (``state_schedules._FIRST_YEARS``)."""
    return state_schedules._FIRST_YEARS[state.policy][1]


def _schedule_rows(sch: Schedule | ForecastCredit) -> list[float]:
    """Write one schedule: rule code, knot count, knots, values, slopes, owners, then the anchors if any."""
    if isinstance(sch, ForecastCredit):
        if sch.count <= DENSE_CREDIT_STEPS:
            raise ValueError('A small California forecast must use the dense wire format.')
        return [float(rule_code(sch.rule)), -1., float(sch.count), sch.threshold, sch.interval,
                sch.credit, sch.reduction, float(sch.claimants)]
    count = len(sch.knots)
    rows = [float(rule_code(sch.rule)), float(count), *sch.knots, *(a for a, _ in sch.pieces),
            *(b for _, b in sch.pieces), *(float(OWNER_CODES[owner]) for owner in sch.inclusive)]
    if sch.anchors is None:
        return [*rows, 0.0]
    return [*rows, 1.0, *sch.anchors]


def _brackets(chart: Any) -> list[float]:
    """Write one bracket chart: its band count, floors, rates and bases."""
    return [float(len(chart.floors)), *chart.floors, *chart.rates, *chart.bases]


def flatten(facts: QuoteFacts) -> list[float]:
    """Write one year's quote facts as the vector VBA reads: the fixed places, then the tables."""
    tax, income, cash, state = facts.tax, facts.income, facts.cash, facts.tax.state
    place = dict.fromkeys(QUOTE_FACT_FIELDS, 0.0)
    kind = state_kind(facts)
    place.update(STATE_KIND=kind, OWNED=float(facts.ownership is not None),
                 MISSOURI_AT_PAR=float(facts.missouri_quote is not None or cash.missouri_at_par is not None))
    place.update(FEDERAL_DEDUCTION=tax.federal_deduction, LOSS_LIMIT=tax.loss_limit, SS_LOW=tax._ss_low,
                 SS_HIGH=tax._ss_high, SS_LOW_RATE=tax._ss_low_rate, SS_HIGH_RATE=tax._ss_high_rate,
                 NIIT_RATE=tax._niit_rate, NIIT_THRESHOLD=tax._niit_threshold, AMT_EXEMPTION=tax._amt_exemption,
                 AMT_PHASEOUT=tax._amt_phaseout, AMT_PHASEOUT_RATE=tax._amt_phaseout_rate,
                 AMT_THRESHOLD=tax._amt_threshold, AMT_RATE=tax._amt_rate, AMT_UPPER_RATE=tax._amt_upper_rate)
    if len(tax._aca_bands) != 6:
        raise ValueError('The quote fixture writes six Marketplace bands.')
    for band, values in enumerate(tax._aca_bands, 1):
        for part, value in zip(('START', 'END', 'LOW', 'HIGH'), values, strict=True):
            place[f'ACA_{band}_{part}'] = value
    place.update(ORDINARY_INCOME=income.ordinary_income, QUALIFIED_DIVIDENDS=income.qualified_dividends,
                 INVESTMENT_INTEREST=income.investment_interest, TAX_EXEMPT_INTEREST=income.tax_exempt_interest,
                 SOCIAL_SECURITY=income.social_security, HSA_CONTRIBUTION=income.hsa_contribution,
                 PAYROLL_TAX=income.payroll_tax, SDI=income.sdi, OPENING_FEDERAL_LOSS=income.opening_federal_loss,
                 OPENING_CA_LOSS=income.opening_ca_loss, STATE_EXEMPT_INTEREST=income.state_exempt_interest)
    household = income.household
    if household is not None:
        place.update(HAS_HOUSEHOLD=1.0, HH_PRIMARY_BENEFIT_SHARE=household.primary_benefit_share, HH_PRIMARY_WAGES=household.primary_wages,
                     HH_PRIMARY_DEFERRAL=household.primary_deferral, HH_PRIMARY_HSA=household.primary_hsa,
                     HH_OTHER_INCOME=household.other_income, HH_ACCOUNT_OWNER=float(household.account_owner),
                     HH_ACTUAL=household.marketplace[0], HH_BENCHMARK=household.marketplace[1],
                     HH_FPL=household.marketplace[2])
    place.update(CASH_INCOME=float(cash.cash_income), REQUIRED_SPENDING=float(cash.required_spending),
                 HSA_PAID=float(cash.hsa_paid), OPENING_TAX_PAYABLE=float(cash.opening_tax_payable),
                 TAXABLE_AVAILABLE=cash.taxable_available, TRADITIONAL_AVAILABLE=cash.traditional_available,
                 ROTH_AVAILABLE=cash.roth_available, MANDATORY=cash.mandatory, HEADROOM=cash.headroom,
                 OPENING_TRADITIONAL=cash.opening_traditional, BASIS_RATIO=cash.basis_ratio,
                 REQUESTED_CONVERSION=cash.requested_conversion, ORDER=float(cash.order),
                 CONVERSION_ALLOWED=float(cash.conversion_allowed), ACA_ACTUAL=cash.aca_actual,
                 ACA_BENCHMARK=cash.aca_benchmark, ACA_FPL=cash.aca_fpl)
    if cash.opening_brokerage_basis is not None:
        place.update(HAS_OPENING_BASIS=1.0, OPENING_BROKERAGE_BASIS=cash.opening_brokerage_basis)
    schedules: tuple[Schedule | ForecastCredit, ...] = ()
    if kind == STATE_CALIFORNIA:
        place.update(CA_DEDUCTION=state.deduction, CA_SURTAX_THRESHOLD=state.surtax_threshold,
                     CA_SURTAX_RATE=state.surtax_rate, CA_CREDIT=state.credit, CA_CREDIT_COUNT=float(state.credit_count),
                     CA_CREDIT_THRESHOLD=state.credit_threshold, CA_CREDIT_REDUCTION=state.credit_reduction,
                     CA_CREDIT_STEP=state.credit_step, CA_HAS_SDI_RATE=float(state.sdi_rate is not None),
                     CA_POLICY_V1=float(state.policy == CALIFORNIA_POLICY_V1))
        try:
            schedules = state_schedules.california_schedules(state)
        except NeedsReview:
            place['CA_STEPS_REVIEW'] = 1.0
            schedules = (state_schedules._california_chart(state),)
    elif kind in (STATE_KANSAS, STATE_OREGON, STATE_MISSOURI):
        aged65 = int(state.primary_age >= 65) + int(state.joint and state.spouse_age >= 65)
        amounts = KANSAS_JOINT_AMOUNTS if state.joint else KANSAS_SINGLE_AMOUNTS
        place.update(STATE_YEAR=float(state.year), STATE_FIRST_YEAR=float(_first_year(state)),
                     STATE_JOINT=float(state.joint), STATE_PRIMARY_AGE=float(state.primary_age),
                     STATE_SPOUSE_AGE=float(state.spouse_age), STATE_TAX_INDEX=state.tax_index,
                     STATE_INFLATION=state.inflation, STATE_FEDERAL_DEDUCTION=state.federal_deduction,
                     KS_DEDUCTION=amounts.standard_deduction + amounts.age_addition * aged65,
                     KS_EXEMPTION=float(amounts.personal_exemption),
                     MO_PENSION_CAP=float(state_schedules._PRIVATE_PENSION_CAP),
                     MO_PENSION_LIMIT=float(state_schedules._PRIVATE_PENSION_COMBINED_LIMIT if state.joint
                                            else state_schedules._PRIVATE_PENSION_SINGLE_LIMIT),
                     MO_DEDUCTION_CAP=float(missouri_tax._federal_deduction_parameters(0, state.joint)[1]))
        if kind == STATE_OREGON:
            place['OR_DEDUCTION'] = state_schedules._oregon_deduction(state)
        schedules = state_schedules.year_schedules(tax)
    place.update(BIG=BIG, T0=T0, JUMP=JUMP, NEAR=NEAR, REPRICE=REPRICE, REPRICE_ULPS=float(REPRICE_ULPS), PAYING=PAYING)
    place.update(SENIOR_PEOPLE=float(tax.senior.people), SENIOR_AMOUNT=tax.senior.amount,
                 SENIOR_PHASEOUT_RATE=tax.senior.rate, SENIOR_PHASEOUT_START=tax.senior.start)
    vector = [float(place[name]) for name in QUOTE_FACT_FIELDS]
    vector += _brackets(tax._ordinary) + _brackets(tax._gains)
    vector.append(float(len(schedules)))
    for sch in schedules:
        vector += _schedule_rows(sch)
    return vector


def _walk(facts: QuoteFacts, convert: bool, side: int, steps: int) -> list[float]:
    """Return the rule changes met walking from the mandatory amount up (side 1) or from capacity down (side -1).

    Each step asks Python's local quote for the nearest change on that side and moves there; the
    walk stops at the end of the draw range, after ``steps`` changes, or at a refused request.
    """
    a = facts.allocation
    found: list[float] = []
    position = float(a.mandatory) if side == 1 else float(a.capacity)
    for _ in range(steps):
        try:
            local = local_quote(facts, position, convert, side)
        except ValueError:
            break
        moved = position + side * local.distance
        if local.distance >= BIG or moved == position or not 0 <= moved <= a.capacity:
            break
        position = moved
        found.append(position)
    return found


def requests(facts: QuoteFacts, seed: int, *, thorough: bool = False,
             extra: Sequence[float] = ()) -> list[tuple[int, bool, int, float]]:
    """Return the requests asked of one year, for each conversion choice.

    Each landmark draw asks the plain quote and the local quote on both sides: zero, the
    mandatory amount, capacity and the account edges; ``extra``; seeded draws and the whole
    dollar below the last; one dollar above capacity. The walked rule changes are asked the
    same way, and the draws one unit in the last place and T0 either side of each ask the
    local quote on the side that faces the change. A ``thorough`` year (the standing fixture)
    walks every change Python reports on both sides (design section 5), asks the local quote
    both ways at the midpoint between changes and takes 10 seeded draws; otherwise it walks
    the first 3 changes up and takes 2 seeded draws.
    """
    a = facts.allocation
    picker = random.Random(seed)
    ordered: list[tuple[int, bool, int, float]] = []
    for convert in (False, True) if facts.conversion else (False,):
        knots = sorted(set(_walk(facts, convert, 1, 400 if thorough else 3)
                           + (_walk(facts, convert, -1, 400) if thorough else [])))
        points = [0.0, a.mandatory, a.capacity, a.broker_low, a.broker_high, a.traditional_high, *extra, *knots]
        points += [a.mandatory + (a.capacity - a.mandatory) * picker.random() for _ in range(10 if thorough else 2)]
        points += [float(math.floor(points[-1])), a.capacity + 1.0]
        facing = [(draw, 1) for knot in knots for draw in (math.nextafter(knot, -math.inf), knot - T0)]
        facing += [(draw, -1) for knot in knots for draw in (math.nextafter(knot, math.inf), knot + T0)]
        if thorough:
            middles = [(low + high) / 2 for low, high in zip(knots, knots[1:])]
            facing += [(draw, side) for draw in middles for side in (1, -1)]
        seen: set[tuple[str, int]] = set()
        for point in map(float, points):
            if (point.hex(), 0) in seen or not math.isfinite(point):
                continue
            seen.add((point.hex(), 0))
            ordered += [(OP_PLAIN, convert, 1, point), (OP_LOCAL, convert, 1, point), (OP_LOCAL, convert, -1, point)]
            seen |= {(point.hex(), 1), (point.hex(), -1)}
        for point, side in facing:
            if (point.hex(), side) in seen or not math.isfinite(point):
                continue
            seen.add((point.hex(), side))
            ordered.append((OP_LOCAL, convert, side, point))
    # One request on a side that is neither 1 nor -1, which both engines refuse.
    ordered.append((OP_LOCAL, False, 0, float(a.mandatory)))
    return ordered


def expected_answer(facts: QuoteFacts, op: int, convert: bool, side: int, draw: float) -> tuple[int, list[float], list[tuple[float, int, int, int]]]:
    """Return Python's answer to one request: status, the field values in order and the changes."""
    try:
        if op == OP_PLAIN:
            cash = quote_cash(facts, draw, convert)
            full = quote(facts, draw, convert)
            tax = full.tax
            values = [cash.margin, cash.pre_tax_margin, cash.tax, cash.premium_credit, cash.marketplace_magi,
                      cash.federal_agi, full.taxable_draw, full.traditional_draw, full.roth_draw, full.conversion,
                      full.realized_gain, full.interest, full.dividends,
                      0.0 if full.basis_sold is None else full.basis_sold, full.cash.margin, full.premium_credit,
                      *(getattr(tax, name) for name in _TAX_RESULT)]
            return 0, [float(value) for value in values], []
        local = local_quote(facts, draw, convert, side)
        changes = [(change.distance, rule_code(change.rule), int(change.jump), OWNER_CODES[change.owner])
                   for change in local.changes]
        return 0, [local.value, *local.piece, local.distance, float(local.quadratic), float(len(changes)),
                   self_check(facts, draw, convert, side, local)], changes
    except ValueError as error:
        return status_of(error), [], []


def self_check(facts: QuoteFacts, pos: float, convert: bool, side: int, local: Any) -> float:
    """Python's verdict on a local quote, as VBA's own self-check (I3) reaches it: 0 when it holds, 1 when not.

    As ``funding_direct`` checks a prediction (``predicted`` and ``check``): halfway to the
    nearest change, when that is more than twice the year's check threshold
    (``reprice_threshold(year_scale(facts))``, which ``funding_direct`` also takes as its near
    distance) away and the plain quote prices there, the piece's prediction must be within the
    threshold of the plain margin.
    """
    threshold = reprice_threshold(year_scale(facts))
    if local.distance >= BIG or local.distance <= 2 * threshold:
        return 0.0
    v, s, q = local.piece
    t = side * (local.distance * 0.5)
    predicted = v + s * t + q * t * t
    try:
        margin = quote_cash(facts, pos + t, convert).margin
    except ValueError:
        return 0.0
    return 1.0 if abs(margin - predicted) > threshold else 0.0


def answer_rows(case: int, request: int, op: int, answer: tuple[int, list[float], list[tuple[float, int, int, int]]]) -> dict[Key, float]:
    """Return the ledger rows of one answer, keyed as the VBA harness writes them."""
    status, values, changes = answer
    rows: dict[Key, float] = {(case, 0, request, FIELD['status']): float(status)}
    names = PLAIN_FIELDS if op == OP_PLAIN else LOCAL_FIELDS
    for name, value in zip(names, values, strict=False):
        rows[(case, 0, request, FIELD[name])] = value
    for number, change in enumerate(changes, 1):
        for name, value in zip(CHANGE_FIELDS, change, strict=True):
            rows[(case, number, request, FIELD[name])] = float(value)
    return rows


def tools_tree() -> str:
    """Return the git tree hash of ``tools`` in the working tree's index, with uncommitted changes refused."""
    dirty = subprocess.run(['git', 'status', '--porcelain', '--', 'tools'], cwd=ROOT, capture_output=True, text=True,
                           check=True).stdout.strip()
    tree = subprocess.run(['git', 'rev-parse', 'HEAD:tools'], cwd=ROOT, capture_output=True, text=True,
                          check=True).stdout.strip()
    return tree + ('+uncommitted' if dirty else '')


def calculation_tools(listing: str | None = None) -> str:
    """Return one digest of every tracked ``tools`` file but the approval registry.

    The release commit adds one line to ``release_workbook.py`` and no code after the build, so a pin of this
    digest holds from the build to the activation. ``tools_tree`` moves with that line.
    """
    if listing is None:
        listing = subprocess.run(['git', 'ls-tree', '-r', 'HEAD:tools'], cwd=ROOT, capture_output=True, text=True,
                                 check=True).stdout
    kept = [line for line in listing.splitlines() if line.split('\t')[1] != 'release_workbook.py']
    if len(kept) != len(listing.splitlines()) - 1:
        raise ValueError('Expected one approval registry among the tools.')
    return hashlib.sha256('\n'.join(kept).encode()).hexdigest()


def check_tree(manifest: Mapping[str, str]) -> None:
    """Refuse a fixture whose expected answers came from another ``tools`` tree than the one checked out (I9)."""
    here = tools_tree()
    if manifest.get('tools_tree') != here:
        raise ValueError(f'The quote fixture was written from tools tree {manifest.get("tools_tree")}, '
                         f'not this one ({here}): export it again.')


def write_fixture(out: Path, cases: Sequence[Case], pairs: Sequence[tuple[float, float]] = (),
                  digits: Sequence[float] = (), *, years: Sequence[int] = ()) -> dict[str, int]:
    """Write the cases, their requests, Python's answers, the owner percents and the shortest-decimal values into
    ``out``; return the counts. With ``years`` (the chained leg) each case line also names the case's calendar year,
    whose facts and policy VBA builds itself."""

    out.mkdir(parents=True, exist_ok=True)
    expected: dict[Key, float] = {}
    counts = {'cases': len(cases), 'requests': 0, 'values': 0, 'refused': 0, 'percents': 0, 'digits': 0}
    with (out / 'cases.txt').open('w', encoding='ascii', newline='\n') as handle:
        for number, case in enumerate(cases, 1):
            vector = flatten(case.facts)
            handle.write(f'case {number} {len(vector)}' + (f' {years[number - 1]}' if years else '') + '\n')
            handle.writelines(f'{encode(value)}\n' for value in vector)
            handle.write(f'requests {len(case.requests)}\n')
            for index, (op, convert, side, draw) in enumerate(case.requests, 1):
                handle.write(f'{op} {int(convert)} {side} {encode(draw)}\n')
                answer = expected_answer(case.facts, op, convert, side, draw)
                counts['refused'] += answer[0] != 0
                expected.update(answer_rows(number, index, op, answer))
            counts['requests'] += len(case.requests)
    counts['values'] = len(expected)
    # The owner percents (the synthetic pairs and those given) and the shortest decimals go only into a fixture given
    # pairs or values: the decimal fixture, kept apart so the quote cases run without them.
    counts['percents'] = write_percents(out, pairs) if pairs else 0
    counts['digits'] = write_digits(out, digits) if digits else 0
    with (out / 'expected.txt').open('w', encoding='ascii', newline='\n') as handle:
        handle.writelines(f'{key[0]} {key[1]} {key[2]} {key[3]} {encode(value)}\n' for key, value in sorted(expected.items()))
    (out / 'names.txt').write_text(''.join(f'{case.name}\n' for case in cases), encoding='ascii')
    manifest = {'schema': str(SCHEMA), 'mode': MODE, 'fields_digest': fields_digest(QUOTE_FIELDS),
                'tools_tree': tools_tree(), **{f'count_{name}': str(value) for name, value in counts.items()}}
    (out / 'manifest.txt').write_text(''.join(f'{name} {value}\n' for name, value in manifest.items()), encoding='ascii')
    return counts


def outputs_digest(folder: Path) -> str:
    """The SHA-256 of a written fixture's Python outputs: every year's facts, the requests, the answers and the names.

    The manifest is left out: it names the ``tools`` tree, which a change to the VBA alone moves.
    """
    digest = hashlib.sha256()
    for name in ('names.txt', 'cases.txt', 'expected.txt'):
        digest.update(name.encode('ascii') + b'\n' + (folder / name).read_bytes())
    return digest.hexdigest()


def read_manifest(folder: Path) -> dict[str, str]:
    """Read a fixture's manifest as names and texts."""
    rows = (line.split(' ', 1) for line in (folder / 'manifest.txt').read_text(encoding='ascii').splitlines() if line)
    return {name: value for name, value in rows}


def read_rows(path: Path) -> tuple[dict[Key, float], list[Key]]:
    """Read a ledger file of quote answers; return its values and every key met more than once."""
    rows: dict[Key, float] = {}
    repeated: list[Key] = []
    for line in path.read_text(encoding='ascii').splitlines():
        tokens = line.split()
        if not tokens:
            continue
        if len(tokens) != 8:
            raise ValueError(f'{path.name}: a line holds {len(tokens)} tokens, not 8.')
        key = (int(tokens[0]), int(tokens[1]), int(tokens[2]), int(tokens[3]))
        if not 1 <= key[3] <= len(QUOTE_FIELDS):
            raise ValueError(f'{path.name}: field {key[3]} is not in the quote field list.')
        if key in rows:
            repeated.append(key)
        rows[key] = decode(tokens[4:])
    return rows, repeated


@dataclass
class QuoteReport:
    """What one comparison of VBA's answers with Python's found."""

    compared: int = 0
    differing: list[str] = field(default_factory=list)
    missing: list[str] = field(default_factory=list)
    extra: list[str] = field(default_factory=list)
    repeated: list[str] = field(default_factory=list)
    vba_only: dict[int, list[str]] = field(default_factory=dict)
    statuses: dict[str, int] = field(default_factory=dict)
    percents: int = 0
    percents_differing: list[str] = field(default_factory=list)
    digits: int = 0
    digits_differing: list[str] = field(default_factory=list)
    self_check_failed: list[str] = field(default_factory=list)
    asked_again: int = 0
    again_differing: list[str] = field(default_factory=list)
    pure: int = 0
    impure: list[str] = field(default_factory=list)

    @property
    def exact(self) -> bool:
        """True only when values were compared and none differs, is missing, extra or repeated, every repeated
        request gave its first answer again and every case left its facts and schedules as loaded (I6)."""
        return self.compared > 0 and not (self.differing or self.missing or self.extra or self.repeated
                                          or self.percents_differing or self.digits_differing
                                          or self.again_differing or self.impure)


def key_name(key: Key, names: Sequence[str]) -> str:
    """Name a key: the case's plan and year, the request, the change and the field."""
    case = names[key[0] - 1] if 0 < key[0] <= len(names) else f'case {key[0]}'
    change = f' change {key[1]}' if key[1] else ''
    return f'{case} request {key[2]}{change} {QUOTE_FIELDS[key[3] - 1]}'


def compare(folder: Path) -> QuoteReport:
    """Compare VBA's ``actual.txt`` with Python's ``expected.txt`` by hex, request by request.

    A request VBA refuses with a status in ``VBA_ONLY_STATUSES`` while Python answers it is
    counted there by name and its other values are not compared; every other difference,
    missing, extra or repeated value is named.
    """
    manifest = read_manifest(folder)
    if manifest.get('mode') != MODE:
        raise ValueError(f'The fixture is for mode {manifest.get("mode")}, not {MODE}.')
    names = (folder / 'names.txt').read_text(encoding='ascii').splitlines()
    expected, repeated_expected = read_rows(folder / 'expected.txt')
    actual, repeated_actual = read_rows(folder / 'actual.txt')
    report = QuoteReport()
    report.repeated = [key_name(key, names) for key in (*repeated_expected, *repeated_actual)]
    status_field = FIELD['status']
    excused: set[tuple[int, int]] = set()
    for key, value in actual.items():
        if key[3] == status_field and int(value) in VBA_ONLY_STATUSES and expected.get(key) == 0.0:
            excused.add((key[0], key[2]))
            report.vba_only.setdefault(int(value), []).append(key_name(key, names))
    for key, value in expected.items():
        if key[3] == status_field:
            label = STATUS_NAMES.get(int(value), 'answered') if value else 'answered'
            report.statuses[label] = report.statuses.get(label, 0) + 1
        if (key[0], key[2]) in excused:
            continue
        if key not in actual:
            report.missing.append(key_name(key, names))
            continue
        report.compared += 1
        if actual[key].hex() != value.hex():
            report.differing.append(f'{key_name(key, names)}: Python {value.hex()}, VBA {actual[key].hex()}')
    report.extra = [key_name(key, names) for key in actual if key not in expected and (key[0], key[2]) not in excused]
    check_field = FIELD['self_check']
    report.self_check_failed = [key_name(key, names) for key, value in expected.items()
                                if key[3] == check_field and value != 0.0]
    again, _ = read_rows(folder / 'again.txt') if (folder / 'again.txt').exists() else ({}, [])
    report.asked_again = len({(key[0], key[2]) for key in again})
    report.again_differing = [key_name(key, names) for key, value in again.items()
                              if key not in actual or actual[key].hex() != value.hex()]
    purity = (folder / 'purity.txt').read_text(encoding='ascii').split() if (folder / 'purity.txt').exists() else []
    verdicts = dict(zip(purity[0::2], purity[1::2]))
    report.pure = sum(value == '1' for value in verdicts.values())
    report.impure = [names[int(case) - 1] for case, value in verdicts.items() if value != '1']
    report.impure += [f'{name}: no purity line' for number, name in enumerate(names, 1) if str(number) not in verdicts]
    if int(manifest.get('count_percents', '0')):
        report.percents, report.percents_differing = compare_percents(folder)
    if int(manifest.get('count_digits', '0')):
        report.digits, report.digits_differing = compare_digits(folder)
    return report


def select(cases: Sequence[Case], *, every: int = 10) -> list[Case]:
    """Choose the cases of the standing fixture: each plan's first two years, every tenth year, and every year
    with a premium credit, a conversion, a brokerage sale range or a state that charges income tax in its first years."""
    chosen: list[Case] = []
    by_plan: dict[str, int] = {}
    for case in cases:
        plan = case.name.split(' ', 1)[0]
        year = by_plan.get(plan, 0)
        by_plan[plan] = year + 1
        facts = case.facts
        if year < 2 or year % every == 0 or facts.marketplace or facts.conversion:
            chosen.append(case)
    return chosen


def standing(cases: Sequence[Case]) -> list[Case]:
    """Choose the small fixture of the standing test: the first year of each state kind with and without a
    premium credit and a conversion."""
    chosen: list[Case] = []
    seen: set[tuple[int, bool, bool]] = set()
    for case in cases:
        key = (state_kind(case.facts), case.facts.marketplace, case.facts.conversion)
        if key not in seen:
            seen.add(key)
            chosen.append(case)
    return chosen


def _key(x: float) -> int:
    """The order of a double that is not negative, as a whole number: the next double up is one more."""
    return struct.unpack('<q', struct.pack('<d', x))[0]


def _double(key: int) -> float:
    """The double of an order ``_key`` gave."""
    return struct.unpack('<d', struct.pack('<q', key))[0]


def crossing(measure: Callable[[float], float], target: float, low: float, high: float) -> list[float]:
    """Return the draws where a measure that does not fall with the draw meets ``target``: the last draw below it
    and the first at or above it, found by halving the doubles between ``low`` and ``high``; none if it is not met."""
    if not 0 <= low < high or measure(low) >= target or measure(high) < target:
        return []
    below, above = _key(low), _key(high)
    while above - below > 1:
        middle = (below + above) // 2
        if measure(_double(middle)) >= target:
            above = middle
        else:
            below = middle
    return [_double(below), _double(above)]


def _measure(facts: QuoteFacts, name: str) -> Callable[[float], float]:
    """A plain-quote measure of a year as a function of the draw: a field of ``quote_cash`` (no conversion)."""
    return lambda draw: float(getattr(quote_cash(facts, draw, False), name))


def _cases_of(cases: Sequence[Case], kind: int, name: str = '') -> Case | None:
    """The first recorded year of a state kind whose name starts with ``name``."""
    return next((case for case in cases if state_kind(case.facts) == kind and case.name.startswith(name)), None)


def _year(case: Case, label: str, *, income: dict[str, Any] | None = None, household: dict[str, Any] | None = None,
          cash: dict[str, Any] | None = None, tax: dict[str, Any] | None = None, state: dict[str, Any] | None = None,
          marketplace: bool | None = None, conversion: bool | None = None) -> Case:
    """A year built from a recorded one with the named facts changed; the account split follows the cash."""
    facts = case.facts
    held = facts.income.household
    if household is not None and held is not None:
        held = replace(held, **household)
    new_income = replace(facts.income, **{**(income or {}), 'household': held if household is not None
                                          else (income or {}).get('household', facts.income.household)})
    new_cash = replace(facts.cash, **(cash or {}))
    new_tax = facts.tax
    if state:
        new_tax = replace(new_tax, state=replace(new_tax.state, **state))
    if tax:
        new_tax = replace(new_tax, **tax)
    made = replace(facts, income=new_income, cash=new_cash, tax=new_tax, allocation=allocation_facts(new_cash),
                   marketplace=facts.marketplace if marketplace is None else marketplace,
                   conversion=facts.conversion if conversion is None else conversion)
    return Case(f'constructed/{label} {case.name}', made)


def _marketplace(case: Case, label: str, actual: float, fpl: float) -> Case:
    """A Marketplace year with another actual premium and poverty line, in the cash facts and the household's."""
    cash = {'aca_actual': actual, 'aca_fpl': fpl}
    held = case.facts.income.household
    if held is None:
        return _year(case, label, cash=cash)
    return _year(case, label, cash=cash, household={'marketplace': (actual, held.marketplace[1], fpl)})


# Missouri owner amounts at a decimal half-percent tie that the binary amounts miss: 100 x 11174.142565 / 36636.533
# is 30.5 exactly, so the return's percent is 31; the doubles give 30.4999..., so binary rounding gives 30. At this
# AGI the owners' taxable amounts fall in different brackets, so the one percent moved changes the state tax.
MISSOURI_TIE = (11174.142565, 36636.533)
# A brokerage value and the loss of selling it all.
NO_INCOME = (0.6066080896968034, 0.11741800843754203)
# Two rule changes this far apart: within NEAR (reported together) and beyond it (reported alone).
NEAR_GAPS = (0.5e-7, 1.5e-7)
# A step in the Marketplace applicable percentage between JUMP and 1000 x JUMP.
SMALL_STEP = 1e-5


def constructed(cases: Sequence[Case]) -> list[Case]:
    """Return years built from recorded ones to reach what no recorded year reaches.

    Each copies the first recorded year of its kind and changes the named facts (design
    section 5, constructed boundary households):

    - the refusals: takeover draws that do not ascend, a Missouri or Oregon year without its
      household amounts, a shared year before its schedule's first year, and a California v2
      year whose credit threshold is off whole dollars (the local quote needs review);
    - Missouri: owner amounts at a decimal half-percent tie the binary amounts miss
      (``MISSOURI_TIE``), an owner whose wages pass the return's AGI (the owner floor and cap),
      a joint and a single primary owner aged 63 (the Social Security subtraction starts at 62), a
      joint spouse aged 62 exactly, and an opening federal loss;
    - taxable Social Security in Oregon, Kansas and California (each state's AGI and the benefits);
    - a shared state with a state disability charge; a premium below the benchmark (the credit
      cap at the actual premium); MAGI exactly at 100% and 400% of the poverty line; a step in
      the applicable percentage between JUMP and 1000 x JUMP;
    - California: the v1 continuous phase-out, opening California and federal losses (the loss
      limits) and federal AGI half a dollar either side of a v2 credit step, with the recorded
      (odd) threshold and one a dollar higher (``Int(x + 0.5)`` against banker's rounding);
    - low incomes paid from the traditional account alone in California, Oregon, Missouri (the
      floors at zero; the shared ones with a premium credit) and a no-tax state with a small
      benefit (the Social Security thresholds and plateau);
    - two rule changes 0.5e-7 and 1.5e-7 apart (``NEAR``).
    """
    made: list[Case] = []
    base = _cases_of(cases, STATE_NONE)
    if base is not None:
        cash = replace(base.facts.cash, mandatory=base.facts.cash.traditional_available + 1.0)
        made.append(Case(f'constructed/takeover-order {base.name}',
                         replace(base.facts, cash=cash, allocation=allocation_facts(cash))))
    for kind, label in ((STATE_MISSOURI, 'missouri'), (STATE_OREGON, 'oregon')):
        case = _cases_of(cases, kind)
        if case is not None:
            income = replace(case.facts.income, household=None)
            made.append(Case(f'constructed/{label}-no-household {case.name}', replace(case.facts, income=income)))
    case = _cases_of(cases, STATE_KANSAS)
    if case is not None:
        state = case.facts.tax.state
        early = replace(state, year=_first_year(state) - 1)
        made.append(Case(f'constructed/kansas-before-first-year {case.name}',
                         replace(case.facts, tax=replace(case.facts.tax, state=early))))
    case = next((case for case in cases if state_kind(case.facts) == STATE_CALIFORNIA
                 and case.facts.tax.state.policy != CALIFORNIA_POLICY_V1), None)
    if case is not None:
        state = case.facts.tax.state
        off = replace(state, credit_threshold=state.credit_threshold + 0.25)
        made.append(Case(f'constructed/california-steps-off-dollars {case.name}',
                         replace(case.facts, tax=replace(case.facts.tax, state=off))))
    joint = _cases_of(cases, STATE_MISSOURI, 'households/mo-joint')
    if joint is not None:
        owner, total = MISSOURI_TIE
        flat = {'ordinary_income': 0.0, 'qualified_dividends': 0.0, 'investment_interest': 0.0,
                'tax_exempt_interest': 0.0, 'social_security': 0.0}
        # Only the traditional account pays, so federal AGI is the draw.
        accounts = {'taxable_available': 0.0, 'opening_brokerage_basis': None, 'traditional_available': 200000.0,
                    'opening_traditional': 200000.0, 'roth_available': 0.0, 'requested_conversion': 0.0}
        tie = _year(joint, 'missouri-percent-tie', income=flat,
                    household={'primary_benefit_share': 0.5, 'primary_wages': owner, 'primary_deferral': 0.0, 'primary_hsa': 0.0,
                               'other_income': 0.0, 'account_owner': 2}, cash=accounts, conversion=False)
        made.append(replace(tie, extra=(total,)))
        made.append(_year(joint, 'missouri-owner-above-agi', income=flat,
                          household={'primary_benefit_share': 0.5, 'primary_wages': 80000.0, 'primary_deferral': 0.0,
                                     'primary_hsa': 0.0, 'other_income': 0.0, 'account_owner': 2},
                          cash=accounts, conversion=False))
        # A draw that sells the whole brokerage account at a small loss and takes the same amount from the traditional account.
        # The income left is 0 but for its rounding (-1.4e-17), so there is no income for the owners to share.
        value, loss = NO_INCOME
        made.append(replace(_year(joint, 'missouri-no-income-left', income=flat, household={
            'primary_benefit_share': 0.5, 'primary_wages': 0.0, 'primary_deferral': 0.0, 'primary_hsa': 0.0, 'other_income': 0.0,
            'account_owner': 2}, cash={**accounts, 'taxable_available': value, 'opening_brokerage_basis': value + loss, 'order': 1,
                                       'basis_ratio': (value + loss) / value, 'mandatory': 0.0}, conversion=False),
                            extra=(value + loss, value + loss / 2)))
    aged = _cases_of(cases, STATE_MISSOURI, 'households/mo-joint 2058')
    if aged is not None:
        made.append(_year(aged, 'missouri-primary-aged-63', state={'primary_age': 63}))
    # A single filer aged 63 with taxable Social Security: the age from which Missouri subtracts the benefits (62)
    # is met on the single return's own branch, as the joint year above meets it on the joint one.
    single = _cases_of(cases, STATE_MISSOURI, 'households/mo-single 2027')
    if single is not None:
        made.append(_year(single, 'missouri-single-aged-63', income={'social_security': 20000.0},
                          state={'primary_age': 63}))
    # A joint year whose spouse is 62 exactly and whose primary owner is 60, with taxable benefits: Missouri subtracts the part
    # of each owner aged 62 or more, here the spouse's three quarters, so the spouse's own age test decides it at its edge.
    young = _cases_of(cases, STATE_MISSOURI, 'households/mo-joint 2027')
    if young is not None:
        made.append(replace(_year(young, 'missouri-joint-spouse-aged-62', income={'social_security': 40000.0},
                                  household={'primary_benefit_share': 0.25}, state={'primary_age': 60, 'spouse_age': 62}), walk=False))
    case = _cases_of(cases, STATE_KANSAS, 'households/ks-single')
    if case is not None:
        made.append(_year(case, 'kansas-disability-charge', income={'sdi': 1234.56}))
    # Taxable Social Security in each state that taxes income: Oregon and Kansas subtract the taxable benefits from
    # federal AGI and California does not tax them, so a state AGI that keeps or drops them moves the state tax.
    for kind, name, label in ((STATE_OREGON, 'households/or-single 2027', 'oregon-social-security'),
                              (STATE_KANSAS, 'households/ks-single', 'kansas-social-security'),
                              (STATE_CALIFORNIA, 'households/ca-single 2027', 'california-social-security')):
        case = _cases_of(cases, kind, name)
        if case is not None:
            made.append(replace(_year(case, label, income={'social_security': 30000.0}), walk=False))
    aca = _cases_of(cases, STATE_NONE, 'households/x-tx-single-aca')
    if aca is not None:
        cash = aca.facts.cash
        made.append(_marketplace(aca, 'premium-below-benchmark', 0.3 * cash.aca_benchmark, cash.aca_fpl))
        # MAGI at the poverty line exactly, and at four times a poverty line set to a quarter of one MAGI.
        edges = crossing(_measure(aca.facts, 'marketplace_magi'), cash.aca_fpl, 0.0, aca.facts.allocation.capacity)
        made.append(replace(_year(aca, 'poverty-line-edge'), extra=tuple(edges)))
        top = 0.75 * aca.facts.allocation.capacity
        quarter = quote_cash(aca.facts, top, False).marketplace_magi / 4
        made.append(replace(_marketplace(aca, 'four-times-poverty-line', cash.aca_actual, quarter), extra=(top,)))
        bands = list(aca.facts.tax._aca_bands)
        bands[1] = (bands[1][0], bands[1][1], bands[0][3] + SMALL_STEP, bands[1][3])
        made.append(_year(aca, 'small-percentage-step', tax={'_aca_bands': tuple(bands)}))
    high = _cases_of(cases, STATE_CALIFORNIA, 'households/x-ca-single-high-conv')
    if high is not None:
        made.append(_year(high, 'california-v1-phase-out', state={'policy': CALIFORNIA_POLICY_V1}))
        made.append(_year(high, 'opening-losses', income={'opening_ca_loss': 20000.0, 'opening_federal_loss': 5000.0}))
        # Federal AGI half a dollar either side of the first two credit steps, with the threshold as recorded (odd)
        # and one dollar higher (even): Int(x + 0.5) and banker's rounding part only beside an even dollar.
        for label, lift in (('california-half-dollars', 0.0), ('california-half-dollars-even-threshold', 1.0)):
            year = _year(high, label, state={'credit_threshold': high.facts.tax.state.credit_threshold + lift})
            state, agi = year.facts.tax.state, _measure(year.facts, 'federal_agi')
            halves = [draw for k in (1, 2) for offset in (-0.5, 0.5)
                      for draw in crossing(agi, state.credit_threshold + k * state.credit_step + offset, 0.0,
                                           year.facts.allocation.capacity)]
            made.append(replace(year, extra=tuple(halves), walk=False))
    # Low incomes paid from the traditional account alone, so the floors at zero and the Social Security
    # thresholds are crossed as the draw rises; the shared states also take a premium credit, so the federal
    # tax less the credit starts below zero.
    aca_cash = aca.facts.cash if aca is not None else None
    for kind, name, label in ((STATE_CALIFORNIA, 'households/ca-single 2027', 'california-low-income'),
                              (STATE_OREGON, 'households/or-single 2027', 'oregon-low-income'),
                              (STATE_MISSOURI, 'households/mo-single 2027', 'missouri-low-income'),
                              (STATE_NONE, 'households/fl-single 2058', 'social-security-low-income')):
        case = _cases_of(cases, kind, name)
        if case is None:
            continue
        cash: dict[str, Any] = {'taxable_available': 0.0, 'opening_brokerage_basis': None,
                                'traditional_available': 200000.0, 'opening_traditional': 200000.0,
                                'roth_available': 0.0, 'requested_conversion': 0.0}
        household = None
        if kind in (STATE_OREGON, STATE_MISSOURI) and aca_cash is not None:
            premium = (aca_cash.aca_actual, aca_cash.aca_benchmark, aca_cash.aca_fpl)
            cash.update(aca_actual=premium[0], aca_benchmark=premium[1], aca_fpl=premium[2])
            household = {'marketplace': premium}
        made.append(_year(case, label, income={'ordinary_income': 0.0, 'qualified_dividends': 0.0,
                                               'investment_interest': 0.0, 'tax_exempt_interest': 0.0,
                                               'social_security': 6000.0 if kind == STATE_NONE else 0.0},
                          cash=cash, household=household, conversion=False,
                          marketplace=True if household is not None else None))
    case = _cases_of(cases, STATE_MISSOURI, 'households/x-mo-joint-o2-conv-aca 2033')
    if case is not None:
        made.append(_year(case, 'missouri-opening-loss', income={'opening_federal_loss': 5000.0}))
    case = _cases_of(cases, STATE_KANSAS, 'households/ks-single')
    if case is not None:
        flat = _year(case, 'flat', income={'qualified_dividends': 0.0, 'investment_interest': 0.0,
                                           'social_security': 0.0},
                     cash={'taxable_available': 0.0, 'opening_brokerage_basis': None})
        start = quote_cash(flat.facts, float(flat.facts.allocation.mandatory), False).federal_agi
        knots = []
        for sch in state_schedules.year_schedules(flat.facts.tax):
            if isinstance(sch, ForecastCredit):
                index = sch.piece_at(start + 1)
                if index < sch.count:
                    knots.append(sch.knot(index))
            else:
                knots.extend(knot for knot in sch.knots if knot > start + 1)
        if knots:
            for gap in NEAR_GAPS:
                made.append(Case(f'constructed/changes-{gap:.1e}-apart {case.name}',
                                 replace(flat.facts, tax=replace(flat.facts.tax, federal_deduction=min(knots) + gap))))
    made += _needs_review(cases)
    return made


def _needs_review(cases: Sequence[Case]) -> list[Case]:
    """Owned brokerage and the Missouri at-par quote, as test_risk_schedule_sweep builds them (design 9.1).

    Both engines refuse them as needing review: the local quote of each (NeedsReviewOwned,
    NeedsReviewMissouriAtPar), and the plain quote of a binary draw, which Python prices only
    for an exact decimal request (NeedsReviewOwned). Each copies the first recorded year with no
    state income tax, with a brokerage account of one owner or two.
    """
    base = _cases_of(cases, STATE_NONE)
    if base is None:
        return []
    tax = base.facts.tax
    filers = 1 if tax.filing_status == 'Single' else 2
    accounts = (BrokerageAmounts(Decimal('10.005'), Decimal('12.006')),
                BrokerageAmounts(Decimal('9.995'), Decimal('3.998')))[:filers]
    owned = BrokerageOwnership(accounts, 1, filers)
    pool = owned.pool
    cash = FundingInputs(0, 10.005, 0, 0, float(pool.value), 0, 0, 0, 0, 0, float(pool.basis / pool.value), 0, 1,
                         False, opening_brokerage_basis=float(pool.basis), brokerage_ownership=owned)
    facts = quote_facts(tax, TaxInputs(0), cash)
    at_cost = BrokerageOwnership(tuple(BrokerageAmounts(Decimal(10), Decimal(10)) for _ in range(filers)), 1, filers)
    fixed = MissouriAtParQuote(tax.evaluate(TaxInputs(0), 0.0, 0.0, 0.0), Decimal('1.00'), Decimal(5), Decimal('0.50'))
    return [Case(f'constructed/owned-brokerage {base.name}', facts, walk=False),
            Case(f'constructed/missouri-at-par {base.name}', replace(facts, ownership=at_cost, missouri_quote=fixed),
                 walk=False)]


def build(cases: Sequence[Case], *, seed: int = 2026, thorough: bool = False) -> list[Case]:
    """Give each case its requests, seeded by its place; ``thorough`` walks every change (the standing fixture)."""
    for number, case in enumerate(cases):
        case.requests = requests(case.facts, seed + number, thorough=thorough and case.walk, extra=case.extra)
    return list(cases)


def coverage(cases: Sequence[Case]) -> dict[int, list[str]]:
    """The rules of ``schedule_rules.RULES`` each side's local quotes report as a change in Python's answers to
    these cases' requests, by side (+1 and -1), in the register's order."""
    reached: dict[int, set[int]] = {1: set(), -1: set()}
    for case in cases:
        for op, convert, side, draw in case.requests:
            if op != OP_LOCAL or side not in reached:
                continue
            status, _, changes = expected_answer(case.facts, op, convert, side, draw)
            if status == 0:
                reached[side].update(change[1] for change in changes)
    return {side: [rule.name for number, rule in enumerate(RULES, 1) if number in codes] for side, codes in reached.items()}


QUOTE_ENTRY = 'Standard.ParityQuote.ParityQuote_Run'
QUOTE_LIMIT = 1800.0
# The time limit of an opt-in run of every year the populations quote (``main`` with ``--all --run``).
ALL_LIMIT = 7200.0


def run_quote(profile: Path, folder: Path, *, limit: float = QUOTE_LIMIT) -> tuple[Any, QuoteReport | None]:
    """Run the VBA quote on a written fixture and compare its answers with Python's.

    The profile must hold ``engine_parity.loader_sources()``. Only a run that ends ``done``
    is compared; any other outcome is returned with no report.
    """
    import engine_parity

    check_tree(read_manifest(folder))
    for stale in ('actual.txt', 'answered.txt', 'percents_actual.txt', 'digits_actual.txt', 'again.txt', 'purity.txt'):
        (folder / stale).unlink(missing_ok=True)
    outcome = engine_parity.run_macro(profile, QUOTE_ENTRY, {engine_parity.FOLDER_VARIABLE: str(folder)},
                                      done=folder / 'done.txt', limit=limit, started=folder / 'started.txt')
    if outcome.status != 'done':
        return outcome, None
    return outcome, compare(folder)


def summary(report: QuoteReport) -> str:
    """The figures of one comparison, as a run prints them."""
    return (f'compared {report.compared}, differing {len(report.differing)}, missing {len(report.missing)}, '
            f'extra {len(report.extra)}, repeated {len(report.repeated)}, VBA-only refusals '
            f'{ {code: len(names) for code, names in report.vba_only.items()} }, statuses {report.statuses}, '
            f'self-check failing alike {len(report.self_check_failed)}, asked again {report.asked_again} '
            f'(differing {len(report.again_differing)}), pure years {report.pure} (impure {len(report.impure)}), '
            f'owner percents {report.percents} (differing {len(report.percents_differing)}), shortest decimals '
            f'{report.digits} (differing {len(report.digits_differing)}), exact {report.exact}')


def main(arguments: Sequence[str]) -> int:
    """Write a fixture folder from the recorded populations and, with ``--run``, run it in LibreOffice and compare.

        PYTHONPATH=tools:tests python tests/engine_quote_fixture.py OUT [--all] [--run]

    Without ``--all`` the folder holds the review fixture: the selected years (``select``) and
    the constructed ones; with it, every year the populations quote. ``--run`` makes a
    LibreOffice profile in OUT, runs the quote mode (with no time limit but ``ALL_LIMIT``) and
    prints the comparison's figures; it starts LibreOffice, so run it as the lock requires.
    """
    out = Path(arguments[0]).resolve()
    pairs: list[tuple[float, float]] = []
    cases = capture(pairs=pairs)
    chosen = build([*(cases if '--all' in arguments else select(cases)), *constructed(cases)])
    folder = out / 'fixture'
    counts = write_fixture(folder, chosen)
    print(' '.join(f'{name} {value}' for name, value in counts.items()), flush=True)
    if '--run' not in arguments:
        return 0
    import engine_parity

    profile = out / 'profile'
    created = engine_parity.create_profile(profile)
    if created.status != 'done':
        print(f'No LibreOffice profile: {created.status} {created.detail}')
        return 2
    engine_parity.install_profile(profile, engine_parity.loader_sources())
    outcome, report = run_quote(profile, folder, limit=ALL_LIMIT)
    print(f'run {outcome.status} in {outcome.seconds:.1f} s {outcome.detail}')
    if report is None:
        return 1
    print(summary(report))
    return 0 if report.exact and not report.vba_only else 1


if __name__ == '__main__':
    raise SystemExit(main(sys.argv[1:]))
