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

import math
import random
import re
import subprocess
import sys
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Any
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))

from engine_fixture import decode, encode  # noqa: E402
from parity_fields import QUOTE_CHANGE_FIELDS, QUOTE_FIELDS, QUOTE_LOCAL_FIELDS, QUOTE_PLAIN_FIELDS, fields_digest  # noqa: E402
from risk_engine import funding, missouri_tax, schedule, state_schedules  # noqa: E402
from risk_engine.allocation import allocation_facts  # noqa: E402
from risk_engine.quote import QuoteFacts, quote, quote_cash  # noqa: E402
from risk_engine.quote_local import local_quote  # noqa: E402
from risk_engine.schedule import BIG, JUMP, NEAR, T0, NeedsReview, Schedule  # noqa: E402
from risk_engine.schedule_rules import RULES  # noqa: E402
from risk_engine.shared_state_quote import SharedStateQuote  # noqa: E402
from risk_engine.state_quote import CaliforniaQuote, KansasQuote, NoStateIncomeTax  # noqa: E402
from risk_engine.tax import KansasTaxInputs  # noqa: E402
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
    'HAS_HOUSEHOLD', 'HH_WAGES', 'HH_PRIMARY_WAGES', 'HH_DEFERRAL', 'HH_HSA', 'HH_OTHER_INCOME', 'HH_ACCOUNT_OWNER',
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
    'BIG', 'T0', 'JUMP', 'NEAR',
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
    'The Missouri at-par quote is fixed over the whole range': 16,
}
# What only VBA refuses, by code, and why. Python prices these; each such request is counted and named.
VBA_ONLY_STATUSES: dict[int, str] = {
    17: 'a quote no workbook input reaches: owned brokerage and the Missouri at-par quote in the plain quote, '
        'the Kansas candidate (KansasTaxInputs) and the dated California exemption credit; no module under '
        'tools builds their facts from a workbook (test_no_workbook_input_reaches_the_quotes_vba_refuses)',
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


# Owner amounts for the Missouri owner percent beyond the populations' own: decimal ties that the
# binary amounts miss (0.3 of 60 is half a percent), signs, zero, the clamps, powers of two (whose
# lower neighbour is nearer) and the extremes of the double.
SYNTHETIC_PAIRS: tuple[tuple[float, float], ...] = (
    (0.3, 59.7), (0.5, 99.5), (2.5, 497.5), (0.15, 29.85), (1.005, 98.995), (45.5, 54.5), (0.7, 139.3),
    (0.0, 0.0), (0.0, 5.0), (5.0, 0.0), (-0.0, 0.0), (5.0, -5.0), (-3.0, 1.0), (3.0, -1.0), (-1.0, -3.0),
    (1e-300, 1.0), (5e-324, 1e-323), (2.2250738585072014e-308, 1.0), (1024.0, 1023.0), (2.0 ** 60, 2.0 ** 61),
    (1.7976931348623157e308, 1.0), (123456.78, 9876543.21), (0.1, 0.2), (1e15 + 0.5, 1e15 - 0.5),
    (99.5, 0.5), (0.000001, 0.0001995), (12345.0049999999, 2456789.0),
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


def _schedule_rows(sch: Schedule) -> list[float]:
    """Write one schedule: rule code, knot count, knots, values, slopes, owners, then the anchors if any."""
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
                 OPENING_CA_LOSS=income.opening_ca_loss)
    household = income.household
    if household is not None:
        place.update(HAS_HOUSEHOLD=1.0, HH_WAGES=household.wages, HH_PRIMARY_WAGES=household.primary_wages,
                     HH_DEFERRAL=household.deferral, HH_HSA=household.hsa_contribution,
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
    schedules: tuple[Schedule, ...] = ()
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
    place.update(BIG=BIG, T0=T0, JUMP=JUMP, NEAR=NEAR)
    vector = [float(place[name]) for name in QUOTE_FACT_FIELDS]
    vector += _brackets(tax._ordinary) + _brackets(tax._gains)
    vector.append(float(len(schedules)))
    for sch in schedules:
        vector += _schedule_rows(sch)
    return vector


def _walk_positions(facts: QuoteFacts, convert: bool, steps: int) -> list[float]:
    """Return the first rule changes walking up from the mandatory amount: each at, and one unit either side."""
    a = facts.allocation
    found: list[float] = []
    position = a.mandatory
    for _ in range(steps):
        try:
            local = local_quote(facts, position, convert, 1)
        except ValueError:
            break
        if local.distance >= BIG or position + local.distance > a.capacity:
            break
        position = position + local.distance
        found += [position, math.nextafter(position, -math.inf), math.nextafter(position, math.inf),
                  position - T0, position + T0]
    return found


def requests(facts: QuoteFacts, seed: int, *, steps: int = 3, seeded: int = 2) -> list[tuple[int, bool, int, float]]:
    """Return the requests asked of one year: landmarks, the first changes and seeded draws, each op and side."""
    a = facts.allocation
    picker = random.Random(seed)
    ordered: list[tuple[int, bool, int, float]] = []
    for convert in (False, True) if facts.conversion else (False,):
        points = [0.0, a.mandatory, a.capacity, a.broker_low, a.broker_high, a.traditional_high,
                  *_walk_positions(facts, convert, steps)]
        points += [a.mandatory + (a.capacity - a.mandatory) * picker.random() for _ in range(seeded)]
        points += [float(math.floor(points[-1])), a.capacity + 1.0]
        seen: set[str] = set()
        for point in map(float, points):
            if point.hex() in seen or not math.isfinite(point):
                continue
            seen.add(point.hex())
            ordered.append((OP_PLAIN, convert, 1, point))
            ordered.append((OP_LOCAL, convert, 1, point))
            ordered.append((OP_LOCAL, convert, -1, point))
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
        return 0, [local.value, *local.piece, local.distance, float(local.quadratic), float(len(changes))], changes
    except ValueError as error:
        return status_of(error), [], []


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


def check_tree(manifest: Mapping[str, str]) -> None:
    """Refuse a fixture whose expected answers came from another ``tools`` tree than the one checked out (I9)."""
    here = tools_tree()
    if manifest.get('tools_tree') != here:
        raise ValueError(f'The quote fixture was written from tools tree {manifest.get("tools_tree")}, '
                         f'not this one ({here}): export it again.')


def write_fixture(out: Path, cases: Sequence[Case], pairs: Sequence[tuple[float, float]] = ()) -> dict[str, int]:
    """Write the cases, their requests, Python's answers and the owner percents into ``out``; return the counts."""

    out.mkdir(parents=True, exist_ok=True)
    expected: dict[Key, float] = {}
    counts = {'cases': len(cases), 'requests': 0, 'values': 0, 'refused': 0, 'percents': 0}
    with (out / 'cases.txt').open('w', encoding='ascii', newline='\n') as handle:
        for number, case in enumerate(cases, 1):
            vector = flatten(case.facts)
            handle.write(f'case {number} {len(vector)}\n')
            handle.writelines(f'{encode(value)}\n' for value in vector)
            handle.write(f'requests {len(case.requests)}\n')
            for index, (op, convert, side, draw) in enumerate(case.requests, 1):
                handle.write(f'{op} {int(convert)} {side} {encode(draw)}\n')
                answer = expected_answer(case.facts, op, convert, side, draw)
                counts['refused'] += answer[0] != 0
                expected.update(answer_rows(number, index, op, answer))
            counts['requests'] += len(case.requests)
    counts['values'] = len(expected)
    counts['percents'] = write_percents(out, pairs)
    with (out / 'expected.txt').open('w', encoding='ascii', newline='\n') as handle:
        handle.writelines(f'{key[0]} {key[1]} {key[2]} {key[3]} {encode(value)}\n' for key, value in sorted(expected.items()))
    (out / 'names.txt').write_text(''.join(f'{case.name}\n' for case in cases), encoding='ascii')
    manifest = {'schema': str(SCHEMA), 'mode': MODE, 'fields_digest': fields_digest(QUOTE_FIELDS),
                'tools_tree': tools_tree(), **{f'count_{name}': str(value) for name, value in counts.items()}}
    (out / 'manifest.txt').write_text(''.join(f'{name} {value}\n' for name, value in manifest.items()), encoding='ascii')
    return counts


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

    @property
    def exact(self) -> bool:
        """True only when values were compared and none differs, is missing, extra or repeated."""
        return self.compared > 0 and not (self.differing or self.missing or self.extra or self.repeated
                                          or self.percents_differing)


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
    if int(manifest.get('count_percents', '0')):
        report.percents, report.percents_differing = compare_percents(folder)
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


def constructed(cases: Sequence[Case]) -> list[Case]:
    """Return years built from recorded ones to reach the refusals no recorded year reaches.

    Each copies the first recorded year of its kind and changes one fact: takeover draws that
    do not ascend (any state), a Missouri or Oregon year without its household amounts, a
    shared year before its schedule's first year, and a California v2 year whose credit
    threshold is off whole dollars (no staircase: the local quote needs review, the point
    price still prices by formula).
    """
    made: list[Case] = []

    def first(kind: int) -> Case | None:
        """The first recorded year of a state kind."""
        return next((case for case in cases if state_kind(case.facts) == kind), None)

    base = first(STATE_NONE)
    if base is not None:
        cash = replace(base.facts.cash, mandatory=base.facts.cash.traditional_available + 1.0)
        made.append(Case(f'constructed/takeover-order {base.name}',
                         replace(base.facts, cash=cash, allocation=allocation_facts(cash))))
    for kind, label in ((STATE_MISSOURI, 'missouri'), (STATE_OREGON, 'oregon')):
        case = first(kind)
        if case is not None:
            income = replace(case.facts.income, household=None)
            made.append(Case(f'constructed/{label}-no-household {case.name}', replace(case.facts, income=income)))
    case = first(STATE_KANSAS)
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
    return made


def build(cases: Sequence[Case], *, seed: int = 2026) -> list[Case]:
    """Give each case its requests, seeded by its place."""
    for number, case in enumerate(cases):
        case.requests = requests(case.facts, seed + number)
    return list(cases)


QUOTE_ENTRY = 'Standard.ParityQuote.ParityQuote_Run'
QUOTE_LIMIT = 1800.0


def run_quote(profile: Path, folder: Path, *, limit: float = QUOTE_LIMIT) -> tuple[Any, QuoteReport | None]:
    """Run the VBA quote on a written fixture and compare its answers with Python's.

    The profile must hold ``engine_parity.loader_sources()``. Only a run that ends ``done``
    is compared; any other outcome is returned with no report.
    """
    import engine_parity

    check_tree(read_manifest(folder))
    for stale in ('actual.txt', 'answered.txt', 'percents_actual.txt'):
        (folder / stale).unlink(missing_ok=True)
    outcome = engine_parity.run_macro(profile, QUOTE_ENTRY, {engine_parity.FOLDER_VARIABLE: str(folder)},
                                      done=folder / 'done.txt', limit=limit, started=folder / 'started.txt')
    if outcome.status != 'done':
        return outcome, None
    return outcome, compare(folder)


def main(arguments: Sequence[str]) -> int:
    """Write a fixture folder from the recorded populations: the selected cases, or all with ``--all``."""
    out = Path(arguments[0])
    pairs: list[tuple[float, float]] = []
    cases = capture(pairs=pairs)
    chosen = build([*(cases if '--all' in arguments else select(cases)), *constructed(cases)])
    counts = write_fixture(out, chosen, pairs)
    print(' '.join(f'{name} {value}' for name, value in counts.items()))
    return 0


if __name__ == '__main__':
    raise SystemExit(main(sys.argv[1:]))
