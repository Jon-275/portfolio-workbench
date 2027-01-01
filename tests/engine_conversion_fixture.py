"""Independent P-6 oracle and numeric transport for K8a. No saved workbook values are inputs."""
from __future__ import annotations

from collections import Counter
from dataclasses import replace
from decimal import Decimal
from functools import cache
from math import nextafter, inf, isfinite
from pathlib import Path
import time
from types import MappingProxyType
from typing import Any
from unittest import TestCase

import engine_fixture as io
import engine_parity as parity
import engine_quote_fixture as quote
import engine_year_opening as opening
import test_risk_conversion_grid as controls
from input_order import CLAIM_AGE_ROW, YOUNGEST_CLAIM
from parity_fields import CONVERSION_FIELDS as FIELDS, fields_digest
from risk_engine import conversion as cv
from risk_engine.facts import plan_facts
from risk_engine.money_cap import InputAboveCap, MONEY_CAP
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.quote import quote_facts
from risk_engine.scenario import claim_age_allowed

ENTRY = 'Standard.ParityConversion.ParityConversion_Run'
STATUS = ('Funded', 'Cash shortfall', 'Request not fully funded', 'Check funding calculation')
NAMES = FIELDS[:22]
DIGEST = fields_digest(FIELDS)
CELL = int | float | bool | str | None
Request = tuple[CELL, CELL, CELL]
Ledger = dict[io.Key, float]
APART = {'or-single', 'or-joint', 'ks-single', 'ks-joint'}


def typed(value: CELL) -> tuple[int, float]:
    """Keep blank, text, truth and numeric values distinct on the wire."""
    if value is None:
        return 0, 0.
    if isinstance(value, str):
        return 2, 0.
    return (3 if isinstance(value, bool) else 1), float(value)


def snapshot(base: cv.Opening) -> tuple[list[float], list[float]]:
    """Take the entire Python opening, including four separate Roth access limits."""
    a = base.active
    active = [base.year, base.age, base.working, base.sepp, base.gross_healthcare, a.status == 'Funded',
              a.conversion, a.total_tax, a.premium_credit, a.margin, a.taxable_draw, a.traditional_draw, a.roth_draw,
              len(a.walk), *base.cash.roth_access]
    return list(map(float, active)), quote.flatten(quote_facts(base.year_tax, base.income, base.cash))


def expected(n: int, model: Any, inputs: Request, *, reverse: bool = False,
             selected: cv.Opening | None = None) -> tuple[Ledger, list[float]]:
    """Compute one answer, retaining independent grid and custom refusals and every blank."""
    cells: Ledger = {}
    age, request, limit = inputs

    def emit(group: int, row: int, values: Any) -> None:
        """Record populated numbers only. The comparator requires exact key equality."""
        for j, value in enumerate(values, 1):
            if value is not None:
                cells[n, group, row, j] = float(value)

    try:
        base = selected if selected is not None else cv.opening_of(model, age=age)
    except cv.ConversionYearRefused:
        emit(0, 54, (None,) * 6 + (1, 1))
        return cells, []
    if selected is not None and (type(age) not in (int, float) or base.age != (
            max(model.opening_age + 1, model.retirement_age) if age == 0 else age)):
        raise ValueError('Cached opening differs from selected age')
    active, vector = snapshot(base)
    for j, x in enumerate(active + vector, 1):
        emit(1, j, (x,))
    bound = cv.upper_bound(base)
    largest = step = None
    rows = ()
    custom = None
    try:
        largest = cv.largest_shown(bound, limit)
        step = cv.spacing(largest)
        amounts = cv.grid_requests(bound, display_limit=limit)
        rows = cv._derived(cv.candidates(base, amounts))
        grid_code = 4
    except cv.ConversionRequestRefused:
        grid_code = 2
    except InputAboveCap:
        grid_code = 3
    summary = list(cv.active_summary(base))
    try:
        custom = cv.candidate(base, request)
        compared = cv._summary(base, custom)
        summary = [row[j] for j in (1, 2, 3) for row in compared]
        custom_code = 4
    except cv.ConversionRequestRefused:
        custom_code = 2
    except InputAboveCap:
        custom_code = 3
    emit(0, 54, (5 + base.age - model.opening_age, base.year, base.age, bound, largest, step, grid_code, custom_code))
    emit(0, 55, summary)
    priced = list(enumerate(rows, 1))
    if custom is not None:
        priced.append((53, custom))
    for index, row in priced:
        values = [getattr(row, name) for name in NAMES]
        values[2] = STATUS.index(row.status) + 1
        emit(0, index, values)
        facts = quote_facts(base.year_tax, base.income, cv.candidate_inputs(base, row.requested))
        emit(2, index, (row.passes, facts.conversion, row.local_quotes, row.plain_quotes, row.bisection_steps))
        if reverse:
            values[19:21] = [None, None]
            emit(3, index, values)
            emit(4, index, values)
    return cells, [*active, *vector]


@cache
def compared(name: str) -> NativeAnnualModel:
    """Return the Python model of a recorded household for a comparison with VBA, with the rules of this release.

    ``controls.household`` puts rules of v1.7.0 back: its surcharge table, equal halves of a couple's benefits and no deduction for
    people aged 65 or over. VBA has none of them. One household was recorded with a claim age of 45, which both engines refuse
    since cp5-h1-1, so it claims at 62 here."""
    held = controls.household(name).plan_inputs
    if not claim_age_allowed(held.values[CLAIM_AGE_ROW]):
        held = replace(held, values=MappingProxyType({**held.values, CLAIM_AGE_ROW: YOUNGEST_CLAIM}))
    model = NativeAnnualModel.from_facts(held, plan_facts(held))
    assert isinstance(model, NativeAnnualModel)
    return model


def supplied(name: str) -> opening.Household:
    """Run a recorded household on the inputs its Python model has, so both engines price one plan (cp5-h7-a)."""
    return opening.run_household(name, compared(name).plan_inputs)


def examples(name: str, model: Any) -> list[Request]:
    """Default and active comparison, matrix endpoints and a named input boundary set."""
    base = cv.opening_of(model)
    cases: list[Request] = [(0, 0, cv.DISPLAY_LIMIT), (0, base.cash.requested_conversion, cv.DISPLAY_LIMIT)]
    if name in controls.names()[:13]:
        cases.append((model.ages[-1], 12345.67, .49))
    if name == 'tx-joint':
        cases.extend((age, 100, 0) for age in (None, True, False, '60', 60.5, 59, 126, nextafter(60., inf)))
        for value in (None, True, False, '100', -1, -0., MONEY_CAP, MONEY_CAP + 1, -2e12, 44927.):
            cases.extend([(0, value, .49), (0, 12345.67, value)])
        cases.extend([(0, .005, .5), (0, nextafter(.005, inf), .01),
                      (0, cv.grid_requests(cv.upper_bound(base))[25], cv.DISPLAY_LIMIT)])
    return cases


def verify_controls(test: TestCase) -> None:
    """Hold the oracle to independent cases including the exact fields withheld on a refused leg."""
    test.assertEqual(len(NAMES), 22)
    test.assertEqual(NAMES[-1], 'traditional_left')
    test.assertEqual(len(controls.names()), 52)
    model = compared('tx-joint')
    codes = Counter()
    for h, args in enumerate(examples('tx-joint', model), 1):
        cells, captured = expected(h, model, args, reverse=True)
        grid, custom = (cells[h, 0, 54, j] for j in (7, 8))
        codes[grid, custom] += 1
        test.assertEqual(bool(captured), grid != 1)
        test.assertEqual((h, 0, 55, 1) in cells, custom != 1)
        test.assertEqual((h, 0, 55, 7) in cells, custom == 4)
        test.assertEqual((h, 0, 1, 1) in cells, grid == 4)
        test.assertEqual((h, 0, 53, 1) in cells, custom == 4)
        if args[2] == 0 and not isinstance(args[2], bool) and grid == 4:
            test.assertEqual(cells[h, 0, 54, 5].hex(), float(args[2]).hex())
        if grid == 4 and custom == 4 and args[1] == 0 and args[2] == cv.DISPLAY_LIMIT:
            test.assertTrue(parity.compare_values(cells, cells, FIELDS).exact)
            for damaged in ({**cells, (h, 0, 1, 20): -0.}, {**cells, (h, 0, 52, 1): 0.},
                            {k: v for k, v in cells.items() if k != (h, 0, 53, 1)}):
                test.assertFalse(parity.compare_values(cells, damaged, FIELDS).exact)
    test.assertEqual(set(codes), {(1, 1), (4, 2), (4, 3), (2, 4), (3, 4), (4, 4)})


class LedgerDifference(AssertionError):
    """Keep numeric differences available to the scheduler, including the group and row."""

    def __init__(self, mode: str, report: parity.ParityReport):
        self.mode, self.report = mode, report
        super().__init__(f'{mode}: {report.summary()} {report.first[:20]} missing={report.first_missing[:20]} '
                         f'extra={report.first_extra[:20]} subnormal={report.first_subnormal[:20]}')


class HostStopped(AssertionError):
    """Carry the host verdict to the nightly receipt. Standalone checks still fail."""

    def __init__(self, outcome: parity.Outcome):
        self.outcome = outcome
        super().__init__(f'{outcome.status}: {outcome.detail}')


def valid_time(value: float) -> bool:
    """Only positive finite measured seconds can be compared to an allowance."""
    return type(value) in (int, float) and isfinite(value) and value > 0


def remaining_time(deadline: float, now: float) -> float:
    """Never start another conversion step at or after the original cutoff."""
    if type(deadline) not in (float, int) or not isfinite(deadline):
        raise ValueError('Invalid conversion deadline.')
    left = deadline - now
    if not valid_time(left):
        raise HostStopped(parity.Outcome('timeout', 0., 'Conversion time budget exhausted.'))
    return left


def within_limit(outcome: parity.Outcome, limit: float, start: float, deadline: float | None) -> parity.Outcome:
    """Keep host failures and enforce the observed time even when a late marker looks successful."""
    if outcome.status != 'done':
        return outcome
    end = time.monotonic()
    elapsed = end - start
    if not valid_time(outcome.seconds) or not isfinite(elapsed) or elapsed < 0:
        return parity.Outcome('failed', 0., 'Invalid conversion host duration.')
    if max(elapsed, outcome.seconds) > limit or (deadline is not None and end > deadline):
        return parity.Outcome('timeout', max(elapsed, outcome.seconds), f'Conversion host exceeded {limit:g} s.')
    return outcome


def create_profile(profile: Path, *, limit: float = parity.PROFILE_LIMIT,
                   deadline: float | None = None) -> parity.Outcome:
    """Apply the conversion clock to profile creation on every host entry route."""
    if not valid_time(limit):
        raise ValueError('Invalid conversion profile budget.')
    start = time.monotonic()
    if deadline is not None:
        limit = min(limit, remaining_time(deadline, start))
    return within_limit(parity.create_profile(profile, limit=limit), limit, start, deadline)


def execute(test: TestCase, profile: Path, folder: Path, expected_cells: Ledger, mode: str, count: int, *,
            limit: float = 950., deadline: float | None = None) -> Ledger:
    """Require a new receipt and compare the complete numeric ledger, including signed zeros."""
    if not valid_time(limit):
        raise ValueError('Invalid conversion host budget.')
    manifest = {'tools_tree': quote.tools_tree()}
    (folder / 'manifest.txt').write_text(f'{mode}\n{DIGEST}\n{count}\n{manifest["tools_tree"]}\n', encoding='ascii')
    test.assertRegex(manifest['tools_tree'], r'^[a-f0-9]{40}$')
    receipt = (folder / 'manifest.txt').read_bytes()
    quote.check_tree(manifest)
    target = folder / 'actual.txt'
    target.unlink(missing_ok=True)
    # Request generation, profile changes and the manifest consume the same nightly budget.
    start = time.monotonic()
    if deadline is not None:
        limit = min(limit, remaining_time(deadline, start))
    outcome = parity.run_macro(profile, ENTRY, {parity.FOLDER_VARIABLE: str(folder)},
                               done=folder / 'done.txt', started=folder / 'started.txt', limit=limit)
    outcome = within_limit(outcome, limit, start, deadline)
    if outcome.status != 'done':
        raise HostStopped(outcome)
    test.assertEqual(outcome.detail, '')
    test.assertEqual((folder / 'started.txt').read_text('ascii').strip(), 'started')
    test.assertEqual((folder / 'done.txt').read_text('ascii').strip(), 'done')
    test.assertFalse((folder / 'error.txt').exists())
    quote.check_tree(manifest)
    test.assertEqual(receipt, (folder / 'manifest.txt').read_bytes())
    actual, duplicates = io.read_ledger(target, FIELDS)
    report = parity.compare_values(expected_cells, actual, FIELDS, repeated=len(duplicates))
    if not report.exact:
        raise LedgerDifference(mode, report)
    test.assertEqual(report.compared, len(expected_cells))
    print(f'{mode}: {count} inputs, {report.compared} matched by hex.')
    return actual


# Group 1 emits the active transaction's 18 values, then the original quote in schema order.
PERMISSION = 19 + quote.QUOTE_FACT_FIELDS.index('CONVERSION_ALLOWED')
REQUEST = 19 + quote.QUOTE_FACT_FIELDS.index('REQUESTED_CONVERSION')


def classify(actual: Ledger, example: int) -> str:
    """I9f from the VBA ledger itself. Distinguish retried years from a changed conversion permission."""
    def opening(index: int) -> float:
        """Read a required active field by its one-based index."""
        return actual[example, 1, index, 1]

    def require(column: int, value: float) -> None:
        """Never coalesce signed zero or accept a missing field."""
        if actual[example, 0, 53, column].hex() != value.hex():
            raise ValueError(f'I9f example {example}: custom column {column} differs from the active transaction')

    require(1, opening(REQUEST))
    if opening(14) != 1:
        return 'retried'
    if opening(PERMISSION) != (opening(3) == 0 and opening(4) == 0):
        return 'allowance differs'
    for column, index in ((2, 7), (8, 11), (9, 12), (10, 13), (11, 9), (17, 8)):
        require(column, opening(index))
    require(18, max(0., -opening(10)))
    return 'matched'


def i9f(test: TestCase, actual: Ledger, active: dict[str, int]) -> dict[str, str]:
    """Pin precisely which four households cannot be compared, and why."""
    test.assertEqual(set(active), set(controls.names()))
    test.assertEqual(len(set(active.values())), 52)
    result = {name: classify(actual, example) for name, example in active.items()}
    test.assertEqual({name: kind for name, kind in result.items() if kind != 'matched'},
                     {name: 'allowance differs' for name in APART})
    print('VBA I9f: 48 match by hex. Allowance differs for ' + ', '.join(sorted(APART)))
    return result


def run(test: TestCase, profile: Path, folder: Path, *, limit: float = 950.,
        deadline: float | None = None) -> tuple[Ledger, dict[str, str]]:
    """Compare fixed openings built by K5 and prices from each selected opening against Python."""
    ledger: Ledger = {}
    apart = set()
    active: dict[str, int] = {}
    negative_zeros = []
    h = 0
    for pos, name in enumerate(controls.names(), 1):
        model = compared(name)
        a = cv.opening_of(model)
        if len(a.active.walk) != 1 or a.cash.conversion_allowed != (not a.working and a.sepp == 0):
            apart.add(name)
        path = folder / str(pos)
        plan = supplied(name)
        opening.write_supplied(path, replace(plan, name='record'), (None,))
        requests = examples(name, model)
        data = [len(requests)]
        for i, request in enumerate(requests):
            h += 1
            if i == 1:
                active[name] = h
            if name == 'tx-joint':
                if type(request[1]) is float and request[1].hex() == (-0.).hex():
                    negative_zeros.append((h, 0, 53, 1))
                if type(request[2]) is float and request[2].hex() == (-0.).hex():
                    negative_zeros.extend([(h, 0, 54, 5), (h, 0, 54, 6)])
            reverse = pos <= 13 and i == 0
            values, held = expected(h, model, request, reverse=reverse)
            if reverse:
                io.write_values(path / "opening.txt", held)
            ledger.update(values)
            data.extend([x for value in request for x in typed(value)])
            data.extend([int(i == 1), int(reverse)])
        io.write_values(path / 'requests.txt', data)
    test.assertEqual(apart, APART)
    # An omitted, duplicated or accidentally reclassified family must fail even if both sides agree.
    test.assertEqual(h, 148)
    test.assertEqual(Counter(g for _, g, _, _ in ledger),
                     {0: 112797, 1: 32514, 2: 26950, 3: 12840, 4: 12840})
    test.assertEqual(Counter((ledger[i, 0, 54, 7], ledger[i, 0, 54, 8]) for i in range(1, h + 1)),
                     {(4, 4): 126, (1, 1): 8, (4, 2): 6, (2, 4): 6, (4, 3): 1, (3, 4): 1})
    test.assertEqual(Counter(v for (_, g, r, j), v in ledger.items() if g == 0 and r <= 53 and j == 3),
                     {1: 4433, 2: 346, 3: 611})
    for j, expected_counts in ((1, {1: 5390}), (2, {1: 5160, 0: 230}), (5, {0: 5390})):
        test.assertEqual(Counter(v for (_, g, _, c), v in ledger.items() if g == 2 and c == j), expected_counts)
    actual = execute(test, profile, folder, ledger, 'conversion', len(controls.names()), limit=limit, deadline=deadline)
    test.assertEqual(len(negative_zeros), 3)
    for key in negative_zeros:
        test.assertEqual(actual[key].hex(), (-0.).hex(), key)
    return actual, i9f(test, actual, active)


def probes(test: TestCase, profile: Path, folder: Path, *, limit: float = 950.,
           deadline: float | None = None) -> Ledger:
    """Exercise exact decimal ties, signed zero, grid endpoints and half-cent status."""
    values = [0., -0., .0049, .005, 2.675, 176074.99999999997, *controls.CALC_ROUNDS,
              123456789012344.5 / 1000, 123456789012345.5 / 1000, 1 / 32768, 3 / 32768,
              controls.LARGE_L, MONEY_CAP, *controls.SPACING_PROBES]
    rows: Ledger = {}
    for i, x in enumerate(values, 1):
        decimal = Decimal(f'{x:.14e}')
        digits = float(''.join(map(str, decimal.as_tuple().digits)))
        result = [digits, decimal.adjusted() - 14 if x else 0, cv.excel_round(x), cv.excel_round(x, down=True)]
        result.extend(cv.grid_requests(x, display_limit=MONEY_CAP))
        for k, v in enumerate(result, 1):
            rows[i, 0, k, 1] = float(v)
    io.fixture_folder(folder)
    io.write_values(folder / 'probe.txt', values)
    actual = execute(test, profile, folder, rows, 'decimal', len(values), limit=limit, deadline=deadline)
    for row in (3, 4):
        test.assertEqual(actual[1, 0, row, 1].hex(), (0.).hex())
        test.assertEqual(actual[2, 0, row, 1].hex(), (-0.).hex())
    return actual
