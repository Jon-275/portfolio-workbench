"""The probes of the VBA funding harness's ``legal`` mode (unit K-5), with Python's expected answers.

Design ``r3/design-k5.md`` sections 4.2, 4.7 and 4.8. A probe is one operation on a few doubles: a host property
(the arithmetic Lemmas A to E rest on), ``EngineMath_Ulp``, ``EngineMath_Sum``, ``EngineMath_Accumulate`` or, from
unit K-5a2, the exact-cent procedures. Every expected answer comes from Python on the same host in the same job:
``Fraction`` for the host properties, ``math.ulp``, the built-in ``sum``, ``itertools.accumulate`` and
``risk_engine.funding_direct``. No expected value is committed (parity rule 3).

``probes.txt`` holds a ``count n`` line, then one probe a line: its operation code, its number of operands, then
each operand in the exact transport. The harness writes ``actual.txt`` as ledger lines ``0 output probe field
value``: field 1 is the status (0, or the error number the probe's fault raised), field 2 each value, under output
1 and up; a probe with a status other than 0 writes no value. ``expected.txt`` is written the same way here.
"""

from __future__ import annotations

import json
import math
import random
import re
import sys
from bisect import bisect_left
from collections import Counter
from collections.abc import Callable, Sequence
from contextlib import ExitStack
from dataclasses import dataclass, replace
from functools import cache
from fractions import Fraction
from itertools import accumulate
from pathlib import Path
from typing import Any
from unittest.mock import patch

from engine_fixture import Key, Manifest, bits, encode, fixture_folder, write_ledger, write_manifest
from parity_fields import PROBE_FIELDS, WALK_COUNTERS, WALK_FIELDS, fields_digest
import schedule_cases
from risk_engine import funding, funding_direct
from risk_engine.allocation import AllocationFacts, exhaustion
from risk_engine.funding import solve_funding
from risk_engine.funding_direct import (
    REPRICE, DrawAboveCentLimit, Legal, cent_of, edge_pair, legal_below, next_legal_request, refuse_large,
    reprice_threshold,
)
from risk_engine.schedule import NeedsReview, first_root_after

# Operation codes, as ParityFunding.bas holds them (a test reads its constants).
OPS: dict[str, int] = {
    'add': 1, 'sub': 2, 'mul': 3, 'div': 4, 'int': 5, 'sqr': 6, 'less': 7, 'equal': 8, 'mulsub': 9, 'twoproduct': 10,
    'ulp': 20, 'sum': 21, 'accumulate': 22,
    'centof': 30, 'edgepair': 31, 'refuselarge': 32, 'sumsign': 33, 'legal': 40, 'exhaustion': 41, 'constants': 42,
    'firstroot': 50, 'yearscale': 51, 'threshold': 52, 'statusclass': 53, 'walkconstants': 54, 'walkconstant': 55,
}
# The fault EngineMath raises outside Ulp's domain (UlpDomain).
MATH_FAULT = 20723
TWO_52 = 2.0 ** 52
SMALLEST = 5e-324
LARGEST = sys.float_info.max
SEEDS = Path(__file__).resolve().parent / 'reference' / 'walk_seeds.json'
# The seeds of generator v4 each walk fix was found on (design 5, test 2), walked for the population probes.
REGRESSION_SEEDS = (3927, 64, 320, 501, 1671, 2031, 2210, 2661, 2840, 3110, 3470, 3561, 3921, 4731, 5180, 5450, 5451,
                    5540, 5810, 5914, 7341, 8420, 8515, 8705, 8961, 9320, 9681, 9860, 9950, 6711, 7790, 7791, 14271,
                    16705)


@dataclass(frozen=True)
class Probe:
    """One probe: what it shows (``check``), its operation, operands, expected values and expected status."""

    check: str
    op: str
    operands: tuple[float, ...]
    expected: tuple[float, ...]
    status: int = 0


def round_bits(x: Fraction, bits: int) -> Fraction:
    """``x`` rounded to ``bits`` significant bits, ties to even (no exponent limit)."""
    if x == 0:
        return x
    size = abs(x)
    exponent = size.numerator.bit_length() - size.denominator.bit_length()
    if Fraction(2) ** exponent > size:
        exponent -= 1
    scale = Fraction(2) ** (bits - 1 - exponent)
    return (1 if x > 0 else -1) * Fraction(round(size * scale)) / scale


def double_rounded(x: Fraction) -> bool:
    """Whether rounding to a 64-bit significand and then to 53 bits differs from one rounding to 53 bits."""
    return round_bits(round_bits(x, 64), 53) != round_bits(x, 53)


def exact_error(a: float, b: float) -> float:
    """The exact error of the double product: ``a * b - fl(a * b)``, which must be a double (Lemma A)."""
    error = Fraction(a) * Fraction(b) - Fraction(a * b)
    if Fraction(float(error)) != error:
        raise ValueError(f'The product error of {a!r} and {b!r} is not a double.')
    return float(error)


def _flag(value: bool) -> float:
    """A comparison's answer as the harness writes it: 1 or 0."""
    return 1.0 if value else 0.0


def _double_rounding_cases(rng: random.Random, op: str, wanted: int) -> list[Probe]:
    """Operand pairs whose exact sum or product double-rounds differently, found by search from a fixed seed."""
    found: list[Probe] = []
    while len(found) < wanted:
        a = rng.uniform(1.0, 2.0)
        if op == 'add':
            b = math.ldexp(rng.uniform(1.0, 2.0), -rng.randint(53, 64))
            exact = Fraction(a) + Fraction(b)
            answer = a + b
        else:
            b = rng.uniform(1.0, 2.0)
            exact = Fraction(a) * Fraction(b)
            answer = a * b
        if double_rounded(exact):
            found.append(Probe(f'double rounding ({op})', op, (a, b), (answer,)))
    return found


def host_probes() -> list[Probe]:
    """The direct host probes of design 4.7, run before any cent probe; each ``check`` names its property."""
    near_46 = math.ldexp(1.0, 46) + 0.37
    probes = [Probe('product error term', 'twoproduct', (a, b), (exact_error(a, b),))
              for a, b in ((0.1, 100.0), (1 / 3, 100.0), (near_46, 100.0), (27442.000000000007, 100.0),
                           (90071992547409.90625, 100.0))]
    probes += [Probe('no fused multiply-add', 'mulsub', (a, b, a * b), (0.0,))
               for a, b in ((0.1, 100.0), (1 / 3, 100.0), (near_46, 100.0))]
    rng = random.Random(2026_12_19)
    probes += _double_rounding_cases(rng, 'add', 6) + _double_rounding_cases(rng, 'mul', 6)
    for x in (TWO_52 - 0.5, TWO_52 - 1, TWO_52, TWO_52 + 1):
        probes += [Probe('Int is floor near 2^52', 'int', (y,), (float(math.floor(y)),)) for y in (x, -x)]
    up = math.nextafter(1.0, math.inf)
    pair = (1e15, math.nextafter(1e15, math.inf))
    probes += [Probe('plain subtraction', 'sub', (up, 1.0), (up - 1.0,)),
               Probe('plain comparison', 'less', (1.0, up), (1.0,)),
               Probe('plain comparison', 'equal', pair, (_flag(pair[0] == pair[1]),)),
               Probe('plain comparison', 'less', pair, (1.0,)),
               Probe('plain subtraction', 'sub', (pair[1], pair[0]), (pair[1] - pair[0],))]
    square = float((2 ** 26 + 1) ** 2)
    probes += [Probe('Sqr correctly rounded', 'sqr', (x,), (math.sqrt(x),))
               for x in (square, math.nextafter(square, math.inf), math.nextafter(square, 0.0), 2.0, 0.5,
                         math.ldexp(1.0, 1022), 1e-300)]
    tiny = math.ldexp(1.0, -1022)
    probes += [Probe('subnormals kept', 'div', (tiny, 2.0), (tiny / 2,)),
               Probe('subnormals kept', 'div', (SMALLEST, 2.0), (SMALLEST / 2,)),
               Probe('subnormals kept', 'add', (SMALLEST, SMALLEST), (SMALLEST + SMALLEST,)),
               Probe('subnormals kept', 'mul', (tiny, 0.5), (tiny * 0.5,))]
    return probes


def ulp_probes() -> list[Probe]:
    """``EngineMath_Ulp`` (design 4.8): every power of two from 2^0 to 2^1023, one ulp either side, the largest double,
    and the domain fault below 1."""
    probes: list[Probe] = []
    for k in range(1024):
        power = math.ldexp(1.0, k)
        for x in (math.nextafter(power, 0.0), power, math.nextafter(power, math.inf)):
            if x >= 1.0 and math.isfinite(x):
                probes.append(Probe('Ulp', 'ulp', (x,), (math.ulp(x),)))
    probes.append(Probe('Ulp', 'ulp', (LARGEST,), (math.ulp(LARGEST),)))
    probes += [Probe('Ulp domain', 'ulp', (x,), (), MATH_FAULT)
               for x in (math.nextafter(1.0, 0.0), 0.5, 0.0, -0.0, -1.0, SMALLEST, -LARGEST)]
    return probes


def plain_sum(terms: Sequence[float]) -> float:
    """The plain left-to-right sum from 0.0 (what a port without compensation would give)."""
    total = 0.0
    for term in terms:
        total += term
    return total


def sum_lists() -> list[tuple[float, ...]]:
    """The constructed lists of the sum port (design section 5, test 8; old text test 4)."""
    rng = random.Random(1974)
    lists: list[tuple[float, ...]] = [
        (), (5.0,), (-0.0,), (-0.0, -0.0, -0.0), (0.0, -0.0, -0.0), (1e16, 1.0, -1e16), (1e100, 1.0, -1e100, 1.0),
        (0.1,) * 10, (TWO_52 * 2, 1.0, 1.0, 1.0), (-1.5, 0.25, 1.25, -0.0), (1e-3, -1e9, 1e9, 3e-3, -2e-3),
        (27442.000000000007, -0.01, 0.01, 1e-7), (SMALLEST, SMALLEST, -SMALLEST),
    ]
    for _ in range(60):
        size = rng.randint(3, 12)
        lists.append(tuple(rng.choice((rng.uniform(-1e6, 1e6), rng.uniform(-1, 1) * 10.0 ** rng.randint(-5, 15),
                                       -0.0, float(rng.randint(-10 ** 6, 10 ** 6)))) for _ in range(size)))
    return lists


def sum_probes() -> list[Probe]:
    """``EngineMath_Sum`` against CPython's ``sum()`` of each float list."""
    return [Probe('compensated sum', 'sum', terms, (float(sum(terms)),)) for terms in sum_lists()]


def accumulate_probes() -> list[Probe]:
    """``EngineMath_Accumulate`` against ``itertools.accumulate``: plain sums whose first total is the first term."""
    lists = [(-0.0,), (-0.0, 0.0), (1e16, 1.0, -1e16, 1.0), (0.1,) * 10, *sum_lists()[5:25]]
    return [Probe('plain accumulate', 'accumulate', terms, tuple(accumulate(terms))) for terms in lists if terms]


# Unit K-5a2: the exact cents and the legal set (EngineLegal), design sections 4.3 to 4.8 and 2.1a.
QUERIES: dict[str, int] = {'next': 1, 'below': 2, 'next_above': 3, 'at_or_below': 4, 'first_above': 5}
# EngineLegal's faults: a value outside its domain (LegalDomain) and allocation facts Python's exhaustion refuses.
LEGAL_FAULT = 20724
LEGAL_REFUSED = 20725
SMALL, NEAR_FLOOR, CLOSE_BRANCH = math.ldexp(1.0, -8), math.ldexp(1.0, -20), math.ldexp(1.0, 20)
SHORTCUT, LARGE, CENT_LIMIT = math.ldexp(1.0, 40), math.ldexp(1.0, 47), math.ldexp(1.0, 53)
# The closeness of the Roth layers' sum in allocation._layer_knots (a test reads it there), transported.
CLOSENESS = 1e-9
# EngineLegal_Constant 1 to 7, checked by hex at the start of every run that uses them.
CONSTANTS = (SMALL, NEAR_FLOOR, CLOSE_BRANCH, SHORTCUT, LARGE, CENT_LIMIT, CLOSENESS)
# The largest capacity refuse_large admits (design 4.4).
LARGEST_ADMITTED = 90071992547409.90625
ULPS = (-1, 0, 1)


def ulps_off(x: float, steps: int) -> float:
    """``x`` moved ``steps`` doubles up (or down when negative)."""
    for _ in range(abs(steps)):
        x = math.nextafter(x, math.inf if steps > 0 else -math.inf)
    return x


def outside_knot(at: float) -> bool:
    """Whether a knot lies outside EngineLegal's domain: below 0, or 100 times it past 2^53 exactly (at or above 2^47
    first, so no product overflows)."""
    return at < 0 or (at >= SMALL and (at >= LARGE or Fraction(at) * 100 > CENT_LIMIT))


def cent_probe(check: str, at: float, near: float, low: float, high: float) -> Probe:
    """``EngineLegal_CentOf`` against ``cent_of``: found (1 or 0), then the cent; outside the domain, LegalDomain."""
    operands = (at, near, low, high)
    if outside_knot(at) or near < NEAR_FLOOR:
        return Probe(check, 'centof', operands, (), LEGAL_FAULT)
    cent = cent_of(at, near, low, high)
    return Probe(check, 'centof', operands, (_flag(cent is not None), float(cent or 0)))


def edge_probe(check: str, at: float, left: bool, cent: int | None) -> Probe:
    """``EngineLegal_EdgePair`` against ``edge_pair``: the cent below and the cent above."""
    operands = (at, _flag(left), _flag(cent is not None), float(cent or 0))
    if (cent is None and outside_knot(at)) or (cent is not None and not 0 <= cent < CENT_LIMIT):
        return Probe(check, 'edgepair', operands, (), LEGAL_FAULT)
    return Probe(check, 'edgepair', operands, edge_pair(at, left, cent))


def refuse_probe(check: str, capacity: float) -> Probe:
    """``EngineLegal_RefuseLarge`` against ``refuse_large``."""
    try:
        refuse_large(capacity)
        refused = False
    except DrawAboveCentLimit:
        refused = True
    return Probe(check, 'refuselarge', (capacity,), (_flag(refused),))


def sumsign_probe(check: str, terms: tuple[float, float, float, float]) -> Probe:
    """``EngineLegal_SumSign`` against the sign of the exact sum."""
    total = sum((Fraction(term) for term in terms), Fraction(0))
    return Probe(check, 'sumsign', terms, (float((total > 0) - (total < 0)),))


def answer(kind: str, x: float, legal: Legal) -> tuple[float, float]:
    """Python's answer to one legal-set query: found (1 or 0) and the request (0 for none), or the index."""
    if kind == 'first_above':
        return 1.0, float(bisect_left(legal.points, math.nextafter(x, math.inf)))
    above = math.nextafter(x, math.inf)
    found = {'next': lambda: next_legal_request(x, legal), 'below': lambda: legal_below(x, legal),
             'next_above': lambda: next_legal_request(above, legal),
             'at_or_below': lambda: legal_below(above, legal)}[kind]()
    return _flag(found is not None), 0.0 if found is None else found


def legal_probe(check: str, mandatory: float, capacity: float, adds: Sequence[float],
                queries: Sequence[tuple[str, float]]) -> Probe:
    """The legal set built by ``Legal.add`` in the order given, then asked: the points, then each answer."""
    operands = (mandatory, capacity, float(len(adds)), *adds, *(value for kind, x in queries for value in (QUERIES[kind], x)))
    if (mandatory < 0 or mandatory >= LARGE or capacity >= LARGE) or any(abs(x) >= LARGE for _, x in queries):
        return Probe(check, 'legal', operands, (), LEGAL_FAULT)
    legal = Legal(mandatory, capacity)
    for point in adds:
        legal.add(point)
    return Probe(check, 'legal', operands, (float(len(legal.points)), *legal.points,
                                            *(value for kind, x in queries for value in answer(kind, x, legal))))


def every_query(values: Sequence[float]) -> list[tuple[str, float]]:
    """Every kind of query at each value and one double either side, in order, each pair once."""
    seen: dict[tuple[str, int], tuple[str, float]] = {}
    for value in values:
        for steps in ULPS:
            x = ulps_off(value, steps)
            for kind in QUERIES:
                seen.setdefault((kind, bits(x)), (kind, x))
    return list(seen.values())


def allocation(mandatory: float, broker_low: float, broker_high: float, traditional: float, traditional_high: float,
               capacity: float, roth: float) -> AllocationFacts:
    """Allocation facts with the fields exhaustion reads; the others are fixed and unread."""
    return AllocationFacts(broker_high - broker_low, traditional, roth, mandatory, 0.0, traditional, 0.0, 1, broker_low,
                           broker_high, traditional_high, capacity)


def exhaustion_probe(check: str, a: AllocationFacts, access: tuple[float, ...]) -> Probe:
    """``EngineLegal_Exhaustion`` against ``allocation.exhaustion``: the count, then each draw in order."""
    operands = (a.mandatory, a.broker_low, a.broker_high, a.traditional, a.traditional_high, a.capacity, a.roth, *access)
    try:
        points = exhaustion(a, access)
    except ValueError:
        return Probe(check, 'exhaustion', operands, (), LEGAL_REFUSED)
    return Probe(check, 'exhaustion', operands, (float(len(points)), *(point.draw for point in points)))


def _plain_test_wrong(wanted: int) -> list[tuple[float, float]]:
    """Knots where the plain-Double distance test ``|at - cent / 100| <= near`` and ``cent_of`` disagree (design 4.6)."""
    rng = random.Random(4_6)
    found: list[tuple[float, float]] = []
    while len(found) < wanted:
        k = rng.randrange(10 ** 12, 9 * 10 ** 15)
        near = rng.choice((1e-6, reprice_threshold(k / 100)))
        edge = float(Fraction(k, 100) + rng.choice((1, -1)) * Fraction(near))
        for steps in range(-3, 4):
            at = ulps_off(edge, steps)
            if (abs(at - round(Fraction(at) * 100) / 100) <= near) != (cent_of(at, near, 0.0, LARGEST_ADMITTED)
                                                                     is not None):
                found.append((at, near))
                break
    return found


def cent_cases() -> list[tuple[str, float, float, float, float]]:
    """The constructed knots of design 4.7: (check, at, near, low, high)."""
    high = LARGEST_ADMITTED
    cases: list[tuple[str, float, float, float, float]] = []
    for whole in (0.0, 1.0, 1000.0, 27442.0, 1e10, math.ldexp(1.0, 46), 90071992547409.0):
        for eighths in (1, 3, 5, 7):
            for steps in ULPS:
                # A near of 2^-7 puts both cents beside a tie within reach, so the even one is the answer.
                for near in (1e-6, math.ldexp(1.0, -7)):
                    cases.append(('CentOf rounding tie', ulps_off(whole + eighths / 8, steps), near, 0.0, high))
    for quarters in (1, 4001, 109768, 4000003, 2 ** 34 + 2):
        for near in (math.ldexp(1.0, -19), math.ldexp(1.0, -17)):
            for sign in (1, -1):
                for steps in ULPS:
                    cases.append(('CentOf distance boundary', ulps_off(quarters / 4 + sign * near, steps), near, 0.0, high))
    cases += [('CentOf plain test wrong', at, near, 0.0, high) for at, near in _plain_test_wrong(6)]
    for k in (100000, 2744200, 10 ** 12, 100 * 2 ** 46, 9007199254740990):
        cent = k / 100
        near = reprice_threshold(cent)
        for steps in (-8, -2, 0, 2, 8):
            cases.append(('CentOf ulps off a cent', ulps_off(cent, steps), near, 0.0, high))
        cases.append(('CentOf outside the range', cent, near, math.nextafter(cent, math.inf), high))
        cases.append(('CentOf outside the range', cent, near, 0.0, math.nextafter(cent, 0.0)))
    for at in (SMALL, math.nextafter(SMALL, 0.0), math.nextafter(SMALL, 1.0), 0.0, -0.0, SMALLEST, 0.0049, 0.005,
               *(ulps_off(math.ldexp(1.0, power) / 100, steps) for power in (31, 52, 53) for steps in (-1, 0, 1)),
               *(ulps_off(math.ldexp(1.0, 46), steps) for steps in ULPS), high, math.nextafter(high, math.inf)):
        cases.append(('CentOf branch and bound', at, 1e-6, 0.0, high))
    cases += [('CentOf domain', at, near, 0.0, high)
              for at, near in ((-SMALLEST, 1e-6), (-1.0, 1e-6), (LARGE, 1e-6), (1.0, math.ldexp(1.0, -21)))]
    return cases


def constants_probe() -> Probe:
    """EngineLegal's constants by hex, the closeness set first (the first probe of every K-5a2 run)."""
    return Probe('constants', 'constants', (CLOSENESS,), CONSTANTS)


def cent_constructed() -> list[Probe]:
    """The constructed probes of the exact cents (design 4.7): CentOf, EdgePair, RefuseLarge and SumSign."""
    probes = [cent_probe(check, at, near, low, high) for check, at, near, low, high in cent_cases()]
    for check, at, near, low, high in cent_cases():
        if not outside_knot(at) and near >= NEAR_FLOOR:
            cent = cent_of(at, near, low, high)
            probes += [edge_probe('EdgePair', at, left, cent) for left in (True, False)]
            probes.append(edge_probe('EdgePair between cents', at, True, None))
    probes += [edge_probe('EdgePair cent bound', 1.0, left, cent)
               for cent in (2 ** 53 - 1, 2 ** 53, 0, 1) for left in (True, False)]
    probes += [refuse_probe('RefuseLarge', capacity) for capacity in (
        *(ulps_off(SHORTCUT, steps) for steps in ULPS), *(ulps_off(LARGE, steps) for steps in ULPS),
        *(ulps_off(LARGEST_ADMITTED, steps) for steps in range(-3, 4)), SMALLEST, -0.0, 0.0, -1.0, 1e12, LARGEST,
        -LARGEST)]
    rng = random.Random(1997)
    signs = [(1.0, -1.0, 0.0, 0.0), (1.0, math.ldexp(1.0, -60), -1.0, 0.0), (1e16, 1.0, -1e16, -1.0),
             (0.1, 0.2, -0.3, 0.0), (0.0, -0.0, 0.0, -0.0), (-SMALLEST, 0.0, 0.0, 0.0)]
    for _ in range(40):
        a = rng.uniform(-1e6, 1e6)
        b = -a * (1 + rng.choice((0.0, 2 ** -52, -(2 ** -52))))
        signs.append((a, b, rng.uniform(-1, 1) * 2.0 ** rng.randint(-60, -20), rng.choice((0.0, 1e-30, -1e-30))))
    probes += [sumsign_probe('SumSign', terms) for terms in signs]
    return probes


def set_constructed() -> list[Probe]:
    """The constructed probes of the legal set and the exhaustion points (design 4.5, 4.7, 4.8 and 2.1a)."""
    return legal_set_probes() + exhaustion_cases()


def legal_set_probes() -> list[Probe]:
    """Legal sets built out of order, with repeats, points outside [M, C], signed zeros and growth past 16 points."""
    rng = random.Random(2_1)
    many = [round(rng.uniform(100.0, 5000.0), 2) for _ in range(40)]
    sets = [
        ('legal set: signed zero, C = -0.0', -0.0, -0.0, (0.0, -0.0)),
        ('legal set: signed zero, C > 0', -0.0, 10.5, (0.0, -0.0, 3.25, 10.5, 11.0)),
        ('legal set: signed zero, -0.0 listed first', 0.0, 10.5, (-0.0, 0.0, 0.5)),
        ('legal set: out of order', 100.0, 5000.0, (4999.99, 100.0, 250.5, 99.99, 5000.01, 250.5, 1000.0, 5000.0)),
        ('legal set: past 16 points', 100.0, 5000.0, tuple(many)),
        ('legal set: C below M', 50.0, 20.0, (30.0, 50.0)),
        ('legal set: a forced distribution off the dollar', 100.25, 5000.5, (250.75, 4999.99, 100.25)),
        ('legal set: a large scale', 1e13, LARGEST_ADMITTED, (LARGEST_ADMITTED, 1e13 + 0.25, 2e13 + 0.01)),
    ]
    probes: list[Probe] = []
    for check, mandatory, capacity, adds in sets:
        values = [mandatory, capacity, *adds, *(math.floor(point) + 0.5 for point in adds)]
        probes.append(legal_probe(check, mandatory, capacity, adds, every_query(values)))
    probes.append(legal_probe('legal set: domain', 0.0, 10.0, (), (('next', LARGE),)))
    probes.append(legal_probe('legal set: domain', -1.0, 10.0, (), ()))
    return probes


def exhaustion_cases() -> list[Probe]:
    """Exhaustion points on constructed facts: the order, each Roth layer, the capacity hold, the closeness (1e-9 below
    2^20 of capacity, 8 ulp above) and each refusal."""
    base = allocation(500.0, 500.0, 40500.0, 90000.0, 130000.0, 150000.0, 20000.0)
    probes = [exhaustion_probe('exhaustion', base, ()),
              exhaustion_probe('exhaustion: layers', base, (5000.0, 10000.0, 5000.0)),
              exhaustion_probe('exhaustion: brokerage first', allocation(0.0, 90000.0, 130000.0, 90000.0, 130000.0,
                                                                         150000.0, 20000.0), (20000.0,)),
              exhaustion_probe('exhaustion: amounts off the dollar', allocation(500.25, 500.25, 40500.75, 90000.5,
                                                                                130001.0, 150000.25, 19999.25),
                               (5000.125, 14999.125)),
              exhaustion_probe('exhaustion: signed zero', allocation(-0.0, -0.0, -0.0, -0.0, -0.0, -0.0, -0.0), ()),
              exhaustion_probe('exhaustion: a negative layer', base, (25000.0, -5000.0)),
              exhaustion_probe('exhaustion: not ascending', allocation(600.0, 500.0, 40500.0, 90000.0, 130000.0,
                                                                       150000.0, 20000.0), ())]
    for capacity in (ulps_off(CLOSE_BRANCH, steps) for steps in (-1, 0, 1)):
        roth = 2000.0
        a = allocation(0.0, 0.0, 0.0, 0.0, capacity - roth, capacity, roth)
        for off in (1e-9, 2e-9, -2e-9, 8 * math.ulp(capacity), 9 * math.ulp(capacity)):
            access = (500.0, 1500.0 + off)
            probes.append(exhaustion_probe('exhaustion: closeness and capacity hold', a, access))
    return probes


def _recording(store: dict[str, list[tuple[Any, ...]]], sets: dict[int, tuple[Legal, list[float], list[float]]]
               ) -> ExitStack:
    """Patch the walk's cent procedures to record each call into ``store`` by name, and each legal set's points added
    and draws asked into ``sets`` by the set's identity (each set is kept alive there, so no identity is reused)."""
    stack = ExitStack()
    added = Legal.add

    def add(self: Legal, point: float) -> None:
        sets.setdefault(id(self), (self, [], []))[1].append(point)
        added(self, point)

    def asked(function: Callable[[float, Legal], float | None]) -> Callable[[float, Legal], float | None]:
        def lookup(x: float, legal: Legal) -> float | None:
            sets.setdefault(id(legal), (legal, [], []))[2].append(x)
            return function(x, legal)
        return lookup

    def kept(name: str, function: Callable[..., Any]) -> Callable[..., Any]:
        def call(*arguments: Any) -> Any:
            store.setdefault(name, []).append(arguments)
            return function(*arguments)
        return call

    stack.enter_context(patch.object(Legal, 'add', add))
    for module in (funding_direct, funding):
        stack.enter_context(patch.object(module, 'next_legal_request', asked(next_legal_request)))
    stack.enter_context(patch.object(funding_direct, 'legal_below', asked(legal_below)))
    for name, function in (('cent_of', cent_of), ('edge_pair', edge_pair), ('refuse_large', refuse_large),
                           ('first_root_after', first_root_after), ('reprice_threshold', reprice_threshold)):
        stack.enter_context(patch.object(funding_direct, name, kept(name, function)))
    for module in (funding_direct, funding):
        stack.enter_context(patch.object(module, 'exhaustion', kept('exhaustion', exhaustion)))
    year_scale = funding_direct.year_scale

    def scaled(facts: Any) -> float:
        """The year scale the walk takes of these facts, kept with them."""
        store.setdefault('year_scale', []).append((float(facts.allocation.capacity), float(facts.cash.cash_income),
                                                   float(facts.cash.required_spending)))
        return year_scale(facts)

    stack.enter_context(patch.object(funding_direct, 'year_scale', scaled))
    return stack


def _exact(value: Any) -> Any:
    """A key that tells every double apart by its bits (-0.0 from 0.0), through tuples and dataclasses."""
    if isinstance(value, float):
        return ('float', bits(value))
    if isinstance(value, tuple):
        return tuple(_exact(item) for item in value)
    if isinstance(value, AllocationFacts):
        return tuple(_exact(getattr(value, name)) for name in AllocationFacts.__slots__)
    return value


def distinct(calls: Sequence[tuple[Any, ...]], size: int | None = None) -> list[tuple[Any, ...]]:
    """The calls in first-met order, each once by the bits of its first ``size`` arguments (all when None)."""
    found: dict[Any, tuple[Any, ...]] = {}
    for call in calls:
        found.setdefault(_exact(tuple(call[:size])), call)
    return list(found.values())


def population_years() -> list[tuple[str, schedule_cases.Year]]:
    """The years walked for the population probes: every recorded year, the constructed years of ``schedule_cases``,
    the kept seeds of ``walk_seeds.json`` and the seeds of the 10,000 each walk fix was found on (design 5, test 2)."""
    import seeded_cases as seeded
    years = [('recorded', year) for year in schedule_cases.all_years()]
    years += [('constructed', year) for year in schedule_cases.constructed()]
    for entry in json.loads(SEEDS.read_text(encoding='utf-8'))['seeds']:
        years.append(('kept seed', seeded.build(seeded.Recipe.from_json(entry['recipe'])).year))
    for seed in REGRESSION_SEEDS:
        case = seeded.generate(seed)
        if case is not None:
            years.append(('regression seed', case.year))
    return years


@cache
def population_calls() -> tuple[dict[str, list[tuple[Any, ...]]], list[tuple[Legal, list[float], list[float]]],
                                Counter[str]]:
    """Walk every population year once, recording the calls of the walk's cent procedures by name, each pass's legal
    set with the points added and the draws asked, and the years walked by population (and the reviews met)."""
    store: dict[str, list[tuple[Any, ...]]] = {}
    sets: dict[int, tuple[Legal, list[float], list[float]]] = {}
    walked: Counter[str] = Counter()
    # The years are built first: building a seeded case walks it too (and keeps what it built), so recording while
    # building would add calls on the first run only.
    years = population_years()
    with _recording(store, sets):
        for population, year in years:
            walked[population] += 1
            try:
                solve_funding(year.tax, year.income, year.cash, exact=year.exact)
            except NeedsReview:
                walked[f'{population} needing review'] += 1
    return store, list(sets.values()), walked


def cent_population() -> list[Probe]:
    """The cent probes the Python walk meets on the populations (design 4.7): each knot it asked a cent of, with one
    double either side, each edge pair and each capacity, once by their bits."""
    store, _, _ = population_calls()
    probes: list[Probe] = []
    for at, near, low, high in distinct(store.get('cent_of', [])):
        probes += [cent_probe('population: CentOf', ulps_off(at, steps), near, low, high) for steps in ULPS]
    probes += [edge_probe('population: EdgePair', *call) for call in distinct(store.get('edge_pair', []))]
    probes += [refuse_probe('population: RefuseLarge', *call) for call in distinct(store.get('refuse_large', []))]
    return probes


def set_population() -> list[Probe]:
    """The legal-set probes the Python walk meets on the populations (design 4.7): each year's exhaustion points, and
    each pass's legal set with every draw it asked and every listed point, M and C, each with one double either side
    and every query, once by M, C and the points added."""
    store, sets, _ = population_calls()
    probes = [exhaustion_probe('population: exhaustion', a, tuple(access))
              for a, access in distinct(store.get('exhaustion', []))]
    passes = [(legal.mandatory, legal.capacity, tuple(adds), legal, asked) for legal, adds, asked in sets]
    for _, _, adds, legal, asked in distinct(passes, size=3):
        values = [*asked, legal.mandatory, legal.capacity, *legal.points]
        probes.append(legal_probe('population: legal set', legal.mandatory, legal.capacity, adds, every_query(values)))
    return probes


def cent_branches(probes: Sequence[Probe]) -> Counter[str]:
    """How many CentOf probes in the domain reach each branch of design 4.4: the small branch, a rounding tie, a cent
    outside the range, g = 0 (100 at rounds to the cent itself) and the distance boundary (equal to 100 near)."""
    reached: Counter[str] = Counter()
    for probe in probes:
        if probe.op != 'centof' or probe.status:
            continue
        at, near, low, high = probe.operands
        if at < SMALL:
            reached['small'] += 1
            continue
        hundredths = Fraction(at) * 100
        cent = round(hundredths)
        if hundredths - math.floor(hundredths) == Fraction(1, 2):
            reached['tie'] += 1
        if not low <= cent / 100 <= high:
            reached['outside'] += 1
            continue
        if float(hundredths) == cent:
            reached['g = 0'] += 1
        if abs(hundredths - cent) == 100 * Fraction(near):
            reached['boundary'] += 1
    return reached


def cent_probes() -> list[Probe]:
    """The exact-cent probes of K-5a2: the constants first, then the constructed probes, then the populations'."""
    return [constants_probe(), *cent_constructed(), *cent_population()]


def set_probes() -> list[Probe]:
    """The legal-set probes of K-5a2: the constants first, then the constructed probes, then the populations'."""
    return [constants_probe(), *set_constructed(), *set_population()]


def k5a1_probes() -> list[Probe]:
    """Every probe K-5a1 builds: the host, then Ulp, the sum and the plain accumulate."""
    return host_probes() + ulp_probes() + sum_probes() + accumulate_probes()


def expected_ledger(probes: Sequence[Probe]) -> dict[Key, float]:
    """Python's answers as ledger values: field 1 the status, field 2 each value under output 1 and up."""
    rows: dict[Key, float] = {}
    for number, probe in enumerate(probes, 1):
        rows[(0, 0, number, 1)] = float(probe.status)
        if not probe.status:
            for output, value in enumerate(probe.expected, 1):
                rows[(0, output, number, 2)] = value
    return rows


def write_probes(out: Path, probes: Sequence[Probe]) -> Manifest:
    """Write the manifest, ``probes.txt`` and ``expected.txt`` of a ``legal``-mode run into ``out``."""
    folder = fixture_folder(out)
    manifest = Manifest('legal', fields_digest(PROBE_FIELDS), {'probes': len(probes)})
    write_manifest(folder, manifest)
    (folder / 'probes.txt').write_text(
        f'count {len(probes)}\n' + ''.join(
            f'{OPS[probe.op]} {len(probe.operands)}' + ''.join(f' {encode(value)}' for value in probe.operands) + '\n'
            for probe in probes), encoding='ascii')
    write_ledger(folder / 'expected.txt', expected_ledger(probes))
    return manifest



# Unit K-5b1: the walk's year scale, reprice threshold and constants (EngineWalk), and two of K-4's five additions for
# the walk (design section 0): the public root of the schedules (EngineSchedule_FirstRootAfter, which reports VBA's
# SignedZero refusal to its caller) and the exception class of each quote status (EngineSchedule_StatusClass).
# The walk's own constants, checked by hex at the start of every walk run: the threshold's branch point 2^30, the
# ulps of the scale (REPRICE_ULPS) and the step budget.
WALK_CONSTANTS = (math.ldexp(1.0, 30), float(funding_direct.REPRICE_ULPS), float(funding_direct.STEP_BUDGET))
# Python's exception class of each quote status, as EngineSchedule_StatusClass numbers it: none, ValueError,
# NeedsReview, or a refusal only VBA makes. A status the kernel does not have is a fault of EngineSchedule.
STATUS_CLASS = {'priced': 0, 'ValueError': 1, 'NeedsReview': 2, 'VBA only': 3}
SCHEDULE_FAULT = 20720
# EngineWalk's own fault (WalkDomain): a constant it does not number.
WALK_FAULT = 20728
THRESHOLD_BRANCH = math.ldexp(1.0, 30)
# A quote status Python raises as two exception classes, named: NeedsReviewOwned is a NeedsReview where
# quote_local refuses owned brokerage ('Owned brokerage is priced in exact decimals ...') and a plain ValueError
# where quote refuses a draw that is not an exact decimal ('An owned brokerage sale requires an exact decimal
# request.'). EngineSchedule_StatusClass classes it NeedsReview. The walk never meets it: owned brokerage is
# refused as NotPorted before the walk (design 2.2).
MIXED_STATUSES = {15: ('NeedsReview', 'ValueError')}


def status_classes() -> dict[int, int]:
    """Each quote status of K-4 (``engine_quote_fixture.STATUS_NAMES``) by Python's class: the reviews are named
    NeedsReview, the VBA-only ones are ``VBA_ONLY_STATUSES``, every other one is a ValueError. The class of a status
    in ``MIXED_STATUSES`` is the first Python raises it as; it is raised as the others too, named there."""
    import engine_quote_fixture
    classes = {0: STATUS_CLASS['priced']}
    for code, name in engine_quote_fixture.STATUS_NAMES.items():
        if code in engine_quote_fixture.VBA_ONLY_STATUSES:
            classes[code] = STATUS_CLASS['VBA only']
        else:
            classes[code] = STATUS_CLASS['NeedsReview' if name.startswith('NeedsReview') else 'ValueError']
    return classes


def vba_refuses_root(v: float, s: float, q: float) -> bool:
    """Whether K-4's root refuses SignedZero: a zero slope (either sign) with a curvature that is not zero and two
    real roots apart, whose order Python reads from the sign of that zero (copysign) and VBA cannot."""
    if q == 0.0 or s != 0.0:
        return False
    inside = s * s - 4.0 * q * v
    return inside >= 0.0 and math.sqrt(inside) != 0.0


def root_probe(check: str, v: float, s: float, q: float, after: float, prior: int = 0) -> Probe:
    """``EngineSchedule_FirstRootAfter`` against ``first_root_after``, asked with the quote's status at ``prior``:
    found, the root (0 for none), 1 when VBA refuses SignedZero (named, counted: Python answers there), and the
    quote's status after the call, which must still be ``prior`` (the walk's roots leave the quote's status as it
    was)."""
    operands = (v, s, q, after, float(prior))
    if vba_refuses_root(v, s, q):
        return Probe(check, 'firstroot', operands, (0.0, 0.0, 1.0, float(prior)))
    root = first_root_after(v, s, q, after)
    return Probe(check, 'firstroot', operands,
                 (_flag(root is not None), 0.0 if root is None else root, 0.0, float(prior)))


def scale_probe(check: str, capacity: float, cash_income: float, required_spending: float) -> Probe:
    """``EngineWalk_YearScale`` against ``funding_direct.year_scale``'s rule: the largest of capacity and the sizes of
    cash income and required spending, the first kept on a tie."""
    return Probe(check, 'yearscale', (capacity, cash_income, required_spending),
                 (max(capacity, abs(cash_income), abs(required_spending)),))


def threshold_probe(check: str, scale: float) -> Probe:
    """``EngineWalk_RepriceThreshold`` against ``reprice_threshold`` for every finite scale, negative ones included
    (the transport carries finite scales only)."""
    return Probe(check, 'threshold', (scale, REPRICE), (reprice_threshold(scale),))


def walk_constructed() -> list[Probe]:
    """The constructed probes of the walk's scale, threshold and root, and of the status classes (design 4.7, 4.8)."""
    probes = [Probe('walk constants', 'walkconstants', (), WALK_CONSTANTS)]
    classes = status_classes()
    probes += [Probe('status class', 'statusclass', (float(code),), (float(kind),)) for code, kind in classes.items()]
    probes += [Probe('status class', 'statusclass', (float(code),), (), SCHEDULE_FAULT)
               for code in (-1, max(classes) + 1)]
    probes += [Probe('walk constant', 'walkconstant', (float(which),), (value,))
               for which, value in enumerate(WALK_CONSTANTS, 1)]
    probes += [Probe('walk constant', 'walkconstant', (float(which),), (), WALK_FAULT)
               for which in (0, len(WALK_CONSTANTS) + 1)]
    for scale in (*(ulps_off(THRESHOLD_BRANCH, steps) for steps in (-2, -1, 0, 1, 2)),
                  *(ulps_off(CLOSE_BRANCH, steps) for steps in ULPS), 0.0, -0.0, SMALLEST, 1.0, 1e6, 1e10, 3.3e13,
                  8.6e9, LARGEST_ADMITTED, CENT_LIMIT, LARGEST, -5.0):
        probes.append(threshold_probe('reprice threshold', scale))
    # Negative scales: year_scale never gives one below -0.0, but the threshold holds Python's answer for them too.
    for scale in (*(-ulps_off(THRESHOLD_BRANCH, steps) for steps in (-1, 0, 1)), -math.ldexp(1.0, 40), -3.3e13,
                  -1e300, -LARGEST):
        probes.append(threshold_probe('reprice threshold: negative scale', scale))
    for triple in ((5.0, 5.0, 5.0), (5.0, -5.0, 5.0), (-0.0, 0.0, 0.0), (0.0, -0.0, -0.0), (-0.0, -0.0, -0.0),
                   (0.0, -3.0, 2.0), (1e6, -2e6, 1.5e6), (1e6, 2e6, -2e6), (2.0, -0.0, 1.0), (LARGEST, -LARGEST, 0.0)):
        probes.append(scale_probe('year scale', *triple))
    roots = [
        ('root: linear', -5.0, 2.0, 0.0, 0.0), ('root: linear', 0.0, 1.0, 0.0, 0.0), ('root: linear', 5.0, 2.0, 0.0, 0.0),
        ('root: linear', -5.0, 2.0, 0.0, 2.5), ('root: linear', -5.0, 2.0, 0.0, -3.0), ('root: flat', -1.0, 0.0, 0.0, 0.0),
        ('root: flat', -1.0, -0.0, 0.0, 0.0), ('root: two roots', 6.0, -5.0, 1.0, 0.0),
        ('root: two roots', 6.0, -5.0, 1.0, 2.0), ('root: two roots', 6.0, -5.0, 1.0, 2.5),
        ('root: two roots', 6.0, -5.0, 1.0, 3.0), ('root: two roots', -6.0, 1.0, 1.0, 0.0),
        ('root: two roots', 6.0, 5.0, -1.0, 0.0), ('root: two roots', -6.0, 5.0, -1.0, 0.0),
        ('root: none real', 1.0, 0.5, 1.0, 0.0), ('root: double root', 1.0, -2.0, 1.0, 0.0),
        ('root: half is zero', 0.0, 0.0, 1.0, 0.0), ('root: half is zero', 0.0, -0.0, -1.0, -1.0),
        ('root: cancellation', 1e-20, -1e10, 1e-10, 0.0), ('root: cancellation', -1e-9, 1e-12, -3e-16, 0.0),
        ('root: large scale', -3.3e13, 0.75, 1e-12, 0.0), ('root: tiny', -SMALLEST, 1.0, 0.0, 0.0),
        ('root: signed zero slope', -1.0, 0.0, 1.0, 0.0), ('root: signed zero slope', -1.0, -0.0, 1.0, 0.0),
        ('root: signed zero slope', 4.0, 0.0, -1.0, 0.0), ('root: signed zero slope', 1.0, 0.0, 1.0, 0.0),
    ]
    probes += [root_probe(check, v, s, q, after) for check, v, s, q, after in roots]
    # The quote's status is left as it was: a root asked while the quote holds a review or VBA's own refusal, on a
    # piece VBA prices and on one it refuses SignedZero (reported through signedZero even then).
    kept = [(13, 6.0, -5.0, 1.0, 0.0), (18, -5.0, 2.0, 0.0, 0.0), (13, -1.0, 0.0, 1.0, 0.0),
            (18, 4.0, -0.0, -1.0, 0.0)]
    probes += [root_probe('root: status kept', v, s, q, after, prior) for prior, v, s, q, after in kept]
    return probes


def walk_population() -> list[Probe]:
    """The probes the Python walk meets on the populations: each root it asked of a piece (with ``v - PAYING``), each
    year scale and each scale it took a threshold of, once by their bits."""
    store, _, _ = population_calls()
    probes = [root_probe('population: root', *call) for call in distinct(store.get('first_root_after', []))]
    probes += [scale_probe('population: year scale', *call) for call in distinct(store.get('year_scale', []))]
    probes += [threshold_probe('population: reprice threshold', *call)
               for call in distinct(store.get('reprice_threshold', []))]
    return probes


def walk_probes() -> list[Probe]:
    """The probes of K-5b1: the constructed probes, then the populations'."""
    return [*walk_constructed(), *walk_population()]


# Unit K-5b, the walk core (EngineWalk's pass), design sections 2, 3.2 and 5. A walk is exported with what it read
# and what it did: in mode ``table`` the replay of its two quotes keyed by (draw, side), in mode ``funding`` the year's
# facts vector (K-4's transport) and its Roth access layers; with each, the pass Python ran.
WALK_END = {'selected': 0, 'review': 1, 'refused': 2, 'fault': 3}
WALK_RULES = {'MissedKnot': 1, 'StepBudget': 2, 'NoProgress': 3, 'UnknownShape': 4}
# The site that raised a review, from its message (funding_direct._Pass), as EngineWalk's detail codes.
WALK_DETAILS: tuple[tuple[str, int], ...] = (
    (r' reprices to ', 1), (r'^the legal request \S+ below \S+ pays by ', 2), (r' pay as well: a second move down$', 3),
    (r'^the listed request \S+ pays and the walk passed it$', 4), (r' does not advance$', 5),
    (r'^the legal request after ', 6), (r'^more than \d+ local quotes$', 7), (r'^the plain quote cannot price ', 8),
    (r'^the schedules cannot describe the margin at ', 9))
WALK_KINDS = {'zero': 1, 'candidate': 2, 'below': 3, 'edge': 4, 'best': 5, 'listed': 6, 'local': 7}
# The refusals only VBA makes, as EngineWalk's codes: K-4's NotPorted and SignedZero statuses, and DrawAboveCentLimit.
WALK_REFUSALS = {'NotPorted': 17, 'SignedZero': 18, 'DrawAboveCentLimit': 19}
# The fault a part of the walk not built yet ends a pass with (K-5b's, for the parts K-5c built: since K-5c no part
# raises it, and the receipt still counts it apart, expected 0), and a draw the replay table does not hold.
WALK_NOT_BUILT = 20726
TABLE_MISS = 20727
# The parts of the pass unit K-5c built that a walk reaches, named so the walks that hold each are counted: the
# judgement of a declared jump (with its edge cents and the capacity rules), and best failed.
K5C_PARTS = ('a declared jump', 'best failed')
# The receipt a walk run writes, in order.
WALK_RECEIPT = ('walks', 'selected', 'review', 'refused', 'fault', 'not_built', 'lookup_misses', 'walk_signed_zero')


@dataclass(frozen=True)
class Walk:
    """One pass as Python ran it: what the VBA walk reads (``header``: the year's facts in mode ``table``, its convert
    flag and Roth access layers; ``table``: the replay of its quotes; ``vector``: K-4's facts vector in mode
    ``funding``), and the end Python reached, as the ledger values EngineWalk must write. ``part`` names the part of
    the pass unit K-5c built that the walk reaches ('' for none); ``signed_zero`` is True for a walk VBA refuses at a
    root of its own (SignedZero, counted, named: Python walks it)."""

    name: str
    header: tuple[float, ...]
    table: tuple[tuple[int, tuple[float, ...]], ...]
    vector: tuple[float, ...]
    rows: tuple[tuple[tuple[int, int], float], ...]
    part: str = ''
    signed_zero: bool = False
    # How often Python's pass asked ``found`` (the paying request confirmed), and how often with no legal request
    # below it; not exported, kept to hold an equivalent mutant of ConfirmPaying.
    found_asked: int = 0
    found_without_below: int = 0


@dataclass
class _Ran:
    """What the recorder kept of one pass: the pass object, whether it reached best failed, the selection, how
    often ``found`` was asked (and how often with no legal request below), and whether a root the walk asked is one
    VBA refuses (SignedZero), where VBA's pass ends."""

    walked: Any = None
    best: bool = False
    selection: Any = None
    found_asked: int = 0
    found_without_below: int = 0
    signed_zero: bool = False


def review_detail(message: str) -> int:
    """The detail code of a review, by the site whose message it carries; a message no site writes is refused."""
    codes = [code for pattern, code in WALK_DETAILS if re.search(pattern, message)]
    if len(codes) != 1:
        raise ValueError(f'No one walk site writes the review {message!r}.')
    return codes[0]


def _fault_code(error: Exception) -> int:
    """A ValueError a quote raised, as K-4's status code (``engine_quote_fixture.status_of``)."""
    import engine_quote_fixture
    return engine_quote_fixture.status_of(error)


def outcome_rows(ran: _Ran, error: Exception | None, convert: bool) -> tuple[tuple[tuple[int, int], float], ...]:
    """The ledger values ((item, field number), value) of one pass: how it ended and, for a selection or a review, the
    listed points, the 15 counters and the trace. A pass at a root VBA refuses (``ran.signed_zero``) ends refused
    SignedZero there, whatever Python went on to do; a refusal or a fault writes its code and the convert flag
    only."""
    field_of = {name.split('!', 1)[1]: number for number, name in enumerate(WALK_FIELDS, 1)}
    rows: list[tuple[tuple[int, int], float]] = []

    def put(item: int, name: str, value: float) -> None:
        """Add one ledger value of this pass."""
        rows.append(((item, field_of[name]), float(value)))

    if ran.signed_zero:
        put(0, 'end', WALK_END['refused'])
        put(0, 'code', WALK_REFUSALS['SignedZero'])
        put(0, 'convert', _flag(convert))
        return tuple(rows)
    if isinstance(error, funding_direct.WalkNeedsReview):
        put(0, 'end', WALK_END['review'])
        put(0, 'code', WALK_RULES[error.rule])
        put(0, 'piece', error.piece)
        put(0, 'detail', review_detail(error.detail))
    elif error is not None:
        if isinstance(error, DrawAboveCentLimit):
            put(0, 'end', WALK_END['refused'])
            put(0, 'code', WALK_REFUSALS['DrawAboveCentLimit'])
        else:
            put(0, 'end', WALK_END['fault'])
            put(0, 'code', _fault_code(error))
        put(0, 'convert', _flag(convert))
        return tuple(rows)
    else:
        put(0, 'end', WALK_END['selected'])
        put(0, 'code', 0)
        put(0, 'draw', ran.selection.draw)
        put(0, 'lower', ran.selection.lower)
        put(0, 'funded', _flag(ran.selection.funded))
    put(0, 'convert', _flag(convert))
    walked = ran.walked
    put(0, 'points', len(walked.legal.points))
    for item, point in enumerate(walked.legal.points, 1):
        put(item, 'point', point)
    for name in WALK_COUNTERS:
        put(0, name, getattr(walked.counters, name))
    trace = walked.trace or []
    put(0, 'trace', len(trace))
    for item, (draw, side, kind) in enumerate(trace, 1):
        put(item, 'trace_draw', draw)
        put(item, 'trace_side', side)
        put(item, 'trace_kind', WALK_KINDS[kind])
    return tuple(rows)


def ran_walk(walk: Callable[..., Any], facts: Any, convert: bool, access: tuple[float, ...]
             ) -> tuple[_Ran, Exception | None, list[tuple[int, tuple[float, ...]]]]:
    """Run one pass of Python's walk with its trace kept, recording each quote it asked through the quotes in place
    now (the year's own, or a synthetic margin's): the plain margin as (0, (draw, margin)) and the local quote as
    (1, (draw, value, v, s, q, distance, the jump flag of each change)); a quote that raised as (2, (side, draw, K-4's
    status)). Notes the first root the walk asks that VBA refuses (SignedZero). Returns the pass, the error that ended
    it (or None) and the replay."""
    ran = _Ran()
    table: list[tuple[int, tuple[float, ...]]] = []
    plain, local = funding_direct.quote_cash, funding_direct.local_quote
    pass_init, best_failed = funding_direct._Pass.__init__, funding_direct._Pass.best_failed
    found, root = funding_direct._Pass.found, funding_direct.first_root_after

    def refused(side: int, draw: Any, error: ValueError) -> None:
        """Record a quote that raised, as its side, draw and K-4 status."""
        table.append((2, (float(side), float(draw), float(_fault_code(error)))))

    def priced(year: Any, draw: Any, convert: bool) -> Any:
        """Price a draw with the plain quote in place, recording its margin or its refusal."""
        try:
            found = plain(year, draw, convert)
        except ValueError as error:
            refused(0, draw, error)
            raise
        table.append((0, (float(draw), float(found.margin))))
        return found

    def described(year: Any, pos: float, convert: bool, side: int = 1) -> Any:
        """Describe the margin at a draw with the local quote in place, recording it or its refusal."""
        try:
            found = local(year, pos, convert, side)
        except ValueError as error:
            refused(1, pos, error)
            raise
        table.append((1, (float(pos), float(found.value), *map(float, found.piece), float(found.distance),
                          *(_flag(change.jump) for change in found.changes))))
        return found

    def kept(self: Any, *arguments: Any, **keywords: Any) -> None:
        """Start the pass as Python does and keep it."""
        pass_init(self, *arguments, **keywords)
        ran.walked = self

    def reached(self: Any) -> tuple[float, float]:
        """Note that the pass reached best failed, then run it."""
        ran.best = True
        return best_failed(self)

    def confirmed(self: Any, r: float) -> Any:
        """Count an ask of ``found`` (and one with no legal request below), then confirm as Python does."""
        ran.found_asked += 1
        ran.found_without_below += funding_direct.legal_below(r, self.legal) is None
        return found(self, r)

    def rooted(v: float, s: float, q: float, after: float) -> float | None:
        """Note a root VBA refuses (SignedZero), then find it as Python does."""
        ran.signed_zero = ran.signed_zero or vba_refuses_root(v, s, q)
        return root(v, s, q, after)

    error: Exception | None = None
    with patch.object(funding_direct, 'quote_cash', priced), patch.object(funding_direct, 'local_quote', described), \
            patch.object(funding_direct, 'first_root_after', rooted), \
            patch.object(funding_direct._Pass, '__init__', kept), \
            patch.object(funding_direct._Pass, 'best_failed', reached), \
            patch.object(funding_direct._Pass, 'found', confirmed):
        try:
            ran.selection = walk(facts, convert, access, keep_trace=True)
        except ValueError as raised:
            error = raised
    return ran, error, table


def k5c_part(ran: _Ran) -> str:
    """The part of the pass unit K-5c built that a pass reaches ('a declared jump' before 'best failed'), or ''."""
    if ran.walked is not None and ran.walked.counters.declared_jumps:
        return K5C_PARTS[0]
    if ran.best:
        return K5C_PARTS[1]
    return ''


def walk_of(name: str, ran: _Ran, error: Exception | None, convert: bool, header: Sequence[float],
            table: Sequence[tuple[int, tuple[float, ...]]], vector: Sequence[float] = ()) -> Walk:
    """One exported pass; an owned brokerage pass (no ``_Pass``) is refused, since the walk core does not walk it."""
    if ran.walked is None and not isinstance(error, DrawAboveCentLimit):
        raise ValueError(f'{name}: the pass ran no walk of the pieces (owned brokerage), which VBA refuses.')
    return Walk(name, tuple(header), tuple(table), tuple(vector), outcome_rows(ran, error, convert), k5c_part(ran),
                ran.signed_zero, ran.found_asked, ran.found_without_below)


def table_header(facts: Any, convert: bool, access: tuple[float, ...]) -> tuple[float, ...]:
    """The ``walk`` line of a table-mode walk: the allocation facts the walk reads (M, broker low and high,
    traditional, traditional high, C, Roth), cash income, required spending, PAYING, REPRICE, convert, the layers."""
    a, cash = facts.allocation, facts.cash
    return (a.mandatory, a.broker_low, a.broker_high, a.traditional, a.traditional_high, a.capacity, a.roth,
            float(cash.cash_income), float(cash.required_spending), funding_direct.PAYING, funding_direct.REPRICE,
            _flag(convert), *access)


def synthetic_walks() -> tuple[Walk, ...]:
    """Every walk of a synthetic margin the three classes of ``test_risk_funding_direct`` run (``SYNTHETIC`` counts
    their margins), in the order they run them, once by what the walk reads and how it ended."""
    return _synthetic()[0]


def synthetic_margins() -> int:
    """How many synthetic margins the three classes checked while their walks were recorded: the count their own
    ``tearDownModule`` prints (design 5, test 3)."""
    return _synthetic()[1]


@cache
def _synthetic() -> tuple[tuple[Walk, ...], int]:
    """The walks of ``synthetic_walks`` and the count of ``synthetic_margins``, from one run of the three classes."""
    import importlib
    from unittest import TestLoader, TestResult, TestSuite
    import walk_synthetic
    direct = importlib.import_module('test_risk_funding_direct')
    walks: dict[Any, Walk] = {}
    walk = funding_direct.walk

    def recording(facts: Any, convert: bool, access: tuple[float, ...] = (), *, keep_trace: bool = False) -> Any:
        """Record a walk this recorder covers, once by what it reads, then answer as Python does."""
        if not isinstance(facts, walk_synthetic.Facts):
            return walk(facts, convert, access, keep_trace=keep_trace)
        ran, error, table = ran_walk(walk, facts, convert, access)
        found = walk_of(f'synthetic {len(walks) + 1}', ran, error, convert, table_header(facts, convert, access), table)
        walks.setdefault(_exact((found.header, found.table, found.rows)), found)
        if error is not None:
            raise error
        return ran.selection if keep_trace else replace(ran.selection, trace=())

    # A new loader: the default one keeps only the tests a run names with -k.
    suite = TestSuite(TestLoader().loadTestsFromTestCase(getattr(direct, name))
                      for name in ('LegalSetTests', 'HandPricedTests', 'SmallDomainTests'))
    result = TestResult()
    seen: Counter[str] = Counter()
    with patch.object(funding_direct, 'walk', recording), patch.object(direct, 'SEEN', seen):
        suite.run(result)
    if not result.wasSuccessful():
        raise AssertionError(f'test_risk_funding_direct failed under the recorder: {result.failures + result.errors}')
    return (tuple(replace(found, name=f'synthetic {number}') for number, found in enumerate(walks.values(), 1)),
            seen['synthetic'])


def _constructed_margins() -> list[tuple[str, Any, bool, Callable[[Any], Any] | None, Callable[[Any], Any] | None]]:
    """The constructed margins of the walk, each built for one state or end of the pass the synthetic margins of
    ``test_risk_funding_direct`` do not reach (K-5b's for the core, K-5c's for SignedZero and best failed): its name,
    the margin, the convert flag, and optional stand-ins for the plain quote and the local quote (each given the quote
    it wraps)."""
    from walk_synthetic import Margin, with_capacity
    from risk_engine.schedule import NeedsReview as Review

    def twisted(knot_piece: tuple[float, float, float], last: tuple[float, float, float] = (-10.5, 1.0, 0.0)) -> Any:
        # The local quote reports knots at $50 and $60, so the walk predicts with the first piece across $5 to $10.
        """A margin whose local quote reports its knots at $50 and $60, with the given middle and last pieces."""
        return Margin(knots=(5.0, 10.0), pieces=((-10.5, 1.0, 0.0), knot_piece, last), owners=('right', 'left'),
                      jumps=(False, False), cash=with_capacity(100.0), reported=(50.0, 60.0))

    def near(middle: float, line: float) -> Any:
        """A margin with a short middle piece across $11 between two equal lines."""
        return Margin(knots=(10.9, 11.1), pieces=((line, 1.0, 0.0), (middle, 0.0, 0.0), (line, 1.0, 0.0)),
                      owners=('left', 'left'), jumps=(False, False), cash=with_capacity(100.0), reported=(50.0, 60.0))

    def plain_raises(draw: float, message: str) -> Callable[[Any], Any]:
        """A stand-in plain quote that raises the message at one draw."""
        def wrap(quote: Any) -> Any:
            """Wrap the quote in place with the stand-in."""
            def raising(year: Any, at: Any, convert: bool) -> Any:
                """Raise the message at the draw; price every other draw with the quote wrapped."""
                if float(at) == draw:
                    raise (Review if message.startswith('MarketplaceBands') else ValueError)(message)
                return quote(year, at, convert)
            return raising
        return wrap

    def local_at(pos: float, *, distance: float | None = None, value: float | None = None,
                 message: str = '', shift: float = 0.0) -> Callable[[Any], Any]:
        # A stand-in local quote at pos: its distance, its value or its piece's start value (moved by shift) replaced.
        """A stand-in local quote at pos with its distance, value or start value replaced."""
        def wrap(quote: Any) -> Any:
            """Wrap the quote in place with the stand-in."""
            def described(year: Any, at: float, convert: bool, side: int = 1) -> Any:
                """Describe the margin at a draw, with the stand-in at pos."""
                if at == pos and message:
                    raise Review(message)
                found = quote(year, at, convert, side)
                if at == pos and distance is not None:
                    found = replace(found, distance=distance)
                if at == pos and shift:
                    v, s, q = found.piece
                    found = replace(found, piece=(v + shift, s, q))
                return replace(found, value=value) if at == pos and value is not None else found
            return described
        return wrap

    line = Margin(knots=(), pieces=((-10.5, 1.0, 0.0),), owners=(), jumps=(), cash=with_capacity(100.0))
    # A line crossing PAYING just below $1,000 whose local quote predicts 3e-6 low: the candidate $1,001 reprices by
    # 3e-6 and the request below pays by 2e-6, both inside the threshold only at the year's scale (8 ulp of 5e9 or of
    # 3e9 is above 3e-6; REPRICE, 1e-6, is not): set by required spending, or by the size of a negative cash income.
    large = Margin(knots=(), pieces=((-(1000.0 - 2e-6), 1.0, 0.0),), owners=(), jumps=(), cash=with_capacity(2000.0))
    steps = tuple(float(k) for k in range(1, 651))
    return [
        ('move down once', twisted((5e-7 - 10.0, 1.0, 0.0)), True, None, None),
        ('a second move down', twisted((5e-7, 0.0, 0.0)), False, None, None),
        ('the request below pays by more', twisted((1.0, 0.0, 0.0)), False, None, None),
        ('a candidate reprices off its piece', Margin(knots=(5.0,), pieces=((-10.5, 1.0, 0.0), (-10.4, 1.0, 0.0)),
                                                       owners=('right',), jumps=(False,), cash=with_capacity(100.0),
                                                       reported=(50.0,)), False, None, None),
        ('a window closed between dollars', Margin(knots=(20.0,), pieces=((-110.21, 21.0, -1.0), (-25.0, 1.0, 0.0)),
                                                    owners=('right',), jumps=(False,), cash=with_capacity(100.0)),
         False, None, None),
        ('a window open at the piece end', Margin(knots=(10.6,), pieces=((-10.3, 1.0, 0.0), (-30.0, 1.0, 0.0)),
                                                   owners=('right',), jumps=(False,), cash=with_capacity(100.0)),
         False, None, None),
        ('a near tie on a paying prediction', near(-2e-9, -(11.0 - 5e-10)), False, None, None),
        ('a margin inside the allowance', near(-5e-10, -11.0), False, None, None),
        ('a margin on the paying line', near(-1e-9, -11.0), False, None, None),
        ('a local value that is not the plain margin',
         Margin(knots=(), pieces=((-0.5, 1.0, 0.0),), owners=(), jumps=(), cash=with_capacity(100.0)), False, None,
         local_at(0.0, value=5e-7)),
        ('a candidate on the piece end', Margin(knots=(11.0,), pieces=((-10.5, 1.0, 0.0), (-12.0, 1.0, 0.0)),
                                                owners=('right',), jumps=(False,), cash=with_capacity(100.0)),
         False, None, None),
        ('a listed point the walk passed pays', Margin(knots=(99.5,), pieces=((-1.0, 0.0, 0.0), (1.0, 0.0, 0.0)),
                                                        owners=('right',), jumps=(False,), cash=with_capacity(100.0),
                                                        reported=(500.0,)), False, None, None),
        ('the step budget', Margin(knots=steps, pieces=((-1.0, 0.0, 0.0),) * (len(steps) + 1),
                                   owners=('right',) * len(steps), jumps=(False,) * len(steps),
                                   cash=with_capacity(1000.0)), False, None, None),
        ('the plain quote cannot price a candidate', line, False,
         plain_raises(11.0, 'MarketplaceBands: a ratio needs a positive denominator.'), None),
        ('the schedules cannot describe the start', line, False, None,
         local_at(0.0, message='MarketplaceBands: a sloped piece of a moving ratio')),
        ('a quote fault', line, False, plain_raises(11.0, 'A draw above capacity has no account split.'), None),
        ('a piece that does not advance', Margin(knots=(10.0,), pieces=((-50.0, 1.0, 0.0), (-50.0, 1.0, 0.0)),
                                                  owners=('right',), jumps=(False,), cash=with_capacity(100.0)),
         False, None, local_at(10.0, distance=0.0)),
        ('a forced distribution of -0.0', replace(line, cash=with_capacity(100.0, mandatory=-0.0)), False, None, None),
        ('a capacity past 2^53 cents', replace(line, cash=with_capacity(1e14)), False, None, None),
        ('a move down at the scale of required spending',
         replace(large, cash=replace(large.cash, required_spending=5e9)), False, None, local_at(0.0, shift=-3e-6)),
        ('a move down at the scale of a negative cash income',
         replace(large, cash=replace(large.cash, cash_income=-3e9)), False, None, local_at(0.0, shift=-3e-6)),
        # The window of the first piece is left open at its end ($10.60, no dollar inside); the next piece pays at its
        # start, so the window is not counted between dollars.
        ('a window open, the next piece pays at its start',
         Margin(knots=(10.6,), pieces=((-10.3, 1.0, 0.0), (5.0, 0.0, 0.0)), owners=('right',), jumps=(False,),
                cash=with_capacity(100.0)), False, None, None),
        # A piece starting 4e-7 below $10, within near of it, whose local quote predicts 0.01 high: $10 is priced
        # (it pays), never predicted, so no reprice check is made there.
        ('a candidate within near of the piece start',
         Margin(knots=(10.0 - 4e-7,), pieces=((-20.0, 1.0, 0.0), (5.0, 0.0, 0.0)), owners=('right',), jumps=(False,),
                cash=with_capacity(100.0)), False, None, local_at(10.0 - 4e-7, shift=0.01)),
        # The same with the piece starting exactly near below $10 (9.999999 + 1e-6 == 10.0): $10 is on the window's
        # start, still priced and never predicted.
        ('a candidate exactly near past the piece start',
         Margin(knots=(10.0 - 1e-6,), pieces=((-20.0, 1.0, 0.0), (5.0, 0.0, 0.0)), owners=('right',), jumps=(False,),
                cash=with_capacity(100.0)), False, None, local_at(10.0 - 1e-6, shift=0.01)),
        # The local quote sees one line crossing PAYING at $10.50; the true margin holds 1e-6 (the threshold itself)
        # on [9.5, 10.5): the candidate $11 pays, the request below pays by exactly the threshold and is moved to.
        ('a request below paying by exactly the threshold',
         Margin(knots=(9.5, 10.5), pieces=((-10.5, 1.0, 0.0), (1e-6, 0.0, 0.0), (-10.5, 1.0, 0.0)),
                owners=('right', 'right'), jumps=(False, False), cash=with_capacity(100.0), reported=(50.0, 60.0)),
         False, None, None),
        # A window left open at $10.60; the next piece starts exactly on PAYING (-1e-9), which pays, so the window is
        # not counted between dollars.
        ('a window open, the next piece starts on PAYING',
         Margin(knots=(10.6,), pieces=((-10.3, 1.0, 0.0), (funding_direct.PAYING, 0.0, 0.0)), owners=('right',),
                jumps=(False,), cash=with_capacity(100.0)), False, None, None),
        # The first listed point is the brokerage's exhaustion at $10.50, not M: the margin pays only on [10.5, 10.6),
        # which the local quote (knots reported at $200 and $300) never sees, so the walk passes it.
        ('the first listed point pays and is not M',
         Margin(knots=(10.5, 10.6), pieces=((-1.0, 0.0, 0.0), (1.0, 0.0, 0.0), (-1.0, 0.0, 0.0)),
                owners=('right', 'right'), jumps=(False, False), cash=with_capacity(100.0, taxable=10.5),
                reported=(200.0, 300.0)), False, None, None),
        # A piece starting 4e-6 below $10, within near only when near is scaled with the year (8 ulp of 5e9 is about
        # 7.6e-6; REPRICE, 1e-6, is not): $10 is priced, never predicted, so its 0.01 shift is never checked.
        ('a candidate within the scaled near of the piece start',
         Margin(knots=(10.0 - 4e-6,), pieces=((-20.0, 1.0, 0.0), (5.0, 0.0, 0.0)), owners=('right',), jumps=(False,),
                cash=replace(with_capacity(100.0), required_spending=5e9)), False, None,
         local_at(10.0 - 4e-6, shift=0.01)),
        # Unit K-5c (design 5, test 3): a quadratic piece that starts at its vertex (slope exactly 0) below PAYING.
        # Python's root is sqrt(10) and the walk funds $4; VBA's root refuses SignedZero (K-4's rule: it cannot read
        # the sign of a zero slope), so the walk ends refused, counted apart from the quote's own calls.
        ('a quadratic piece that starts at its vertex',
         Margin(knots=(), pieces=((-10.0, 0.0, 1.0),), owners=(), jumps=(), cash=with_capacity(100.0)), False, None,
         None),
        # Best failed (K-5c). The margin never pays; the local quote sees one line to capacity (knots reported past
        # it), and the brokerage's exhaustion at $50 lies in a dip the line does not predict: best failed checks it
        # against the piece and sends the pass to review (a candidate off its piece).
        ('a best-failed candidate off its piece',
         Margin(knots=(40.0, 60.0), pieces=((-20.0, 0.1, 0.0), (-25.0, 0.1, 0.0), (-20.0, 0.1, 0.0)),
                owners=('right', 'right'), jumps=(False, False), cash=with_capacity(100.0, taxable=50.0),
                reported=(200.0, 300.0)), False, None, None),
        # The margin never pays and drops by $10 at $50 (owned right): the first piece predicts -20 there, the plain
        # margin is -30. Best failed weighs the piece's last request ($50) and funds nothing; the best is capacity.
        ('best failed past a drop at a knot',
         Margin(knots=(50.0,), pieces=((-30.0, 0.2, 0.0), (-40.0, 0.2, 0.0)), owners=('right',), jumps=(False,),
                cash=with_capacity(100.0)), False, None, None),
        # The margin never pays and is largest at $50, the last whole dollar of a piece that ends at $50.50 (the margin
        # drops there): only best failed's last request of the piece weighs it, and the walk names it best failed.
        ('best failed at the last request of a piece',
         Margin(knots=(50.5,), pieces=((-30.0, 0.2, 0.0), (-50.0, 0.2, 0.0)), owners=('right',), jumps=(False,),
                cash=with_capacity(100.0)), False, None, None),
        # The review of K-5c: three boundaries of the jump's edge cents the walks above did not hold. A real jump at
        # $50.00 (owned left) whose local quote predicts the flat first piece 1e-6 low: the cent's margin is exactly
        # the threshold from the prediction, so the left side owns it (`<=`) and the walk lists $50.00 and $50.01.
        ('a cent owned at exactly the threshold',
         Margin(knots=(50.0,), pieces=((-1e-6, 0.0, 0.0), (-60.0, 1.0, 0.0)), owners=('left',), jumps=(True,),
                cash=with_capacity(100.0)), False, None, local_at(0.0, shift=-1e-6)),
        # The same with a bending first piece: the owner test sits one rounding of the prediction from the threshold,
        # so it holds the order of the prediction's sums, (v + s t) + (q t) t, as Python's v + s*t + q*t*t.
        ('a cent owned by one rounding of the prediction',
         Margin(knots=(50.0,), pieces=((-60.0, 0.0123, 3e-05), (-60.0, 1.0, 0.0)), owners=('left',), jumps=(True,),
                cash=with_capacity(100.0)), False, None, local_at(0.0, shift=-1e-6)),
        # A real jump at $50.01 (owned right) on a piece that first pays at the dollar $50: the jump's lowest possible
        # cent is $50.00 (read with the left side not owning it), so the walk judges the jump before it funds $50.
        ('a jump just past a dollar that pays first',
         Margin(knots=(50.01,), pieces=((-10.4, 0.21, 0.0), (5.0, 0.0, 0.0)), owners=('right',), jumps=(True,),
                cash=with_capacity(100.0)), False, None, None),
    ]


@cache
def constructed_walks() -> tuple[Walk, ...]:
    """The constructed walks (``_constructed_margins``), each walked by Python on its synthetic margin
    with its stand-in quotes, and exported as a replay like the synthetic margins."""
    import walk_synthetic as synthetic
    walks = []
    for name, margin, convert, plain_wrap, local_wrap in _constructed_margins():
        with synthetic.patched(), ExitStack() as stack:
            if plain_wrap is not None:
                stack.enter_context(patch.object(funding_direct, 'quote_cash', plain_wrap(funding_direct.quote_cash)))
            if local_wrap is not None:
                stack.enter_context(patch.object(funding_direct, 'local_quote', local_wrap(funding_direct.local_quote)))
            facts = synthetic.facts(margin)
            ran, error, table = ran_walk(funding_direct.walk, facts, convert, margin.access)
        walks.append(walk_of(f'constructed: {name}', ran, error, convert, table_header(facts, convert, margin.access),
                             table))
    return tuple(walks)


def table_walks() -> tuple[Walk, ...]:
    """The walks of a ``table`` run: every distinct walk of the synthetic margins, then the constructed ones."""
    return (*synthetic_walks(), *constructed_walks())


@cache
def no_tax_walks() -> tuple[Walk, ...]:
    """Every pass Python's walk runs on a population year with no state income tax (the years of the population
    probes, design 4.7), with the year's facts vector and its Roth access, once by what it reads."""
    import engine_quote_fixture
    walks: dict[Any, Walk] = {}
    years = population_years()
    walk = funding_direct.walk
    name = ['']

    def recording(facts: Any, convert: bool, access: tuple[float, ...] = (), *, keep_trace: bool = False) -> Any:
        """Record a no-tax pass, once by what it reads, then answer as Python does."""
        if engine_quote_fixture.state_kind(facts) != engine_quote_fixture.STATE_NONE:
            return walk(facts, convert, access, keep_trace=keep_trace)
        ran, error, table = ran_walk(walk, facts, convert, access)
        vector = engine_quote_fixture.flatten(facts)
        found = walk_of(name[0], ran, error, convert, (_flag(convert), *access), (), vector)
        walks.setdefault(_exact((found.header, tuple(vector))), found)
        if error is not None:
            raise error
        return ran.selection if keep_trace else replace(ran.selection, trace=())

    with patch.object(funding, 'walk', recording):
        for population, year in years:
            name[0] = f'{population} {year.household} {year.year}'
            try:
                solve_funding(year.tax, year.income, year.cash, exact=year.exact)
            except NeedsReview:
                pass
    return tuple(walks.values())


CONVERT_WALKS = 3


@cache
def _convert_cases() -> tuple[tuple[Walk, int], ...]:
    """The convert walks with, for each, how many plain draws of its trace pay with convert on and fail with it off,
    or the reverse (at least one each)."""
    import engine_quote_fixture
    years: dict[int, tuple[str, Any, tuple[float, ...]]] = {}
    population = population_years()
    walk = funding_direct.walk
    name = ['']

    def recording(facts: Any, convert: bool, access: tuple[float, ...] = (), *, keep_trace: bool = False) -> Any:
        """Keep each no-tax year's facts and access once, by the facts object, then walk as asked."""
        if engine_quote_fixture.state_kind(facts) == engine_quote_fixture.STATE_NONE:
            years.setdefault(id(facts), (name[0], facts, access))
        return walk(facts, convert, access, keep_trace=keep_trace)

    with patch.object(funding, 'walk', recording):
        for kind, year in population:
            name[0] = f'{kind} {year.household} {year.year}'
            try:
                solve_funding(year.tax, year.income, year.cash, exact=year.exact)
            except NeedsReview:
                pass
    cases: list[tuple[Walk, int]] = []
    for label, facts, access in years.values():
        ran, error, _ = ran_walk(walk, facts, True, access)
        if error is not None or k5c_part(ran) or ran.signed_zero:
            continue
        decided = sum(funding_direct.pays(float(funding_direct.quote_cash(facts, draw, True).margin))
                      != funding_direct.pays(float(funding_direct.quote_cash(facts, draw, False).margin))
                      for draw, side, _ in ran.walked.trace if side == 0)
        if decided:
            vector = engine_quote_fixture.flatten(facts)
            cases.append((walk_of(f'convert: {label}', ran, error, True, (_flag(True), *access), (), vector), decided))
        if len(cases) == CONVERT_WALKS:
            break
    return tuple(cases)


def convert_walks() -> tuple[Walk, ...]:
    """Constructed funding walks with convert on, where convert decides a plain answer: the first CONVERT_WALKS no-tax
    population years, in the populations' order, whose pass Python walks with convert on in the core and on whose
    trace a plain draw pays with convert on and fails with it off, or the reverse. The no-tax passes the populations
    run with convert on reach the core only where both answers agree (the review of K-5b), so these hold the convert
    argument the walk gives K-4's plain quote."""
    return tuple(found for found, _ in _convert_cases())


def convert_decided() -> dict[str, int]:
    """How many plain draws of each convert walk's trace convert decides, by the walk's name."""
    return {found.name: decided for found, decided in _convert_cases()}


def core(walks: Sequence[Walk]) -> list[Walk]:
    """The walks that reach no part of the pass unit K-5c built: no declared jump and no best failed."""
    return [found for found in walks if not found.part]


def walk_constants() -> tuple[float, ...]:
    """The constants a walk run checks by hex first: EngineWalk's three, then EngineLegal's seven."""
    return (*WALK_CONSTANTS, *CONSTANTS)


def walk_ledger(walks: Sequence[Walk]) -> dict[Key, float]:
    """Python's walks as ledger values ``1 item case field``; case 0 holds the constants checked first."""
    constant = WALK_FIELDS.index('Walk!constant') + 1
    rows: dict[Key, float] = {(1, item, 0, constant): value for item, value in enumerate(walk_constants(), 1)}
    for case, found in enumerate(walks, 1):
        for (item, number), value in found.rows:
            rows[(1, item, case, number)] = value
    return rows


def _line(tag: str, values: Sequence[float]) -> str:
    """One line of ``walks.txt``: its tag, its count of numbers, then each in the exact transport."""
    return f'{tag} {len(values)}' + ''.join(f' {encode(value)}' for value in values) + '\n'


def walk_receipt(walks: Sequence[Walk]) -> dict[str, int]:
    """The counts a walk run's receipt gives: walks by how they ended (a part not built as ``not_built``, none since
    K-5c), the replay misses (0 when VBA equals Python) and the walk's own SignedZero refusals, one for each walk VBA
    refuses at a root of its own."""
    ends = Counter((dict(found.rows)[(0, 1)], dict(found.rows)[(0, 2)]) for found in walks)
    fault = WALK_END['fault']
    return {'walks': len(walks), 'selected': sum(n for (end, _), n in ends.items() if end == WALK_END['selected']),
            'review': sum(n for (end, _), n in ends.items() if end == WALK_END['review']),
            'refused': sum(n for (end, _), n in ends.items() if end == WALK_END['refused']),
            'fault': sum(n for (end, code), n in ends.items() if end == fault and code != WALK_NOT_BUILT),
            'not_built': ends[(fault, WALK_NOT_BUILT)], 'lookup_misses': 0,
            'walk_signed_zero': sum(found.signed_zero for found in walks)}


def write_walks(out: Path, mode: str, walks: Sequence[Walk]) -> Manifest:
    """Write the manifest, ``walks.txt``, ``expected.txt`` and ``receipt_expected.txt`` of a ``table`` or ``funding``
    run. ``walks.txt``: a ``count n`` line, a ``constants`` line (the closeness of the Roth layers' sum), then for each
    walk a ``walk`` line (table: M, broker low and high, traditional, traditional high, C, Roth, cash income, required
    spending, PAYING, REPRICE, convert, then the Roth access layers; funding: convert, then the layers), and then its
    ``quote`` line (the facts vector) or its ``plain``, ``local`` and ``status`` lines (the replay, in the order Python
    asked; ``status``: side, draw and K-4's status of a quote that raised)."""
    if mode not in ('table', 'funding'):
        raise ValueError(f'Walks are written for the table and funding modes, not {mode!r}.')
    folder = fixture_folder(out)
    manifest = Manifest(mode, fields_digest(WALK_FIELDS), {'walks': len(walks)})
    write_manifest(folder, manifest)
    lines = [f'count {len(walks)}\n', _line('constants', (CLOSENESS,))]
    for found in walks:
        lines.append(_line('walk', found.header))
        if mode == 'funding':
            lines.append(_line('quote', found.vector))
        else:
            lines += [_line(('plain', 'local', 'status')[side], values) for side, values in found.table]
    (folder / 'walks.txt').write_text(''.join(lines), encoding='ascii')
    write_ledger(folder / 'expected.txt', walk_ledger(walks))
    (folder / 'receipt_expected.txt').write_text(''.join(f'{name} {value}\n' for name, value in
                                                         walk_receipt(walks).items()), encoding='ascii')
    return manifest
