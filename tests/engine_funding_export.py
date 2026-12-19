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

    python tests/engine_funding_export.py OUT    writes the K-5a1 probe set into OUT and prints its counts
"""

from __future__ import annotations

import math
import random
import sys
from collections import Counter
from collections.abc import Sequence
from dataclasses import dataclass
from fractions import Fraction
from itertools import accumulate
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))

from engine_fixture import Key, Manifest, encode, fixture_folder, write_ledger, write_manifest  # noqa: E402
from parity_fields import PROBE_FIELDS, fields_digest  # noqa: E402
from risk_engine.funding_direct import cent_of, edge_pair, refuse_large, DrawAboveCentLimit  # noqa: E402

# Operation codes, as ParityFunding.bas holds them (a test reads its constants).
OPS: dict[str, int] = {
    'add': 1, 'sub': 2, 'mul': 3, 'div': 4, 'int': 5, 'sqr': 6, 'less': 7, 'equal': 8, 'mulsub': 9, 'twoproduct': 10,
    'ulp': 20, 'sum': 21, 'accumulate': 22,
    'centof': 30, 'edgepair': 31, 'refuselarge': 32,
}
# The operations K-5a1 builds; the others end the run as "not built yet", naming the unit that builds them.
BUILT_OPS = frozenset({'add', 'sub', 'mul', 'div', 'int', 'sqr', 'less', 'equal', 'mulsub', 'twoproduct', 'ulp', 'sum',
                       'accumulate'})
# The fault EngineMath raises outside Ulp's domain (UlpDomain).
MATH_FAULT = 20723
TWO_52 = 2.0 ** 52
SMALLEST = 5e-324
LARGEST = sys.float_info.max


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


def w3_probes() -> list[Probe]:
    """A first set of exact-cent probes (design 4.7, W3), from ``funding_direct``; unit K-5a2 builds their operations
    and widens the set (legal-set lookups, exhaustion points, branch counts)."""
    probes: list[Probe] = []
    near = 1e-6
    for at in (0.125, math.nextafter(0.125, 0.0), math.nextafter(0.125, 1.0), 27442.000000000007, 0.0390625,
               117112730597.63, 1000.0):
        cent = cent_of(at, near, 0.0, 1e12)
        found = cent is not None
        probes.append(Probe('CentOf', 'centof', (at, near, 0.0, 1e12),
                            (_flag(found), float(cent) if found else 0.0)))
        for left in (True, False):
            probes.append(Probe('EdgePair', 'edgepair', (at, _flag(left), _flag(found), float(cent or 0)),
                                edge_pair(at, left, cent)))
    for capacity in (90071992547409.90625, math.nextafter(90071992547409.90625, math.inf), math.ldexp(1.0, 40),
                     SMALLEST, -0.0, 0.0):
        try:
            refuse_large(capacity)
            refused = False
        except DrawAboveCentLimit:
            refused = True
        probes.append(Probe('RefuseLarge', 'refuselarge', (capacity,), (_flag(refused),)))
    return probes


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
    counts = Counter(probe.check for probe in probes)
    manifest = Manifest('legal', fields_digest(PROBE_FIELDS), {'probes': len(probes)})
    write_manifest(folder, manifest)
    (folder / 'probes.txt').write_text(
        f'count {len(probes)}\n' + ''.join(
            f'{OPS[probe.op]} {len(probe.operands)}' + ''.join(f' {encode(value)}' for value in probe.operands) + '\n'
            for probe in probes), encoding='ascii')
    write_ledger(folder / 'expected.txt', expected_ledger(probes))
    (folder / 'checks.txt').write_text(''.join(f'{name}\t{count}\n' for name, count in sorted(counts.items())),
                                       encoding='ascii')
    return manifest


def main(arguments: Sequence[str]) -> int:
    """Write the K-5a1 probe set into the folder named and print its counts by check."""
    if len(arguments) != 1:
        print('usage: engine_funding_export.py OUT', file=sys.stderr)
        return 2
    probes = k5a1_probes()
    write_probes(Path(arguments[0]), probes)
    for name, count in sorted(Counter(probe.check for probe in probes).items()):
        print(f'{name}: {count}')
    print(f'{len(probes)} probes')
    return 0


if __name__ == '__main__':
    raise SystemExit(main(sys.argv[1:]))
