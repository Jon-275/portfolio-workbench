"""The primary owner's whole percent of a joint Missouri return, near a half percent and beside a tiny amount.

Three short routes answer without the exact decimals: an amount below a billionth of the other gives 0 or 100,
so do amounts of opposite signs, and near a half the digits of both shortest decimals are compared in groups of
seven. The oracle is Python's fractions over the shortest decimals, which shares no code with any route.
"""
from __future__ import annotations

from collections import Counter
from collections.abc import Callable, Iterator
from decimal import Decimal
from fractions import Fraction
import math
import random
import unittest

from pyopenvba.interpreter import Interpreter

import engine_parity as parity

BILLIONTH = 1e-9
TINY, OPPOSED, DIGITS, EXACT = 'below a billionth', 'opposite signs', 'digits in groups', 'exact decimals'


def exact(owner: float, spouse: float) -> int:
    """The whole percent, a half up, of the owner's share read from both shortest decimals."""
    first, second = Fraction(Decimal(repr(owner))), Fraction(Decimal(repr(spouse)))
    if first + second == 0:
        return 0
    share = 100 * first / (first + second)
    return min(100, max(0, math.floor(share + Fraction(1, 2))))


def steps(x: float, count: int) -> float:
    """The double `count` places above or below x."""
    for _ in range(abs(count)):
        x = math.nextafter(x, math.inf if count > 0 else -math.inf)
    return x


def ties(total: int) -> Iterator[tuple[float, float]]:
    """Shares that are a half percent exactly in decimals, with 0 to 7 places, and their neighbours."""
    pick = random.Random(7)
    for _ in range(total):
        p, places = pick.randrange(100), pick.randrange(8)
        unit = pick.randrange(1, 10 ** pick.randrange(2, 13))
        owner = float(Fraction((2 * p + 1) * unit, 10 ** places))
        spouse = float(Fraction((199 - 2 * p) * unit, 10 ** places))
        yield owner, spouse
        yield steps(owner, pick.choice((-1, 1))), spouse
        yield owner, steps(spouse, pick.choice((-1, 1)))
        yield steps(owner, pick.randrange(-4, 5)), steps(spouse, pick.randrange(-4, 5))


def edges() -> Iterator[tuple[float, float]]:
    """The first and last amounts the digits take, and binary edges between them, near each of the 100 halves."""
    for x in (steps(8., -1), 8., steps(8., 1), steps(16., -1), 2. ** 29, steps(2. ** 29, -1), steps(1e9, -1), 1e9, steps(1e9, 1)):
        for p in range(100):
            yield x, x * (199 - 2 * p) / (2 * p + 1)
            yield x * (2 * p + 1) / (199 - 2 * p), x


def tiny(total: int) -> Iterator[tuple[float, float]]:
    """One amount at, just below and far below a billionth of the other, of both signs, down to the smallest double."""
    pick = random.Random(11)
    shares = (1 - 1e-15, 1., 1 + 1e-15, .5, 1e-300, 0.)
    for _ in range(total):
        large = 10 ** pick.uniform(0, 15)
        small = large * BILLIONTH * pick.choice(shares) * pick.choice((1, -1))
        yield large, small
        yield small, large
    for small in (5e-324, -5e-324, 0., -0.):
        for large in (1., 1e15):
            yield large, small
            yield small, large


def opposed(total: int) -> Iterator[tuple[float, float]]:
    """Amounts of opposite signs, near and far apart in size, equal or one double apart, and the zeros."""
    pick = random.Random(13)
    for _ in range(total):
        x = 10 ** pick.uniform(-12, 12) * pick.choice((1, -1))
        for y in (-x, steps(-x, 1), steps(-x, -1), -x * 10 ** pick.uniform(-8, 8)):
            yield x, y
    for x in (5e-324, 1e308, 0.):
        for y in (-x, -x / 2, -0.):
            yield x, y
            yield y, x


def engine(changes: tuple[tuple[str, str], ...] = ()) -> Interpreter:
    """The decimal module alone, with each change made exactly once."""
    text = parity.kernel_sources()['EngineDecimal']
    for old, new in changes:
        if text.count(old) != 1:
            raise AssertionError(f'{text.count(old)} places hold {old!r}')
        text = text.replace(old, new)
    text += ('\nPublic Function DigitsOf(ByVal x As Double, ByVal g As Long) As Double\n    Dim groups(1 To 3) As Double\n'
             '    DigitsOf = ShortDigits(x, groups)\n    If g > 0 Then DigitsOf = groups(g)\nEnd Function\n')
    vm = Interpreter()
    for name, source in parity.kernel_sources().items():
        if name == 'EngineTypes':
            vm.add_module(source, name=name)
    vm.add_module(text, name='EngineDecimal')
    vm.initialise()
    return vm


def wrong(vm: Interpreter, cases: Iterator[tuple[float, float]], stop: int = 0) -> tuple[int, list[tuple[str, str, int, int]]]:
    """How many cases ran, and each wrong percent; `stop` ends the run after that many wrong ones."""
    found: list[tuple[str, str, int, int]] = []
    count = 0
    for owner, spouse in cases:
        count += 1
        answer, truth = vm.run('EngineDecimal_OwnerPercent', [owner, spouse]), exact(owner, spouse)
        if answer != truth:
            found.append((owner.hex(), spouse.hex(), answer, truth))
            if stop and len(found) >= stop:
                break
    return count, found


class OwnerShare(unittest.TestCase):
    """The short routes against exact fractions."""

    @classmethod
    def setUpClass(cls) -> None:
        cls.vm = engine()

    def test_a_half_percent_and_its_neighbours(self) -> None:
        self.assertEqual(wrong(self.vm, ties(500)), (2000, []))

    def test_the_first_and_last_amounts_the_digits_take(self) -> None:
        self.assertEqual(wrong(self.vm, edges()), (1800, []))

    def test_an_amount_beside_a_billion_times_larger_one(self) -> None:
        self.assertEqual(wrong(self.vm, tiny(400)), (816, []))

    def test_amounts_of_opposite_signs(self) -> None:
        self.assertEqual(wrong(self.vm, opposed(300)), (1218, []))

    def test_the_digits_are_those_of_the_shortest_decimal(self) -> None:
        pick = random.Random(5)
        values = [pick.choice((pick.uniform(8, 16), pick.uniform(8, 1e9),
                               2. ** pick.randrange(3, 29) * (1 + pick.randrange(8) * 2. ** -52))) for _ in range(500)]
        for x in (8., steps(8., 1), steps(16., -1), 1e9, steps(1e9, -1), *values):
            found = sum(Fraction(int(self.vm.run('DigitsOf', [x, g])), 10 ** (7 * g)) for g in range(4))
            self.assertEqual(found, Fraction(Decimal(repr(x))), x.hex())

    def test_the_short_routes_answer_without_the_exact_decimals(self) -> None:
        """The exact route is made to answer -1, so a short route that never ran cannot pass in its name."""
        anchor = '    ownerPower = ReadAmount(owner, R_OWNER, ownerSign)'
        vm = engine(((anchor, f'    EngineDecimal_OwnerPercent = -1\n    Exit Function\n{anchor}'),))
        seen: Counter[str] = Counter()
        for owner, spouse in (*ties(100), *edges(), *tiny(100), *opposed(50)):
            large, small = max(abs(owner), abs(spouse)), min(abs(owner), abs(spouse))
            answer = vm.run('EngineDecimal_OwnerPercent', [owner, spouse])
            if 1 <= large <= 1e15 and max(owner, spouse) == large and small < large * BILLIONTH:
                self.assertIn(answer, (0, 100), (owner, spouse))
                seen[TINY] += 1
            elif owner * spouse < 0:
                self.assertIn(answer, (0, 100), (owner, spouse))
                seen[OPPOSED] += 1
            elif 8 <= small and large <= 1e9 and min(owner, spouse) > 0:
                self.assertGreaterEqual(answer, 0, (owner, spouse))
                seen[DIGITS] += 1
            elif answer == -1:
                seen[EXACT] += 1
        self.assertGreater(seen[TINY], 100)
        self.assertGreater(seen[OPPOSED], 100)
        self.assertGreater(seen[DIGITS], 900)
        self.assertGreater(seen[EXACT], 5)

    def test_a_changed_rule_gives_a_wrong_percent(self) -> None:
        """Each mutant must fail the cases of this file, so the cases reach the rule it changes."""
        mutants: dict[str, tuple[tuple[str, str], Callable[[], Iterator[tuple[float, float]]]]] = {
            'a tie goes down': (('AtLeastHalf = (difference + carry >= 0)', 'AtLeastHalf = (difference + carry > 0)'), lambda: ties(300)),
            'the carry between groups is lost': (('spouseDigits(g) + carry) / LIMB_BASE)', 'spouseDigits(g)) / LIMB_BASE)'), lambda: ties(700)),
            'the last group is not read': (('    For g = 3 To 1 Step -1\n        carry = Int(((199', '    For g = 1 To 1 Step -1\n        carry = Int(((199'),
                                           lambda: ties(700)),
            'the owner and the spouse change places': (('(199 - 2 * p) * ShortDigits(owner, ownerDigits)', '(2 * p + 1) * ShortDigits(owner, ownerDigits)'),
                                                       lambda: ties(300)),
            'the digits stop one early': (('            low = (rest < gap Or', '            low = (rest < gap * 10 Or'), lambda: ties(700)),
            'a small amount is read a thousand times too large': (('boundRest = boundUnit / 1000000000', 'boundRest = boundUnit / 100'),
                                                                 lambda: ((1., 1 / 150), (1 / 150, 1.))),
            'the smaller of two opposite amounts wins': (('If Abs(owner) > Abs(spouse) Then', 'If Abs(owner) < Abs(spouse) Then'), lambda: opposed(2)),
            'equal and opposite amounts give 100': (('If Abs(owner) > Abs(spouse) Then', 'If Abs(owner) >= Abs(spouse) Then'), lambda: opposed(2)),
            'a small spouse gives 0': (('        EngineDecimal_OwnerPercent = 100\n        Exit Function\n    End If\n    If spouse >=',
                                        '        Exit Function\n    End If\n    If spouse >='), lambda: tiny(5)),
        }
        for name, (change, cases) in mutants.items():
            with self.subTest(mutant=name):
                self.assertTrue(wrong(engine((change,)), iter(cases()), stop=1)[1])


if __name__ == '__main__':
    unittest.main()
