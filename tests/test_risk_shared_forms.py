"""Hold the path generator to the shared host-math forms of stage LS (lead ruling 2026-12-17).

States: stage OR2's generator called ``math.log1p`` in ``ReturnModel._log_parameters`` and the
power ``(1 - p*p) ** .5`` in the varied inflation of ``NativeReturnModel.market_path``; stage
LS's generator calls ``paths.log_one_plus`` and ``math.sqrt`` there, forms VBA can compute with
``Log`` and ``Sqr`` in the same order. Invariants:

1. ``log_one_plus(x)`` is ``u = 1 + x; x if u == 1 else log(u) * x / (u - 1)``, by hex.
2. Both return bases price their log variance with ``log_one_plus``; the varied inflation
   multiplies by ``sqrt(1 - p*p)``, in Python's order ``(sd * sqrt(1 - p*p)) * z``.
3. Nothing under ``tools/`` calls ``log1p`` or raises to the power one half.
4. ``ls_undone`` puts both forms of stage OR2 back, and forgets what was computed under either.

Invariants 1, 2 and 4 hold on any host: each compares the engine with the same host
function called on the same operands. Where the two forms differ on the recording machine
(the stage is real there) is checked on that machine only, and said when skipped.
"""

from __future__ import annotations

import ast
from collections import Counter
from math import log, log1p, sqrt
from pathlib import Path
from unittest import TestCase, mock

import ls_undone
import python_baseline as baseline
from native_random import normal_draws
from risk_engine import native_paths, paths
from risk_engine.native_paths import NativeReturnModel
from risk_engine.paths import ReturnModel, RiskInputs, log_one_plus

TOOLS = Path(__file__).resolve().parents[1] / 'tools'
# The scan of tools/ below must read at least this many Python files (there are 44 risk engine modules alone).
SCANNED_AT_LEAST = 44
# Operands that cover each branch: 1 + x rounds to 1 (the first two), tiny, the Example's own, and large.
OPERANDS = (0.0, 5e-17, 1.1102230246251565e-16, 2.3e-16, 1e-10, 0.0032809109084591674, 0.0123, 0.03, 0.25, 1.0,
            3.7, 1e6)
# The Example's bond asset at return basis 2: (0.06 / 1.0475) ** 2, where log1p and the form differ on the Mac.
BOND_VARIANCE = (0.06 / 1.0475) * (0.06 / 1.0475)
# A persistence whose 1 - p*p has a square root one double away from its power one half on the Mac.
PERSISTENCE = 0.1567
INPUTS = RiskInputs(asset_returns=(0.075, 0.08, 0.0475), asset_volatility=(0.16, 0.18, 0.06),
                    correlation=((1.0, 0.8, 0.1), (0.8, 1.0, 0.0), (0.1, 0.0, 1.0)),
                    work_weights=((0.6, 0.2, 0.2),) * 4, retirement_weights=((0.3, 0.2, 0.5),) * 4)
SEEN: Counter[str] = Counter()


def tearDownModule() -> None:
    """Say what was compared, so a figure in a description comes from a run."""
    print(f'\nshared forms: {SEEN["operands"]} operands of log_one_plus by hex; {SEEN["parameters"]} log parameters; '
          f'{SEEN["prices"]} varied inflation rates; {SEEN["files"]} tools files scanned; '
          f'{SEEN["skipped"]} host checks skipped off the recording machine')


def ruled(x: float) -> float:
    """Return the ruled form, written out here as the lead's ruling states it."""
    u = 1 + x
    return x if u == 1 else log(u) * x / (u - 1)


def inflation_rates(persistence: float, root: object = sqrt) -> list[float]:
    """Return the varied inflation of trial 3, seed 11, over 12 years, written out in Python's order."""
    rates, last = [], .025
    for normal in normal_draws(11, 4, 12):
        last = min(.10, max(-.02, .025 + persistence * (last - .025)
                            + .015 * root(1 - persistence * persistence) * normal[5]))  # type: ignore[operator]
        rates.append(last)
    return rates


def drawn(persistence: float) -> list[float]:
    """Return the engine's varied inflation for the same trial."""
    model = NativeReturnModel(INPUTS)
    path = model.market_path(tuple(range(60, 72)), 65, 11, 3, vary_inflation=True, persistence=persistence)
    return list(path.inflation)


class FormTests(TestCase):
    """The shared log form is the ruled one, and both generator sites call the shared forms."""

    def test_log_one_plus_is_the_ruled_form_by_hex(self) -> None:
        """Each operand, both branches: the engine's form equals the ruling's expression by hex."""
        for x in OPERANDS:
            with self.subTest(x=x):
                self.assertEqual(log_one_plus(x).hex(), ruled(x).hex())
                SEEN['operands'] += 1
        self.assertEqual(log_one_plus(5e-17), 5e-17)  # 1 + x is 1: x itself, no division by zero
        self.assertEqual(log_one_plus(0.0), 0.0)

    def test_both_return_bases_price_the_log_variance_with_the_form(self) -> None:
        """Basis 1 (median) and basis 2 (mean): each scale and shift is the form's, operand for operand."""
        model = ReturnModel(INPUTS)
        called: list[float] = []

        def spy(x: float) -> float:
            """Record the operand, then compute the form."""
            called.append(x)
            return ruled(x)

        for basis in (1, 2):
            ReturnModel._log_parameters.cache_clear()
            called.clear()
            with mock.patch.object(paths, 'log_one_plus', spy):
                found = model._log_parameters(1.0, basis)
            self.assertEqual(len(called), 3, basis)
            for (scale, shift), gross, volatility in zip(found, model._asset_gross, INPUTS.asset_volatility):
                relative = volatility / gross * 1.0
                variance = relative * relative
                operand = variance / (0.5 + sqrt(0.25 + variance)) if basis == 1 else variance
                self.assertIn(operand, called)
                self.assertEqual(scale.hex(), sqrt(ruled(operand)).hex())
                self.assertEqual(shift.hex(), (0.0 if basis == 1 else -ruled(operand) / 2).hex())
                SEEN['parameters'] += 1
        ReturnModel._log_parameters.cache_clear()

    def test_the_varied_inflation_uses_the_square_root(self) -> None:
        """The inflation of a varied path is ``(sd * sqrt(1 - p*p)) * z`` each year, by hex, for two persistences."""
        for persistence in (.5, PERSISTENCE):
            with self.subTest(persistence=persistence):
                found = drawn(persistence)
                self.assertEqual([rate.hex() for rate in found], [rate.hex() for rate in inflation_rates(persistence)])
                SEEN['prices'] += len(found)
        roots: list[float] = []
        with mock.patch.object(native_paths, 'sqrt', lambda value: roots.append(value) or sqrt(value), create=True):
            drawn(PERSISTENCE)
        self.assertEqual(roots, [1 - PERSISTENCE * PERSISTENCE] * 12)

    def test_the_forms_differ_from_the_old_ones_on_the_recording_machine(self) -> None:
        """On the Mac the stage is real: log1p and the form differ at the bond variance, the power and sqrt at 0.1567."""
        recorded_on = baseline.read(baseline.EXAMPLE)['market']['machine']
        if baseline.machine() != recorded_on:
            SEEN['skipped'] += 2
            self.skipTest(f'2 host checks skipped: log1p and the power are host functions measured on {recorded_on}, '
                          f'not on {baseline.machine()}')
        self.assertNotEqual(log_one_plus(BOND_VARIANCE).hex(), log1p(BOND_VARIANCE).hex())
        self.assertLessEqual(abs(log_one_plus(BOND_VARIANCE) - log1p(BOND_VARIANCE)), 4 * 2 ** -61)
        self.assertNotEqual(drawn(PERSISTENCE), inflation_rates(PERSISTENCE, ls_undone.power_root))


class ScanTests(TestCase):
    """No other site of the engine calls the host forms the stage replaced."""

    def test_nothing_under_tools_calls_log1p_or_the_power_one_half(self) -> None:
        """Every Python file under tools/: no name or attribute ``log1p``, no ``** .5`` and no ``pow(x, .5)``."""
        found = []
        files = sorted(TOOLS.rglob('*.py'))
        for path in files:
            tree = ast.parse(path.read_text(encoding='utf-8'), str(path))
            for node in ast.walk(tree):
                name = node.id if isinstance(node, ast.Name) else node.attr if isinstance(node, ast.Attribute) else None
                if name == 'log1p' or (isinstance(node, ast.alias) and node.name == 'log1p'):
                    found.append(f'{path.relative_to(TOOLS)}:{node.lineno if hasattr(node, "lineno") else 0} log1p')
                half = (isinstance(node, ast.BinOp) and isinstance(node.op, ast.Pow)
                        and isinstance(node.right, ast.Constant) and node.right.value == .5)
                called = (isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == 'pow'
                          and len(node.args) == 2 and isinstance(node.args[1], ast.Constant) and node.args[1].value == .5)
                if half or called:
                    found.append(f'{path.relative_to(TOOLS)}:{node.lineno} power one half')
            SEEN['files'] += 1
        self.assertGreaterEqual(len(files), SCANNED_AT_LEAST)
        self.assertEqual(found, [])

    def test_the_scan_sees_a_planted_site(self) -> None:
        """The scan's two patterns each catch a planted line."""
        for source in ('from math import log1p\n', 'x = math.log1p(y)\n', 'z = (1 - p * p) ** .5\n', 'z = pow(v, .5)\n'):
            tree = ast.parse(source)
            seen = any((isinstance(node, ast.alias) and node.name == 'log1p')
                       or (isinstance(node, ast.Attribute) and node.attr == 'log1p')
                       or (isinstance(node, ast.BinOp) and isinstance(node.op, ast.Pow)
                           and isinstance(node.right, ast.Constant) and node.right.value == .5)
                       or (isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == 'pow')
                       for node in ast.walk(tree))
            self.assertTrue(seen, source)


class UndoneTests(TestCase):
    """The test-side context puts stage OR2's forms back, and leaves the engine as it was."""

    def test_undone_puts_back_log1p_and_the_power(self) -> None:
        """Inside: ``log1p`` and the power one half; outside: the shared forms; the kept parameters are forgotten."""
        model = ReturnModel(INPUTS)
        after = model._log_parameters(1.0, 2)
        with ls_undone.undone():
            self.assertIs(paths.log_one_plus, log1p)
            self.assertEqual(native_paths.sqrt(0.75), 0.75 ** .5)
            self.assertEqual(ReturnModel._log_parameters.cache_info().currsize, 0)
            before = model._log_parameters(1.0, 2)
            relative = [volatility / gross * 1.0 for gross, volatility in zip(model._asset_gross, INPUTS.asset_volatility)]
            self.assertEqual([scale for scale, _ in before], [sqrt(log1p(value * value)) for value in relative])
        self.assertEqual(paths.log_one_plus.__module__, 'risk_engine.paths')
        self.assertIs(native_paths.sqrt, sqrt)
        self.assertEqual(ReturnModel._log_parameters.cache_info().currsize, 0)
        self.assertEqual(model._log_parameters(1.0, 2), after)
