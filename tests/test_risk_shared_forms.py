"""Hold the path generator to the shared host-math forms of stage LS (lead ruling 2026-12-17).

States: stage OR2's generator called ``math.log1p`` in ``ReturnModel._log_parameters`` and the
power ``(1 - p*p) ** .5`` in the varied inflation of ``NativeReturnModel.market_path``; stage
LS's generator calls ``paths.log_one_plus`` and ``math.sqrt`` there, forms VBA can compute with
``Log`` and ``Sqr`` in the same order. Invariants:

1. ``log_one_plus(x)`` is ``u = 1 + x; x if u == 1 else log(u) * x / (u - 1)``, by hex,
   evaluated left to right: ``(log(u) * x) / (u - 1)``, never ``log(u) * (x / (u - 1))``.
2. Both return bases price their log variance with ``log_one_plus``; the varied inflation
   multiplies by ``sqrt(1 - p*p)``, in Python's order ``(sd * sqrt(1 - p*p)) * z``.
3. Nothing under ``tools/`` calls ``log1p`` or raises to the power one half (``** .5``, an
   exponent that folds to one half such as ``1 / 2``, ``pow`` or ``math.pow`` with one half).
   A non-constant exponent (``h = .5; x ** h``) is not seen: a named limit of the scan.
4. ``ls_undone`` puts both forms of stage OR2 back (``log1p`` and ``ls_undone.power_root``
   themselves), and forgets what was computed under either.
5. The form's domain: ``log(u) * x`` overflows for ``x`` above about 2.55e305, where
   ``log1p`` is still finite (about 703). Return basis 1 cannot reach it (its operand is at
   most about 1.34e154); return basis 2 can, with a finite scaled variance above it. There
   OR2 returned a path of -100% returns and LS refuses ("Account return exceeds the supported
   numeric range"): a counted refusal change, named here, reached by no recorded population.
6. Which households' generator parameters move at each return basis (the recorded
   populations are at basis 1 only), named and pinned on the recording machine.

Invariants 1 to 5 hold on any host: each compares the engine with the same host function
called on the same operands, or with a fixed double in place of the host's ``log``. Where the
two forms differ on the recording machine (the stage is real there, and invariant 6) is
checked on that machine only, and said when skipped.
"""

from __future__ import annotations

import ast
from collections import Counter
from math import log, log1p, sqrt
from pathlib import Path
from unittest import TestCase, mock

import ls_undone
import python_baseline as baseline
import saved_ledger
from risk_engine.generator import normal_draws
from risk_engine import native_paths, paths
from risk_engine.native_paths import NativeReturnModel
from risk_engine.paths import ReturnModel, RiskInputs, log_one_plus

TOOLS = Path(__file__).resolve().parents[1] / 'tools'
# The scan of tools/ below must read at least this many Python files (there are 44 risk engine modules alone).
SCANNED_AT_LEAST = 44
# Operands that cover each branch: 1 + x rounds to 1 (the first two), tiny, the Example's own, and large.
# The last two are operands where the two groupings of the form differ on the Mac (council review of the unit).
GROUPED = (0.04448356861375215, 2.1672980046384816e-07)
OPERANDS = (0.0, 5e-17, 1.1102230246251565e-16, 2.3e-16, 1e-10, 0.0032809109084591674, 0.0123, 0.03, 0.25, 1.0,
            3.7, 1e6, *GROUPED)
# A fixed log(u) for each GROUPED operand (the Mac's log), so the order test needs no host log.
FIXED_LOGS = (float.fromhex('0x1.64897224b1573p-5'), float.fromhex('0x1.d16c7479d4cefp-23'))
# The form's domain on return basis 2: finite just below, inf just above (log1p is about 703 at both).
INSIDE, OUTSIDE = 2.5e305, 2.6e305
# A volatility multiplier whose scaled variance is finite but above the domain at return basis 2.
HUGE_MULTIPLIER = 1e154
# Stage LS against OR2: whose log parameters (scale, shift) move, by return basis, on the recording machine.
# Basis 1 is what the recorded populations use; basis 2 is measured here and in no population.
BASIS_ONE_MOVED = {'ks-single': [2, 3], 'ks-joint': [2, 3], 'or-joint': [0]}
BASIS_TWO_UNMOVED = ['or-joint', 'or-single']
BASIS_TWO_ASSETS = {(1, 2): 48, (1, 2, 3): 2}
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
          f'{SEEN["skipped"]} host checks skipped off the recording machine; {SEEN["orders"]} operands told apart by '
          f'order; {SEEN["planted"]} planted scan sources; refusal change at return basis 2: {SEEN["refused"]} model '
          f'(OR2 returned a path, LS refuses), 0 recorded populations at basis 2')


def on_the_recording_machine(case: TestCase, checks: int, what: str) -> None:
    """Skip a check of host functions off the recording machine, counted and named."""
    recorded_on = baseline.read(baseline.EXAMPLE)['market']['machine']
    if baseline.machine() != recorded_on:
        SEEN['skipped'] += checks
        case.skipTest(f'{checks} host checks skipped: {what} measured on {recorded_on}, not on {baseline.machine()}')


def constant(node: ast.AST) -> float | None:
    """Return the value of a constant number expression (``.5``, ``1 / 2``, ``-(-.5)``), else None."""
    if isinstance(node, ast.Constant) and type(node.value) in (int, float):
        return float(node.value)
    if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
        value = constant(node.operand)
        return None if value is None else value if isinstance(node.op, ast.UAdd) else -value
    if isinstance(node, ast.BinOp) and isinstance(node.op, (ast.Add, ast.Sub, ast.Mult, ast.Div)):
        left, right = constant(node.left), constant(node.right)
        if left is None or right is None or (isinstance(node.op, ast.Div) and right == 0):
            return None
        operations = {ast.Add: left + right, ast.Sub: left - right, ast.Mult: left * right}
        return operations[type(node.op)] if type(node.op) in operations else left / right
    return None


def host_form_sites(tree: ast.AST) -> list[tuple[int, str]]:
    """Return each site of a tree that calls ``log1p`` or raises to the power one half, with its line.

    Seen: the name, attribute or imported alias ``log1p``; ``x ** e`` and ``pow(x, e)`` or
    ``math.pow(x, e)`` where ``e`` folds to one half. Not seen: an exponent that is not a constant.
    """
    found = []
    for node in ast.walk(tree):
        line = getattr(node, 'lineno', 0)
        name = node.id if isinstance(node, ast.Name) else node.attr if isinstance(node, ast.Attribute) else None
        if name == 'log1p' or (isinstance(node, ast.alias) and node.name == 'log1p'):
            found.append((line, 'log1p'))
        half = isinstance(node, ast.BinOp) and isinstance(node.op, ast.Pow) and constant(node.right) == .5
        function = node.func if isinstance(node, ast.Call) else None
        named = (function.id if isinstance(function, ast.Name) else function.attr if isinstance(function, ast.Attribute)
                 else None)
        called = (isinstance(node, ast.Call) and named == 'pow' and len(node.args) == 2
                  and constant(node.args[1]) == .5)
        if half or called:
            found.append((line, 'power one half'))
    return found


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

    def test_the_form_is_evaluated_left_to_right(self) -> None:
        """With a fixed double for ``log(u)``: ``(log(u) * x) / (u - 1)``, told apart from ``log(u) * (x / (u - 1))``."""
        for x, fixed in zip(GROUPED, FIXED_LOGS):
            with self.subTest(x=x):
                u = 1 + x
                with mock.patch.object(paths, 'log', lambda value: fixed):
                    found = log_one_plus(x)
                self.assertEqual(found.hex(), (fixed * x / (u - 1)).hex())
                self.assertNotEqual(found.hex(), (fixed * (x / (u - 1))).hex())
                SEEN['orders'] += 1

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
        on_the_recording_machine(self, 2, 'log1p and the power are host functions')
        self.assertNotEqual(log_one_plus(BOND_VARIANCE).hex(), log1p(BOND_VARIANCE).hex())
        self.assertLessEqual(abs(log_one_plus(BOND_VARIANCE) - log1p(BOND_VARIANCE)), 4 * 2 ** -61)
        self.assertNotEqual(drawn(PERSISTENCE), inflation_rates(PERSISTENCE, ls_undone.power_root))


class ScanTests(TestCase):
    """No other site of the engine calls the host forms the stage replaced."""

    def test_nothing_under_tools_calls_log1p_or_the_power_one_half(self) -> None:
        """Every Python file under tools/: no ``log1p`` and no power one half (``host_form_sites``)."""
        found = []
        files = sorted(TOOLS.rglob('*.py'))
        for path in files:
            tree = ast.parse(path.read_text(encoding='utf-8'), str(path))
            found += [f'{path.relative_to(TOOLS)}:{line} {what}' for line, what in host_form_sites(tree)]
            SEEN['files'] += 1
        self.assertGreaterEqual(len(files), SCANNED_AT_LEAST)
        self.assertEqual(found, [])

    def test_the_scan_sees_a_planted_site(self) -> None:
        """The scan the test above runs catches a planted line of each pattern, and passes the shared forms."""
        for source in ('from math import log1p\n', 'x = math.log1p(y)\n', 'z = (1 - p * p) ** .5\n',
                       'z = x ** 0.5\n', 'z = x ** (1 / 2)\n', 'z = pow(v, .5)\n', 'z = math.pow(v, .5)\n',
                       'z = pow(v, 1 / 2)\n'):
            with self.subTest(source=source):
                self.assertNotEqual(host_form_sites(ast.parse(source)), [])
                SEEN['planted'] += 1
        for source in ('z = sqrt(1 - p * p)\n', 'z = log_one_plus(x)\n', 'z = x ** 2\n', 'z = pow(v, 2)\n',
                       'z = x ** h\n'):
            with self.subTest(source=source):
                self.assertEqual(host_form_sites(ast.parse(source)), [])


class UndoneTests(TestCase):
    """The test-side context puts stage OR2's forms back, and leaves the engine as it was."""

    def test_undone_puts_back_log1p_and_the_power(self) -> None:
        """Inside: ``log1p`` and the power one half; outside: the shared forms; the kept parameters are forgotten."""
        model = ReturnModel(INPUTS)
        after = model._log_parameters(1.0, 2)
        with ls_undone.undone():
            self.assertIs(paths.log_one_plus, log1p)
            self.assertIs(native_paths.sqrt, ls_undone.power_root)
            root = 1 - PERSISTENCE * PERSISTENCE  # where the power and sqrt differ on the Mac
            self.assertEqual(native_paths.sqrt(root).hex(), (root ** .5).hex())
            self.assertEqual(ReturnModel._log_parameters.cache_info().currsize, 0)
            before = model._log_parameters(1.0, 2)
            relative = [volatility / gross * 1.0 for gross, volatility in zip(model._asset_gross, INPUTS.asset_volatility)]
            self.assertEqual([scale for scale, _ in before], [sqrt(log1p(value * value)) for value in relative])
        self.assertEqual(paths.log_one_plus.__module__, 'risk_engine.paths')
        self.assertIs(native_paths.sqrt, sqrt)
        self.assertEqual(ReturnModel._log_parameters.cache_info().currsize, 0)
        self.assertEqual(model._log_parameters(1.0, 2), after)


class DomainTests(TestCase):
    """Where the form overflows, and the refusal change it makes at return basis 2, counted and named."""

    def test_the_form_overflows_above_its_domain(self) -> None:
        """``log(u) * x`` is finite at 2.5e305 and overflows at 2.6e305, where ``log1p`` is about 703."""
        self.assertLess(log_one_plus(INSIDE), 710)
        self.assertEqual(log_one_plus(OUTSIDE), float('inf'))
        self.assertLess(log1p(OUTSIDE), 710)

    def test_return_basis_one_cannot_reach_it(self) -> None:
        """At basis 1 the operand is about the square root of the variance: finite parameters at the largest variance."""
        largest = 1.7976931348623157e308
        operand = largest / (0.5 + sqrt(0.25 + largest))
        self.assertLess(operand, 1.4e154)
        self.assertLess(log_one_plus(operand), 710)
        ReturnModel._log_parameters.cache_clear()
        parameters = ReturnModel(INPUTS)._log_parameters(HUGE_MULTIPLIER, 1)
        self.assertTrue(all(abs(scale) < 30 and shift == 0 for scale, shift in parameters))
        ReturnModel._log_parameters.cache_clear()

    def test_return_basis_two_refuses_where_or2_priced(self) -> None:
        """The counted refusal change: OR2 returned a path of -100% returns; LS refuses the same request."""
        model = NativeReturnModel(INPUTS)
        ages = tuple(range(60, 63))
        with ls_undone.undone():
            before = model.market_path(ages, 65, 11, 3, HUGE_MULTIPLIER, 2)
        self.assertEqual({rate for rates in before.returns for rate in rates}, {-1.0})
        with self.assertRaisesRegex(ValueError, 'Account return exceeds the supported numeric range'):
            model.market_path(ages, 65, 11, 3, HUGE_MULTIPLIER, 2)
        ReturnModel._log_parameters.cache_clear()
        SEEN['refused'] += 1


class ParameterTests(TestCase):
    """Which households' generator parameters move at stage LS, at each return basis (invariant 6)."""

    def test_the_parameters_that_move_in_each_household(self) -> None:
        """Basis 1 (every recorded population): three households; basis 2 (no population): named and pinned."""
        on_the_recording_machine(self, 2, 'log1p and the form')
        moved: dict[int, dict[str, list[int]]] = {1: {}, 2: {}}
        names = [household.name for household in baseline.households()]
        for name in names:
            inputs = saved_ledger.plan_inputs(baseline.read(name))
            self.assertEqual(int(inputs.risk.return_basis), 1, name)
            mix = inputs.allocation
            model = ReturnModel(RiskInputs(mix.means, mix.volatilities, mix.correlation, mix.working, mix.retirement))
            for basis in (1, 2):
                ReturnModel._log_parameters.cache_clear()
                after = model._log_parameters(1.0, basis)
                with ls_undone.undone():
                    before = model._log_parameters(1.0, basis)
                assets = [index for index, (old, new) in enumerate(zip(before, after)) if old != new]
                if assets:
                    moved[basis][name] = assets
        ReturnModel._log_parameters.cache_clear()
        two = Counter(tuple(assets) for assets in moved[2].values())
        print(f'\nLS log parameters moved: basis 1 {len(moved[1])} of {len(names)} households {moved[1]}; '
              f'basis 2 {len(moved[2])} of {len(names)}, by assets {dict(two)}, unmoved '
              f'{sorted(set(names) - set(moved[2]))}')
        self.assertEqual(moved[1], BASIS_ONE_MOVED)
        self.assertEqual(sorted(set(names) - set(moved[2])), BASIS_TWO_UNMOVED)
        self.assertEqual(dict(two), BASIS_TWO_ASSETS)
