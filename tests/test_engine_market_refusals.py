"""Every refusal of the market paths and their settings has an owner (unit K-7a, design test item 7, the path and
settings part).

The lint parses ``risk_engine/paths.py``, ``risk_engine/native_paths.py``, ``risk_engine/market.py`` and
``risk_engine/generator.py`` with ``ast`` and lists each ``raise`` by file, function and the message's text (an f-string's
fixed parts). Each must be in ``RAISES`` with its owner: K-7a ports it (and names the constructed draws setting that
meets it; ``test_engine_market_parity`` holds VBA's message equal to Python's on that setting), a later unit owns it,
or it cannot reach the VBA engine (with the reason). A raise not in the map, or a mapped one that is gone, fails.
The K-7a refusals are also checked here in Python: each named setting is refused with that message.

    PYTHONPATH=tools:tests python -m unittest test_engine_market_refusals
"""

from __future__ import annotations

import ast
from collections import Counter
from functools import cache
from pathlib import Path
from unittest import TestCase

import engine_fixture
import engine_market_export as export

TOOLS = Path(__file__).resolve().parents[1] / 'tools'
FILES = ('risk_engine/paths.py', 'risk_engine/native_paths.py', 'risk_engine/market.py', 'risk_engine/generator.py')
SHAPE = 'cannot reach VBA: the setting vector has the shape, so a shape VBA cannot be sent (its Fault, 20730, guards)'
FINITE = 'cannot reach VBA: the host holds no infinity or NaN (a setting is finite)'
# (file, function, message) -> (owner, the constructed setting that meets it, or the reason it is not ported here).
RAISES: dict[tuple[str, str, str], tuple[str, str]] = {
    ('risk_engine/paths.py', '_correlation_factor', 'Asset correlation matrix must be square and match the asset count'):
        ('not ported', SHAPE),
    ('risk_engine/paths.py', '_correlation_factor', 'Asset correlations must be between -1 and 1'):
        ('K-7a', 'refused: a correlation above 1'),
    ('risk_engine/paths.py', '_correlation_factor', 'Asset correlations must be symmetric with 1 on the diagonal'):
        ('K-7a', 'refused: an asymmetric correlation'),
    ('risk_engine/paths.py', '_correlation_factor', 'Asset correlation matrix must be positive semidefinite'):
        ('K-7a', 'refused: a correlation that is not positive semidefinite'),
    ('risk_engine/paths.py', '_allocation', '{} allocation must have four account mixes'): ('not ported', SHAPE),
    ('risk_engine/paths.py', '_allocation', '{} allocation must contain a nonnegative weight for each asset'):
        ('K-7a', 'refused: a negative working weight'),
    ('risk_engine/paths.py', '_allocation', '{} allocation weights must total 100% for each account'):
        ('K-7a', 'refused: working weights totalling 50%'),
    ('risk_engine/paths.py', 'ReturnModel.__init__', 'Baseline asset returns must be finite and greater than -100%'):
        ('K-7a', 'refused: an asset return of -100%'),
    ('risk_engine/paths.py', 'ReturnModel.__init__', 'Asset volatility must be finite and nonnegative for each asset'):
        ('K-7a', 'refused: a negative volatility'),
    ('risk_engine/paths.py', 'ReturnModel.__init__', 'Equity asset indexes must be unique and refer to defined assets'):
        ('not ported', 'cannot reach VBA: path_specs names each flagged asset once, by its place'),
    ('risk_engine/paths.py', 'ReturnModel.baseline_path', 'Retirement age must be a whole number from 0 to 125'):
        ('K-7a', 'refused: retirement age 126'),
    ('risk_engine/paths.py', 'ReturnModel.baseline_path', 'Path ages must be consecutive whole numbers from 0 to 125'):
        ('K-7a direct', 'ages rejected before path generation, also checked on baseline_path'),
    ('risk_engine/paths.py', 'ReturnModel.baseline_path',
     'Baseline returns must include four rates of at least -100% per age'): ('K-7a', 'refused: a plan return below -100%'),
    ('risk_engine/paths.py', 'ReturnModel._apply', 'Account return exceeds the supported numeric range'):
        ('K-7a', 'refused: an account return past the largest double'),
    ('risk_engine/paths.py', 'ReturnModel._log_parameters', 'Volatility multiplier must be finite and nonnegative'):
        ('K-7a', 'refused: a negative multiplier'),
    ('risk_engine/paths.py', 'ReturnModel._log_parameters',
     'Return basis must be 1 (compound growth) or 2 (arithmetic mean)'): ('K-7a', 'refused: return basis 3'),
    ('risk_engine/paths.py', 'ReturnModel._log_parameters', 'Scaled asset volatility is too large'):
        ('K-7a', 'refused: a scaled volatility past the largest double'),
    ('risk_engine/paths.py', 'ReturnModel.random_path', '{} must be an unsigned 64-bit integer'):
        ('not ported', 'not reached: NativeReturnModel overrides random_path'),
    ('risk_engine/paths.py', 'ReturnModel.sequence_path', '{} must be a nonnegative integer'):
        ('K-7a', 'refused: negative shock years'),
    ('risk_engine/paths.py', 'ReturnModel.sequence_path', 'Equity shock return must be finite and at least -100%'):
        ('K-7a', 'refused: an equity stress below -100%'),
    ('risk_engine/paths.py', 'Guardrail.__post_init__',
     'Guardrail trigger, cut and flexible share must be between 0 and 1'): ('K-7b', 'the guardrail of a flexible path'),
    ('risk_engine/paths.py', 'Guardrail.reduction',
     'Guardrail balances and living spending must be finite and nonnegative'): ('K-7b', 'the guardrail of a flexible path'),
    ('risk_engine/paths.py', 'summarize', 'At least one trial outcome is required'):
        ('not ported', 'not reached: the analysis report (paths.summarize), not the native batch'),
    ('risk_engine/paths.py', 'summarize', 'Trial outcome identifiers must be unique'):
        ('not ported', 'not reached: the analysis report (paths.summarize), not the native batch'),
    ('risk_engine/paths.py', 'summarize', 'Trial balances and nonnegative cash shortfalls must be finite'):
        ('not ported', 'not reached: the analysis report (paths.summarize), not the native batch'),
    ('risk_engine/native_paths.py', 'NativeReturnModel.__init__', 'A plan needs 1 to 10 assets.'):
        ('K-7a', 'refused: eleven assets, one with a return of -100%'),
    ('risk_engine/native_paths.py', 'NativeReturnModel.market_path', 'Inflation assumptions must be finite numbers.'):
        ('not ported', FINITE),
    ('risk_engine/native_paths.py', 'NativeReturnModel.market_path',
     'Review the inflation variation, persistence and bounds.'): ('K-7a', 'refused: persistence 1'),
    ('risk_engine/native_paths.py', 'NativeReturnModel.market_path',
     'Expected inflation must be within its annual bounds.'): ('K-7a', 'refused: the rate outside its bounds'),
    ('risk_engine/market.py', '_entered', 'Inputs row {} must hold a number.'):
        ('not ported', 'cannot reach VBA: the setting vector holds numbers only (the loader refuses text first)'),
    ('risk_engine/market.py', '_age', 'Inputs row {} must hold a whole age.'): ('K-7a', 'refused: retirement age 60.5'),
    ('risk_engine/market.py', 'early_loss_flags', 'Early-loss flags must be one True or False for each asset.'):
        ('not ported', SHAPE),
    ('risk_engine/market.py', 'plan_ages', 'The last age must be later than the opening age.'):
        ('K-7a', 'refused: last age before the first plan year'),
    ('risk_engine/market.py', 'path_specs', 'Paired paths must be a whole number from 1 to 1,000.'):
        ('K-7a', 'refused: pairs 0'),
    ('risk_engine/market.py', 'path_specs', 'A run needs 13 stress returns.'): ('K-7a', 'refused: 12 stress returns'),
    ('risk_engine/market.py', 'priced_model', 'A market path needs the native annual model.'):
        ('not ported', 'cannot reach VBA: a Python type check (VBA has one annual model)'),
    ('risk_engine/market.py', 'path_model',
     'A price path needs one inflation rate for each year to its last age.'):
        ('K-7b', 'calendar checked before reusing a priced path'),
    ('risk_engine/market.py', 'run_path',
     'A path needs one inflation rate and one set of returns for each year to its last age.'):
        ('K-7b', 'the run of a path (its specification is whole by construction in EnginePaths)'),
    ('risk_engine/market.py', 'run_path', "A flexible path needs the base plan's opening balances."):
        ('K-7b', 'the run of a flexible path'),
    ('risk_engine/generator.py', 'seed_state', 'Seed must be a whole number from 0 to 4,294,967,295.'):
        ('K-7a', 'refused: seed 2^32'),
    ('risk_engine/generator.py', 'seed_state', 'Trial must be a whole number from 1 to 1,000.'):
        ('not ported', 'cannot reach VBA: path_specs draws streams 1 to n of at most 1,000 (EngineRandom still refuses)'),
    ('risk_engine/generator.py', 'normal_draws', 'Years must be a whole number from 0 to 125.'): ('K-7a direct', 'normal_draws refuses the length before drawing'),
}


def message(node: ast.expr | None) -> str:
    """The text of a raise's first argument: a string, or an f-string with each field as ``{}``."""
    if not isinstance(node, ast.Call) or not node.args:
        return ast.unparse(node) if node is not None else ''
    first = node.args[0]
    if isinstance(first, ast.Constant) and isinstance(first.value, str):
        return first.value
    if isinstance(first, ast.JoinedStr):
        return ''.join(part.value if isinstance(part, ast.Constant) else '{}' for part in first.values)
    return ast.unparse(first)


def raises(source: str, name: str) -> list[tuple[str, str, str]]:
    """The raises of one file, by file, enclosing function and message."""
    found: list[tuple[str, str, str]] = []

    def visit(node: ast.AST, scope: tuple[str, ...]) -> None:
        for child in ast.iter_child_nodes(node):
            inner = (*scope, child.name) if isinstance(child, (ast.FunctionDef, ast.ClassDef)) else scope
            if isinstance(child, ast.Raise) and child.exc is not None:
                found.append((name, '.'.join(scope), message(child.exc)))
            visit(child, inner)

    visit(ast.parse(source), ())
    return found


@cache
def constructed() -> dict[str, export.DrawSetting]:
    """The constructed draws settings of the Texas Example, by name."""
    texas = engine_fixture.fixture_households()[export.HOST_HOUSEHOLD]
    return {setting.name: setting for setting in export.constructed_draws(texas)}


class MarketRefusals(TestCase):
    """The lint, and Python's answer on each K-7a setting."""

    def test_every_raise_has_an_owner(self) -> None:
        found = [site for name in FILES for site in raises((TOOLS / name).read_text(encoding='utf-8'), name)]
        self.assertEqual(sorted(set(found) - set(RAISES)), [], 'a raise the map does not name')
        self.assertEqual(sorted(set(RAISES) - set(found)), [], 'a mapped raise that no longer exists')
        owners = Counter(owner for owner, _ in RAISES.values())
        print(f'\npath and settings raises: {len(RAISES)} in {len(FILES)} files; by owner: '
              + ', '.join(f'{owner} {count}' for owner, count in sorted(owners.items())))

    def test_horizon_refusals_before_path_generation(self) -> None:
        """Reject impossible ages before pricing and keep independent lower-level refusal checks."""
        from risk_engine import generator
        from risk_engine.paths import ReturnModel, RiskInputs
        settings = constructed()
        for name in ('refused: last age 126', 'refused: 126 years'):
            _, error = export.draws_expected(1, settings[name])
            self.assertEqual(error, 'Projection ages must be whole numbers from 0 to 125.')
        mix = settings['edge: 125 years'].inputs.allocation
        model = ReturnModel(RiskInputs(mix.means, mix.volatilities, mix.correlation, mix.working, mix.retirement))
        with self.assertRaisesRegex(ValueError, 'Path ages must be consecutive'):
            model.baseline_path((126,), 65)
        with self.assertRaisesRegex(ValueError, 'Years must be a whole number from 0 to 125'):
            next(iter(generator.normal_draws(0, 1, 126)))

    def test_each_k7a_refusal_is_met_by_its_setting(self) -> None:
        settings = constructed()
        for (_, _, text), (owner, name) in RAISES.items():
            if owner != 'K-7a':
                continue
            with self.subTest(setting=name):
                _, refusal = export.draws_expected(1, settings[name])
                self.assertIsNotNone(refusal)
                pattern = text.replace('{}', '\x00')
                head, _, tail = pattern.partition('\x00')
                self.assertTrue(str(refusal).startswith(head) and str(refusal).endswith(tail), refusal)

    def test_every_refused_setting_names_a_mapped_message(self) -> None:
        named = {name for owner, name in RAISES.values() if owner == 'K-7a'}
        refused = {name for name in constructed() if name.startswith('refused: ')}
        extra = sorted(refused - named)
        self.assertEqual(extra, sorted(EXTRA_SETTINGS))

    def test_a_new_raise_is_found(self) -> None:
        name = 'risk_engine/market.py'
        planted = (TOOLS / name).read_text(encoding='utf-8') + "\n\ndef planted():\n    raise ValueError('new')\n"
        self.assertEqual(set(raises(planted, name)) - set(RAISES), {(name, 'planted', 'new')})


# Refused settings beyond the one each mapped raise names: a second case of the same raise, each with its reason.
EXTRA_SETTINGS = {
    'refused: last age 126': 'projection_age in facts rejects the endpoint before baseline_path',
    'refused: 126 years': 'projection_age rejects a negative opening before normal_draws',
    'refused: pairs 1,001': 'the upper bound of the pairs',
    'refused: retirement weights totalling 50%': 'the retirement allocation (the message names its stage)',
    'refused: last age 95.5': 'row 53 of _age',
    'refused: opening age 40.5': 'row 8 of _age',
    'refused: inflation of -100%': 'the rate bound, met with inflation held',
    'refused: bounds crossed': 'the bounds',
    'refused: a negative inflation variation': 'the variation',
    'refused: an asymmetry one unit past 1e-12': 'one unit past the symmetry tolerance (the edge at it is accepted)',
    'refused: return basis 2 at multiplier 1e154 (the shared form passes the largest double)':
        "_apply's raise where the shared log1p form's product overflows (basis 2): Python's infinite parameters",
    'refused: an asset gross return past the largest double after its shock':
        "_apply's raise where an asset's gross mean times its shock passes the largest double",
}
