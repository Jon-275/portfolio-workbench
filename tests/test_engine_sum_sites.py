"""Every float sum on the market and funding paths has its VBA port named (unit K-7a, design M17).

Design ``r3/design-k7.md`` M17: ``math.fsum`` is ``EngineMath_FSum`` (CPython's partials and the final half-even
correction), CPython 3.12's float ``sum()`` is ``EngineMath_Sum`` (K-5a1) and a ``sum()`` of bools is a count. This
lint parses the Python files the market batch runs with ``ast`` and matches calls whose function is the name ``sum``
or ``fsum`` only, so ``decimal_sum`` and ``cash_sum`` (the Decimal sums of ``annual.py``, K-5's year-loop port) are
not sites. Each site is keyed by its file, the qualified name of the function around it and its place among that
function's sums, so a line moved by an edit keeps its key. The test fails on a site that is not in ``SITES`` or a
listed site that no longer exists, and prints the count by owner.

Outside the map, named: ``risk_engine/report.py`` (``run_analysis``, the analysis report, which the native batch
does not run; ``REPORT_SITES`` counts its sites so a new one is seen).

    PYTHONPATH=tools:tests python -m unittest test_engine_sum_sites
"""

from __future__ import annotations

import ast
import sys
from collections import Counter
from pathlib import Path
from unittest import TestCase

ROOT = Path(__file__).resolve().parents[1]
TOOLS = ROOT / 'tools'
if sys.version_info < (3, 12):
    raise RuntimeError('The sum ports are of CPython 3.12: run this test on Python 3.12 or later.')

# The files the market batch runs (design M17's inventory).
FILES = ('risk_engine/paths.py', 'risk_engine/native_paths.py', 'risk_engine/market.py', 'risk_engine/generator.py',
         'native_bootstrap.py', 'risk_engine/annual.py')
# Each site: (file, function, place among the function's sums) -> (the VBA that computes it, its owner).
FSUM = 'EngineMath_FSum'
SUM = 'EngineMath_Sum'
COUNT = 'a count (bools: exact in a Long or a whole Double)'
SITES: dict[tuple[str, str, int], tuple[str, str]] = {
    ('risk_engine/paths.py', '_correlation_factor', 1): (FSUM, 'K-7a (EnginePaths.CorrelationFactor)'),
    ('risk_engine/paths.py', '_allocation', 1): (FSUM, 'K-7a (EnginePaths.Allocation)'),
    ('risk_engine/paths.py', '_mix_returns', 1): (FSUM, 'K-7a (EnginePaths.MixReturn, how _apply reaches fsum)'),
    ('risk_engine/paths.py', 'ReturnModel.random_path', 1): (
        'not ported', 'not reached: NativeReturnModel overrides random_path (Python Random)'),
    ('risk_engine/paths.py', 'ReturnModel.account_covariance', 1): (
        'not ported', 'out of scope: the covariance of the report allocations'),
    ('risk_engine/native_paths.py', 'NativeReturnModel.market_path', 1): (
        FSUM, 'K-7a (EnginePaths.MarketPath, the correlated shock)'),
    ('native_bootstrap.py', '_trial_row', 1): (COUNT, 'K-7b (the cut years of a trial row)'),
    ('native_bootstrap.py', '_trial_row', 2): (SUM, 'K-7b (the total real cut of a trial row)'),
    ('native_bootstrap.py', '_opening_year', 1): (SUM, 'K-7b (the opening Roth)'),
    ('native_bootstrap.py', 'bootstrap', 1): ('not ported', 'outside the batch: the layout preflight (a count)'),
    ('native_bootstrap.py', '_stress_years_past', 1): ('not ported', 'outside the batch: the stress years'),
    ('risk_engine/annual.py', 'State.balance', 1): (SUM, "K-5's year loop (the invested Roth)"),
    ('risk_engine/annual.py', 'AnnualModel._surcharge', 1): (COUNT, "K-5's year loop (the IRMAA tier)"),
    ('risk_engine/annual.py', 'AnnualModel._advance', 1): (SUM, "K-5's year loop (sum(access))"),
    ('risk_engine/annual.py', 'AnnualModel._advance', 2): (SUM, "K-5's year loop (sum(draws))"),
    ('risk_engine/annual.py', 'AnnualModel._advance', 3): (SUM, "K-5's year loop (sum(fixed_employer))"),
    ('risk_engine/annual.py', 'AnnualModel._advance', 4): (SUM, "K-5's year loop (sum(access), X)"),
    ('risk_engine/annual.py', 'AnnualModel._advance', 5): (SUM, "K-5's year loop (BF)"),
}
REPORT = 'risk_engine/report.py'
REPORT_SITES = 6


def sites(source: str, name: str) -> list[tuple[str, str, int]]:
    """The sum and fsum calls of one file, keyed by file, enclosing function and place among its sums."""
    found: list[tuple[str, str, int]] = []
    places: Counter[str] = Counter()

    def visit(node: ast.AST, scope: tuple[str, ...]) -> None:
        for child in ast.iter_child_nodes(node):
            inner = scope
            if isinstance(child, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
                inner = (*scope, child.name)
            if (isinstance(child, ast.Call) and isinstance(child.func, ast.Name)
                    and child.func.id in ('sum', 'fsum')):
                function = '.'.join(part for part in scope) or '<module>'
                places[function] += 1
                found.append((name, function, places[function]))
            visit(child, inner)

    visit(ast.parse(source), ())
    return found


def every_site() -> list[tuple[str, str, int]]:
    """The sites of every file of the batch."""
    return [site for name in FILES for site in sites((TOOLS / name).read_text(encoding='utf-8'), name)]


class SumSites(TestCase):
    """The lint and its own check."""

    def test_every_site_is_mapped_and_every_mapped_site_exists(self) -> None:
        found = every_site()
        self.assertEqual(len(found), len(set(found)))
        self.assertEqual(sorted(set(found) - set(SITES)), [], 'a sum site the map does not name')
        self.assertEqual(sorted(set(SITES) - set(found)), [], 'a mapped site that no longer exists')
        owners = Counter(owner.partition(' (')[0] for _, owner in SITES.values())
        print(f'\nsum sites: {len(SITES)} mapped in {len(FILES)} files; by owner: '
              + ', '.join(f'{owner} {count}' for owner, count in sorted(owners.items()))
              + f'; {REPORT} outside the map with {REPORT_SITES} sites')

    def test_the_report_sites_are_counted(self) -> None:
        self.assertEqual(len(sites((TOOLS / REPORT).read_text(encoding='utf-8'), REPORT)), REPORT_SITES)

    def test_a_missing_site_is_found(self) -> None:
        name = 'risk_engine/paths.py'
        planted = (TOOLS / name).read_text(encoding='utf-8') + '\n\ndef planted(values):\n    return fsum(values)\n'
        found = set(sites(planted, name)) - set(SITES)
        self.assertEqual(found, {(name, 'planted', 1)})

    def test_a_textual_sum_is_not_a_site(self) -> None:
        self.assertEqual(sites('def f(x):\n    return decimal_sum(x) + cash_sum(x)\n', 'x.py'), [])
