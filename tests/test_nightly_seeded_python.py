"""N8 input coverage, receipt integrity and planted failures. Never start Calc or Excel."""
from collections import Counter
from collections.abc import Callable
from dataclasses import asdict, replace
import json
from pathlib import Path
import subprocess
import sys
from types import SimpleNamespace
import unittest
from unittest.mock import call, patch

import nightly_parity as runner
import nightly_seeded_python as suite
import seeded_cases as seeds
import test_risk_seeded_cases as original


class SeededNightly(unittest.TestCase):
    def test_listing_and_receipt_merge_do_not_import_the_engine(self) -> None:
        root = Path(__file__).resolve().parent
        subprocess.run([sys.executable, '-I', '-S', '-c',
                        f'import sys; sys.path.insert(0, {str(root)!r}); import nightly_seeded_python as m; '
                        'assert m.PINS["seeds"] == 10000 and "seeded_cases" not in sys.modules'], check=True)

    def test_the_seed_set_is_reproducible_and_fills_each_stratum(self) -> None:
        with patch.object(seeds, 'quote_cash', side_effect=AssertionError), patch.object(
                seeds, 'pool', side_effect=AssertionError), patch.object(seeds, 'local_quote', side_effect=AssertionError):
            expected = suite.population()
            self.assertEqual(expected, suite.population())
        self.assertEqual([s.seed for s in expected], list(range(10000)))
        self.assertEqual(set(Counter((s.state, s.target, s.yielding) for s in expected).values()), {111, 112})
        self.assertEqual(len(seeds.EMPTY), 38)
        parts = [suite.partition(expected, i, 4) for i in range(1, 5)]
        self.assertEqual([len(part) for part in parts], [2556, 2556, 2444, 2444])
        self.assertEqual(sorted(s.seed for part in parts for s in part), list(range(10000)))
        covered = [set((s.state, s.target, s.yielding) for s in part) for part in parts]
        self.assertEqual(sum(map(len, covered)), 90)
        self.assertEqual(set.union(*covered), set(seeds.STRATA))
        for key, count in original.PYTHON_SWEEP.items():
            self.assertEqual(suite.PINS[key], count)
        self.assertEqual(suite.PINS['compared'], 9662)
        self.assertEqual(suite.PINS['swept_cents'], 12421551)
        self.assertEqual(suite.PINS['kept'], 8)
        self.assertEqual(suite.PINS['vba_excluded_strata'], 18)
        with patch.object(seeds, 'derive', return_value=expected[0]):
            with self.assertRaises(ValueError):
                suite.population()

    def test_refuse_out_of_range_and_transposed_shards(self) -> None:
        for shard, of in ((0, 4), (5, 4), (1, 0), (1, 3), (True, 4)):
            with self.assertRaises(ValueError):
                suite.partition([], shard, of)
        with self.assertRaises(ValueError):
            suite.partition(list(reversed(suite.population())), 1, 4)

    def test_runtime_exhaustion_and_invalid_limit(self) -> None:
        for limit in (0, -1, float('nan'), float('inf')):
            with self.assertRaises(ValueError):
                suite.run(1, 4, limit)
        with patch.object(seeds, 'attempt', side_effect=AssertionError):
            result = suite.run(2, 4, 1e-12)
            self.assertEqual((result.state, result.compared), ('timeout', 0))

    @staticmethod
    def attempt(seed: int) -> seeds.Attempt:
        spec = seeds.derive(seed)
        if seed == 1:
            return seeds.Attempt(spec, reason='no aim point', tries=Counter({'no aim point': 20}))
        recipe = seeds.Recipe(seed, 'test 2026', spec.target, spec.yielding, spec.small, 0., 0., 0., 0., 0.)
        return seeds.Attempt(spec, seeds.Case(recipe, spec.state, SimpleNamespace(), ()), tries=Counter(built=1))

    @staticmethod
    def check(case: seeds.Case, *, probe: bool, solve: Callable[..., object]) -> seeds.Checked:
        if not probe:
            raise AssertionError('probe omitted')
        solve()
        return seeds.Checked(case, outcome='funded', swept_cents=10)

    def test_unbuilt_named_and_zero_outcomes_explicit(self) -> None:
        with patch.object(seeds, 'attempt', self.attempt), patch.object(seeds, 'check', self.check):
            with patch.object(seeds, 'solve_funding_counted', return_value=(None, [SimpleNamespace(convert=True)])), patch.object(
                    suite, 'reached', return_value='unclassified'):
                result = suite.run(2, 4, 30.)
        self.assertEqual((result.compared, result.counts['unbuilt']), (2555, 1))
        self.assertEqual(result.counts['seeds'], 2556)
        self.assertEqual(result.counts['no_aim_point'], 1)
        self.assertEqual(result.counts['swept_cents'], 25550)
        self.assertEqual(sum(result.compared_by_field.values()), 2555)
        records = [json.loads(item) for item in result.named]
        self.assertIn({'unbuilt': 1, 'reason': 'no aim point'}, records)
        strata = [row for row in records if 'stratum' in row]
        self.assertEqual(len(strata), 23)
        self.assertEqual(sum(row['attempted'] for row in strata), 2556)
        self.assertTrue(all(row['outcomes']['unfunded'] == 0 and row['outcomes']['review'] == 0 for row in strata))
        self.assertEqual(set(result.between_dollars), set(seeds.STATES))
        self.assertTrue(all(row['reached']['unclassified'] == row['built'] for row in strata))
        self.assertEqual(runner.shard_state(asdict(result))[0], 'differ')
        self.assertIn('ordered unbuilt source IDs', ' '.join(result.named))

    def test_a_bad_try_or_unbuilt_identity_is_red_without_replacement(self) -> None:
        def planted(seed: int) -> seeds.Attempt:
            if seed == 1:
                return seeds.Attempt(seeds.derive(1), reason='needs review', reviews=['planted'])
            if seed == 5:
                return self.attempt(9)
            return self.attempt(seed)
        with patch.object(seeds, 'attempt', planted), patch.object(seeds, 'check', self.check):
            with patch.object(seeds, 'solve_funding_counted', return_value=(None, [SimpleNamespace(convert=True)])), patch.object(
                    suite, 'reached', return_value='unclassified'):
                result = suite.run(2, 4, 30.)
        self.assertNotEqual(runner.shard_state(asdict(result))[0], 'pass')
        for text in ('planted', 'seed 5'):
            self.assertIn(text, ' '.join(result.named))

    def test_red_case_and_exception_keep_seed_and_exact_recipe(self) -> None:
        def planted(case: seeds.Case, *, probe: bool, solve: Callable[..., object]) -> seeds.Checked:
            if case.recipe.seed == 5:
                raise ValueError('planted E3')
            if case.recipe.seed == 9:
                solve()
                return seeds.Checked(case, 'unfunded', known=[(seeds.W2, 'planted W2')])
            return self.check(case, probe=probe, solve=solve)
        with patch.object(seeds, 'attempt', self.attempt), patch.object(seeds, 'check', planted):
            with patch.object(seeds, 'solve_funding_counted', return_value=(None, [SimpleNamespace(convert=True)])), patch.object(
                    suite, 'reached', return_value='unclassified'):
                result = suite.run(2, 4, 30.)
        self.assertNotEqual(runner.shard_state(asdict(result))[0], 'pass')
        for text in ('planted E3', 'W2', 'seed 5', 'seed 9', '0x0.0p+0'):
            self.assertIn(text, ' '.join(result.named))

    def test_actual_draw_diagnostics_do_not_echo_the_aim(self) -> None:
        facts = SimpleNamespace(allocation=SimpleNamespace(mandatory=4., capacity=20.))
        case = self.attempt(5).case
        self.assertIsNotNone(case)
        case = replace(case, year=SimpleNamespace(facts=facts))
        actual = seeds.Checked(case, 'funded', 7.)
        pieces = (seeds.Piece(4., 7., 0., False, frozenset({seeds.STAIRCASE})),
                  seeds.Piece(7., 15., 1., False, frozenset()),
                  seeds.Piece(15., 20., 0., False, frozenset()))
        points = [SimpleNamespace(name='roth_layer_1', draw=9.), SimpleNamespace(name='brokerage', draw=17.)]
        with patch.object(seeds, 'points_of', return_value=points), patch.object(
                seeds, 'pieces', return_value=pieces) as lookup:
            for draw, target in [(4., 'mandatory'), (5., 'interior'), (7., 'staircase'), (9., 'roth layer'),
                                 (10., 'quadratic'), (15., 'knot'), (17., 'exhaustion'),
                                 (20., 'capacity'), (21., 'unclassified')]:
                with self.subTest(draw=draw):
                    self.assertEqual(suite.reached(replace(actual, draw=draw), False), target)
            self.assertIn(call(facts, False), lookup.call_args_list)
            with patch.object(seeds, 'pieces', side_effect=seeds.NeedsReview('unclassified')):
                self.assertEqual(suite.reached(actual, True), 'unclassified')

    def test_final_pass_is_observed_from_one_actual_solve(self) -> None:
        case = self.attempt(5).case
        result = seeds.Checked(case, 'funded', 10.)

        def check(given: seeds.Case, *, probe: bool, solve: Callable[..., object]) -> seeds.Checked:
            self.assertIs(given, case)
            self.assertTrue(probe)
            solve('tax', 'income', 'cash', exact=False)
            return result

        passes = (SimpleNamespace(convert=True), SimpleNamespace(convert=False))
        with patch.object(seeds, 'check', check), patch.object(
                seeds, 'solve_funding_counted', return_value=('answer', passes)) as compute:
            self.assertEqual(suite.checked(case), (result, False))
            compute.assert_called_once_with('tax', 'income', 'cash', exact=False)
        with patch.object(seeds, 'check', return_value=result), self.assertRaisesRegex(ValueError, 'Missing final'):
            suite.checked(case)

    def test_the_minimum_is_checked_per_stratum_and_unbuilt_swaps_are_detected(self) -> None:
        def thin(seed: int) -> seeds.Attempt:
            if seed % 90 == 1 and seed > 24 * 90:
                return seeds.Attempt(seeds.derive(seed), reason='no aim point', tries=Counter({'no aim point': 20}))
            return self.attempt(seed)

        for fn, expected in ((thin, 'Incomplete stratum'), (self.attempt, 'ordered unbuilt source IDs')):
            ids = [s.seed for s in suite.partition(suite.population(), 2, 4) if fn(s.seed).case is None]
            witness = ids if fn is thin else [ids[0] + 4]
            pins = list(suite.NO_AIM)
            pins[1] = suite.digest(witness)
            with patch.object(seeds, 'attempt', fn), patch.object(seeds, 'check', self.check), patch.object(
                    seeds, 'solve_funding_counted', return_value=(None, [SimpleNamespace(convert=True)])), patch.object(
                    suite, 'reached', return_value='unclassified'), patch.object(suite, 'NO_AIM', tuple(pins)):
                result = suite.run(2, 4, 30.)
            self.assertEqual(result.differing, 1)
            self.assertIn(expected, result.first[0]['actual'])
