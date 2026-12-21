"""K8 full conversion population and independent controls for the chained active-request comparison."""
from collections import Counter
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import conversion_matrix as matrix
import engine_conversion_fixture as fixture
import engine_parity as parity


class Offline(unittest.TestCase):
    """Exercise populations and I9f even on machines without Calc."""

    def test_selectors_and_cross_product(self) -> None:
        """Retain two Oregon Marketplace years independently of premiums and subsidy eligibility."""
        selectors = matrix.population()
        self.assertEqual(len(selectors), 13)
        self.assertEqual(sum(map(len, selectors.values())), 39)
        self.assertEqual([name for name, years in selectors.items() if 'marketplace' in years],
                         ['or-single', 'or-joint'])
        self.assertEqual(selectors['or-single'], {'default': 0, 'marketplace': 63, 'mandatory': 75, 'last': 98})
        self.assertEqual(selectors['ks-joint'], {'default': 0, 'last': 68})
        self.assertEqual(sum(len(rows) for rows in selectors.values()) * 3 * 6, 702)
        for limit in matrix.LIMITS:
            base = fixture.controls.default_opening('tx-joint')
            requests = matrix.requests(base)
            self.assertEqual(len(requests), 6)
            self.assertGreater(requests[1], 0.)
            self.assertEqual(requests[3], fixture.cv.upper_bound(base) + 1.)
            self.assertEqual(requests[4], 1e12)
            self.assertEqual(requests[5], base.cash.requested_conversion)
            self.assertEqual(len(fixture.cv.grid_requests(fixture.cv.upper_bound(base), display_limit=limit)),
                             {250000.: 51, .49: 2, 0.: 1}[limit])

    def test_active_fields_and_reasons_are_independent_of_the_expected_population(self) -> None:
        """Corrupt VBA's second-run request, each transaction field, pass count and permission."""
        for name in ('tx-joint', 'or-joint'):
            model = fixture.controls.household(name)
            base = fixture.controls.default_opening(name)
            actual, _ = fixture.expected(2, model, (0, base.cash.requested_conversion, 0.))
            self.assertEqual(fixture.classify(actual, 2), 'matched' if name == 'tx-joint' else 'allowance differs')
            if name == 'tx-joint':
                for column in (1, 2, 8, 9, 10, 11, 17, 18):
                    with self.subTest(column=column), self.assertRaises(ValueError):
                        fixture.classify({**actual, (2, 0, 53, column): -1.}, 2)
                self.assertEqual(fixture.classify({**actual, (2, 1, 14, 1): 2.}, 2), 'retried')
                self.assertEqual(fixture.classify({**actual, (2, 1, fixture.PERMISSION, 1): 0.}, 2),
                                 'allowance differs')

    def test_active_case_retains_the_allowance_reason_and_sign_of_zero(self) -> None:
        """A matched year relabeled by a retry or a swallowed minus sign must fail."""
        model = fixture.controls.household('tx-joint')
        cells, _ = fixture.expected(3, model, (0, 0., 0.))
        self.assertEqual(fixture.classify(cells, 3), 'matched')
        with self.assertRaisesRegex(ValueError, 'custom column 1'):
            fixture.classify({**cells, (3, 0, 53, 1): -0.}, 3)
        with self.assertRaisesRegex(ValueError, 'selected age'):
            fixture.expected(2, model, (95, 0., 0.), selected=fixture.controls.default_opening('tx-joint'))

    def test_real_route_uses_the_selected_active_request(self) -> None:
        """The uninstrumented harness must select its later-year opening before copying the request."""
        code = parity.loader_sources()['ParityConversion']
        self.assertIn('ElseIf lines(1) = "matrix" Then', code)
        self.assertIn('If counted <> 13 Then', code)
        self.assertIn('EnginePlan_Count(v(p + 1) - EnginePlan_Number(8))', code)
        self.assertIn('If mComparable <> 48 Then', code)
        self.assertIn('If mComparable <> 9 Then', code)


class LiveMatrix(unittest.TestCase):
    """One independent Calc call per display limit, using the source harness."""

    def test_chained_matrix(self) -> None:
        """Compare the entire sparse ledger, exact active snapshots and both replay legs."""
        with TemporaryDirectory(prefix='conversion-matrix-') as temp:
            folder = Path(temp).resolve()
            profile = folder / 'profile'
            status, message = parity.settle(parity.create_profile(profile), required=parity.calc_required())
            if status == 'skip':
                self.skipTest(message)
            self.assertEqual(status, 'run', message)
            manifest = {'tools_tree': fixture.quote.tools_tree()}
            self.assertRegex(manifest['tools_tree'], r'^[a-f0-9]{40}$')
            parity.install_profile(profile, parity.loader_sources())
            fixture.quote.check_tree(manifest)
            self.addCleanup(fixture.quote.check_tree, manifest)
            matrix.run(self, profile, folder)


class Oracle(unittest.TestCase):
    """Price and inspect every matrix case without invoking a spreadsheet application."""

    def test_every_exported_request_and_opening(self) -> None:
        """Require the right selected year, isolated opening and active-request marker on the wire."""
        import engine_fixture as io
        plans = matrix.population()
        for limit in matrix.LIMITS:
            with TemporaryDirectory() as temp:
                folder = Path(temp)
                expected = matrix.export(folder, limit, plans)
                matrix.verify_population(self, expected, limit)
                widths = Counter(n for n, group, _, _ in expected if group == 1)
                number = 0
                for pos, (name, years) in enumerate(plans.items(), 1):
                    path = folder / str(pos)
                    data = io.read_values(path / 'requests.txt')
                    self.assertEqual(data[0], 6 * len(years))
                    self.assertEqual(len(data), 1 + 8 * data[0])
                    opening_age = fixture.controls.household(name).opening_age
                    for i, age in enumerate(years.values()):
                        for j in range(6):
                            number += 1
                            start = 1 + 8 * (6 * i + j)
                            custom = expected[number, 0, 53, 1]
                            self.assertEqual(data[start:start + 8], [1., age, 1., -1. if j == 5 else custom, 1.,
                                                                     limit, float(j == 5), 1.])
                            held = io.read_values(path / f'opening{number}.txt')
                            self.assertEqual(len(held), widths[number])
                            self.assertEqual(held[1] - opening_age + 5, expected[number, 0, 54, 1])
                            self.assertEqual([v.hex() for v in held],
                                             [expected[number, 1, k, 1].hex() for k in range(1, widths[number] + 1)])
                self.assertEqual(number, 234)
