"""K8 full conversion population and independent controls for the chained active-request comparison."""
from collections import Counter
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import conversion_matrix as matrix
import engine_conversion_fixture as fixture
import engine_parity as parity


def worker(value: str | None) -> tuple[int, int]:
    """An unpartitioned local run owns the whole population."""
    if value is None:
        return 0, 1
    if value not in ('0', '1', '2', '3'):
        raise ValueError('Invalid conversion matrix group.')
    return int(value), 4


class Offline(unittest.TestCase):
    """Exercise populations and I9f even on machines without Calc."""

    def test_grid_partitions_retain_every_request(self) -> None:
        owners = [matrix.owners(*worker(str(i))) for i in range(4)]
        self.assertCountEqual([n for group in owners for n in group], list(range(1, 14)))
        self.assertEqual(worker(None), (0, 1))
        self.assertEqual(sum(map(len, owners)), 13)
        for value in ('', '-1', '4', '00', '0/4'):
            with self.subTest(value=value), self.assertRaises(ValueError):
                worker(value)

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
    """One independent Calc call per household and limit, using the source harness."""

    def test_positive_active_request(self) -> None:
        """A zero substituted for the VBA copy must fail for the active request."""
        with TemporaryDirectory(prefix='positive-request-') as temp:
            folder = Path(temp).resolve()
            profile = folder / 'profile'
            self.install(profile)
            matrix.positive(self, folder, profile)

    def install(self, profile: Path) -> None:
        """Install the clean loader and check the source tree before and after use."""
        status, message = parity.settle(fixture.create_profile(profile), required=parity.calc_required())
        if status == 'skip':
            self.skipTest(message)
        self.assertEqual(status, 'run', message)
        manifest = {'tools_tree': fixture.quote.tools_tree()}
        self.assertRegex(manifest['tools_tree'], r'^[a-f0-9]{40}$')
        parity.install_profile(profile, parity.loader_sources())
        fixture.quote.check_tree(manifest)
        self.addCleanup(fixture.quote.check_tree, manifest)

    def test_chained_matrix(self) -> None:
        """Compare the entire sparse ledger, exact active snapshots and both replay legs."""
        with TemporaryDirectory(prefix='conversion-matrix-') as temp:
            folder = Path(temp).resolve()
            profile = folder / 'profile'
            self.install(profile)
            slot, slots = worker(os.environ.get('ENGINE_GRID_GROUP'))
            matrix.run(self, profile, folder, slot=slot, slots=slots)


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


class OfflineSlices(unittest.TestCase):
    """Exercise the real manifest, binary wire and receipt checks with no spreadsheet process."""

    def test_money_must_come_from_the_active_opening(self) -> None:
        """The active input on the wire is deliberately invalid until the VBA copy takes place."""
        with TemporaryDirectory() as temp:
            root = Path(temp)
            ledger = matrix.positive(self, root, None)
            sent = fixture.io.read_values(root / '1' / 'requests.txt')
            self.assertEqual(sent[0], 18)
            for n, age in ((6, 0), (12, 75), (18, 95)):
                self.assertEqual(sent[8 * n - 7:8 * n + 1], [1., age, 1., -1., 1., 0., 1., 1.])
                self.assertEqual(ledger[n, 1, fixture.REQUEST, 1], 10000.)
                self.assertEqual(ledger[n, 0, 53, 1], 10000.)
                with self.assertRaisesRegex(ValueError, 'custom column 1'):
                    fixture.classify({**ledger, (n, 0, 53, 1): 0.}, n)
            self.assertEqual(ledger[6, 0, 53, 2], 10000.)
            self.assertEqual(ledger[6, 0, 53, 3], 1.)

    def test_partition(self) -> None:
        plans = matrix.population()
        spans = matrix.spans(plans)
        self.assertEqual([n for _, span in spans for n in span], list(range(1, 235)))
        self.assertEqual([(plans[name]['last'], span.start, span.stop - 1) for name, span in spans[7:11]],
                         [(68, 127, 138), (68, 139, 150), (98, 151, 174), (98, 175, 198)])
        self.assertEqual(matrix.owners(0, 1), list(range(1, 14)))
        self.assertEqual(sorted(n for i in range(3) for n in matrix.owners(i, 3)), list(range(1, 14)))
        for slot, slots in ((-1, 3), (3, 3), (0, 0), (0, 14)):
            with self.assertRaises(ValueError):
                matrix.owners(slot, slots)
        for wrong in (dict(reversed(plans.items())), dict(list(plans.items())[:-1]),
                      {**plans, 'or-joint': {**plans['or-joint'], 'marketplace': 64}}):
            with self.assertRaises(AssertionError):
                matrix.spans(wrong)
        source = parity.loader_sources()['ParityConversion']
        self.assertIn('ElseIf lines(1) = "matrix-slice" Then', source)
        self.assertIn('Household f, folderName & "/" & CStr(ordinal), ordinal = 1', source)
        self.assertIn('If mExample <> last Then Refuse', source)
        self.assertIn('If mComparable <> comparable Then Refuse', source)

    def test_raw_receipts_and_exact_replay(self) -> None:
        import json
        from unittest.mock import patch
        import conversion_capture as capture

        with (patch.object(matrix, 'export') as export, patch.object(matrix.time, 'monotonic', return_value=1801.),
              self.assertRaises(fixture.HostStopped)):
            matrix.run_limit(self, Path('profile'), Path('matrix'), 0., {}, timeout=10., deadline=1800.)
        export.assert_not_called()
        for plan in matrix.population():
            for display in matrix.LIMITS:
                with self.subTest(plan=plan, display=display):
                    expected_s = 2484 if (plan, display) == ('mo-joint', 250000.) else 950
                    self.assertEqual(capture.host_limit(plan, display), expected_s)
        with TemporaryDirectory() as root, patch.object(fixture.quote, 'tools_tree', return_value='a' * 40):
            target = Path(root) / 'texas-example'
            expected = {(1, 0, 53, 1): -0., (2, 3, 1, 2): 12345.67}
            inputs = Path(root) / '1'
            inputs.mkdir()
            request = inputs / 'requests.txt'
            request.write_text('first')

            def record(profile, entry, env, *, done, started, limit):
                self.assertEqual(entry, fixture.ENTRY)
                self.assertGreater(limit, 0.)
                self.assertEqual((done.parent / '1' / request.name).read_text(), 'first')
                started.write_text('started')
                fixture.io.write_ledger(done.parent / 'actual.txt', expected)
                done.write_text('done')
                return parity.Outcome('done', .1)

            def run(profile=None, want=expected, limit=0., tree='a' * 40, deadline=None):
                return capture.capture(self, profile, target, inputs, want, limit, tree, deadline)

            with patch.object(parity, 'run_macro', side_effect=record) as host:
                with self.assertRaisesRegex(ValueError, 'Missing'):
                    run()
                with self.assertRaises(fixture.HostStopped):
                    run(Path('profile'), deadline=0.)
                # The per-plan cap and the shard deadline still apply after writing the manifest.
                with (patch.object(capture.time, 'monotonic', side_effect=[1., 2., 2.]),
                      self.assertRaises(fixture.HostStopped)):
                    run(Path('profile'), deadline=2.)
                host.assert_not_called()
                self.assertFalse(target.exists())
                with (patch.object(capture.time, 'monotonic', side_effect=[1., 952., 952.]),
                      self.assertRaises(fixture.HostStopped)):
                    run(Path('profile'), deadline=1801.)
                host.assert_not_called()
                self.assertFalse(target.exists())
                with patch.object(capture.time, 'monotonic', side_effect=[1., 101., 101.5, 102.]):
                    self.assertEqual(run(Path('profile'), deadline=1801.), expected)
                self.assertEqual(host.call_args.kwargs['limit'], 850.)
                with self.assertRaises(ValueError):
                    run(Path('profile'), deadline=1.)
                self.assertEqual(run(Path('profile')), expected)
                self.assertEqual(run(), expected)
                self.assertEqual(run(Path('profile')), expected)
                host.assert_called_once()
            with self.assertRaises(fixture.LedgerDifference):
                run(want={**expected, (1, 0, 53, 1): 0.})
            for key in ({'limit': .49}, {'tree': 'b' * 40}):
                with self.assertRaises((ValueError, AssertionError)):
                    run(**key)
            request.write_text('second')
            with self.assertRaises(ValueError):
                run()
            request.write_text('first')
            for file in ('1/requests.txt', 'manifest.txt', 'started.txt', 'done.txt', 'actual.txt'):
                path = target / file
                prior = path.read_bytes()
                path.write_bytes(prior + prior)
                with self.assertRaises(ValueError):
                    run()
                path.write_bytes(prior)
            receipt = target / 'receipt.json'
            saved = receipt.read_bytes()
            for bad in (None, -1, 0, True, '1', 950.01, float('inf'), float('nan')):
                receipt.write_text(json.dumps(dict(json.loads(saved), seconds=bad)))
                with self.subTest(seconds=bad), self.assertRaises(ValueError):
                    run()
            receipt.write_bytes(saved)
            (target / 'error.txt').touch()
            with self.assertRaises(ValueError):
                run()
            self.assertGreaterEqual(json.loads((target / 'receipt.json').read_text())['seconds'], 0.)
