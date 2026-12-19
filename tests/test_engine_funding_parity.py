"""The VBA funding walk (unit K-5) against Python: the host probes and EngineMath, and the end-state tests held red.

Design ``r3/design-k5.md``. Unit K-5a1 builds the ``legal`` mode of ``ParityFunding`` with the direct host probes of
section 4.7 and ``EngineMath`` (``Ulp``, the compensated ``Sum`` and the plain ``Accumulate``), all compared with
Python by hex in headless LibreOffice. Every end-state test of design section 5 is here already, as an expected
failure: each holds the assertions it must pass, and fails today only because its part is not built. The unit named
in each test's name removes its marker; a red test that starts to pass fails the run (an unexpected success).

A host run that does not finish (a timeout, no ``soffice``) is never a red test's expected failure: ``tearDown``
fails it with ``ENGINE_PARITY_REQUIRE_CALC=1`` and skips it otherwise, naming the reason. ``RedTests`` shows this
without LibreOffice. The module prints, at its end, each Calc test's wall-clock time and the count of tests it
skipped, which must be 0 with ``ENGINE_PARITY_REQUIRE_CALC=1``.

    PYTHONPATH=tools:tests python -m unittest test_engine_funding_parity
"""

from __future__ import annotations

import importlib
import json
import math
import os
import re
import sys
import time
from collections import Counter
from collections.abc import Callable
from fractions import Fraction
from itertools import accumulate
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase, TestResult, expectedFailure, main
from unittest.mock import patch

import engine_funding_export as export
import engine_parity as parity
from engine_fixture import Manifest, bits, read_ledger, write_ledger, write_manifest
from parity_fields import FIELDS, PROBE_FIELDS, fields_digest, mode_fields

ROOT = Path(__file__).resolve().parents[1]
HARNESS = ROOT / 'tools' / 'vba' / 'harness' / 'ParityFunding.bas'
ENTRY = 'Standard.ParityFunding.ParityFunding_Run'
CONTROLS = ROOT / 'tests' / 'reference' / 'k5_controls.json'
SEEDS = ROOT / 'tests' / 'reference' / 'walk_seeds.json'
# The K-5a1 probe set: its size, the values it compares (each probe's status and values) and the subnormal values
# counted on both sides (7 a side: three "subnormals kept" answers, the sum and the three running sums of the list of
# smallest doubles; format edges on purpose, like the transport's stub).
PROBES = 3220
COMPARED = 6564
SUBNORMAL = 14
# Wall-clock limit of the probe run: 7.8 s of LibreOffice on the Mac (26.8.3, three runs 7.7 to 7.8 s), times the
# 1.7 hosted-runner factor K-4 measured, plus 50%, rounded up.
PROBE_LIMIT = 20.0
# The 10,000 seeds of generator v4 (design 5, test 1), as test_risk_seeded_cases with RISK_SEEDED_CASES=10000 prints
# them at integration/1.8.0 e983caa0 (631 s): 9,662 built, 338 unbuilt (no aim point), 7,296 funded, 2,366 unfunded,
# none between dollars or for review, 361 paid inside the allowance. The design's figures (9,656, 344, 7,291, 2,365,
# 357) were printed at fb903739; which later integration merge moved them is not traced here (an open item).
SEEDED = {'seeds': 10000, 'built': 9662, 'unbuilt': 338, 'funded': 7296, 'unfunded': 2366, 'between_dollars': 0,
          'review': 0, 'allowance': 361}
# The synthetic margins of test_risk_funding_direct (LegalSetTests, HandPricedTests, SmallDomainTests): its
# tearDownModule prints "288 synthetic margins equal the legal set" at this tree.
SYNTHETIC = 288
# The regression cases of design 5, test 2, by name: the kept seeds of walk_seeds.json, the seeds of the first and
# second batch that each walk fix was found on, and the five controls.
REGRESSION_SEEDS = (3927, 64, 320, 501, 1671, 2031, 2210, 2661, 2840, 3110, 3470, 3561, 3921, 4731, 5180, 5450, 5451,
                    5540, 5810, 5914, 7341, 8420, 8515, 8705, 8961, 9320, 9681, 9860, 9950, 6711, 7790, 7791, 14271,
                    16705)
# Each red test, the mode it runs first and the unit that removes its marker. The unit that builds the mode is named
# in the harness's refusal ("is not built yet (unit K-5b)"); test 3's table mode comes with K-5b, its full margin set
# with K-5c.
RED = {
    'test_red_until_k5d_the_vba_walk_equals_python_on_the_seeded_cases': ('funding', 'K-5d'),
    'test_red_until_k5d_every_walk_regression_case_equals_python_by_hex': ('funding', 'K-5d'),
    'test_red_until_k5c_the_vba_walk_on_the_synthetic_margins': ('table', 'K-5c'),
    'test_red_until_k5d_the_vba_walk_on_every_recorded_year': ('funding', 'K-5d'),
    'test_red_until_k5a2_the_legal_probes_equal_python': ('legal', 'K-5a2'),
    'test_red_until_k5f_the_chained_leg_equals_python_on_every_population': ('base', 'K-5f'),
    'test_red_until_k5f_a_planted_identity_fault_ends_the_run_failed': ('base', 'K-5f'),
    'test_red_until_k5d_the_hand_priced_controls_equal_python': ('funding', 'K-5d'),
}
# The seeded mutants of K-5a1 (about 85 s of Calc on the Mac, so they run every time): module, text replaced (once), its replacement, and the probe
# checks whose answers must differ. An empty set is an equivalent mutant, with the reason. Of design section 9's list,
# three apply to this unit (Ulp capped at 2^60, a plain sum for the compensated one, a compensated accumulate); every
# other is owned by K-5a2 to K-5f, and the chained-comparison mutant of the lint is the planted snippet of test_vba_lint.
MUTANTS: dict[str, tuple[str, str, str, frozenset[str]]] = {
    'Ulp capped at 2^60': ('EngineMath', 'Do While p <= x * 0.5', 'Do While p <= x * 0.5 And p < 1E+18',
                           frozenset({'Ulp'})),
    'Ulp doubles before its test (overflow)': ('EngineMath', 'Do While p <= x * 0.5', 'Do While p * 2 <= x',
                                               frozenset({'Ulp'})),
    'Ulp without its domain check': ('EngineMath', 'If Not (x >= 1) Then Fault', "If False Then Fault",
                                     frozenset({'Ulp domain'})),
    'a plain sum for the compensated one': ('EngineMath', 'If carried <> 0 Then total = total + carried', "",
                                            frozenset({'compensated sum'})),
    'the sum starts from its first term': ('EngineMath', '    total = 0\n    carried = 0\n    For k = first To last',
                                           '    total = values(first)\n    carried = 0\n    For k = first + 1 To last',
                                           frozenset({'compensated sum'})),
    'the correction added even when zero': ('EngineMath', 'If carried <> 0 Then total = total + carried',
                                            'total = total + carried', frozenset()),
    'Abs(total) > Abs(x) for >=': ('EngineMath', 'If Abs(total) >= Abs(x) Then', 'If Abs(total) > Abs(x) Then',
                                   frozenset()),
    'a compensated accumulate': ('EngineMath', 'totals(k) = totals(k - 1) + values(k)',
                                 'totals(k) = EngineMath_Sum(values, first, k)', frozenset({'plain accumulate'})),
    'the first running sum from 0.0': ('EngineMath', 'totals(first) = values(first)', 'totals(first) = 0 + values(first)',
                                       frozenset({'plain accumulate'})),
    'Fix for Int in the host probe': ('ParityFunding', 'value = Int(operands(1))', 'value = Fix(operands(1))',
                                      frozenset({'Int is floor near 2^52'})),
    'the product error left to the host': ('ParityFunding', 'ProductError = a2 * b2 - (((x - a1 * b1) - a2 * b1) - a1 * b2)',
                                           'ProductError = a * b - x', frozenset({'product error term'})),
}
# Why each equivalent mutant cannot be told apart, so it is not a gap.
EQUIVALENT = {
    'the correction added even when zero': 'the total is never -0.0 (it starts at +0 and a sum of doubles is -0 only '
                                           'when both are -0), and t + 0 = t, t + -0 = t for every other t',
    'Abs(total) > Abs(x) for >=': 'when |total| = |x| the sum is exact and both branches add (+0)',
}
MODE_UNITS = {'funding': 'K-5b', 'table': 'K-5b', 'base': 'K-5f', 'audit': 'K-5f', 'paths': 'K-5f', 'legal': 'K-5a2'}
TIMES: dict[str, float] = {}
SKIPPED: list[str] = []


class HostDidNotFinish(Exception):
    """A red test's host run timed out or had no ``soffice``. ``tearDown`` fails or skips the test."""


def counts_in(path: Path) -> dict[str, int]:
    """A file of ``name count`` lines; a name written twice is refused."""
    rows = [row.split(' ') for row in path.read_text(encoding='ascii').splitlines()]
    if any(len(row) != 2 for row in rows) or len({row[0] for row in rows}) != len(rows):
        raise ValueError(f'{path.name} is not one "name count" line per name.')
    return {name: int(count) for name, count in rows}


def held_constants(pattern: str) -> dict[str, str]:
    """The private constants of ParityFunding.bas whose names match ``pattern``, by name."""
    text = HARNESS.read_text(encoding='ascii')
    return dict(re.findall(rf'^Private Const ({pattern}) As \w+ = (\S+)$', text, re.MULTILINE))


def tearDownModule() -> None:
    """Print each Calc test's wall-clock time and the skips, so a figure in a description comes from a run."""
    for name, seconds in sorted(TIMES.items()):
        print(f'\n{name}: {seconds:.1f} s', end='')
    print(f'\ntest_engine_funding_parity: {len(SKIPPED)} skipped' + ''.join(f'\n  {reason}' for reason in SKIPPED))


class ProbeSet(TestCase):
    """The probe set and the harness's codes, without LibreOffice."""

    def test_the_harness_holds_the_export_codes_and_the_probe_digest(self) -> None:
        ops = {name[3:].lower(): int(value) for name, value in held_constants(r'OP_\w+').items()}
        self.assertEqual(ops, export.OPS)
        self.assertEqual(held_constants('PROBE_FIELDS_DIGEST'), {'PROBE_FIELDS_DIGEST': f'"{fields_digest(PROBE_FIELDS)}"'})
        self.assertEqual(mode_fields('legal'), PROBE_FIELDS)
        self.assertEqual(int(held_constants('SPLIT_FACTOR')['SPLIT_FACTOR']), 2 ** 27 + 1)

    def test_every_host_property_has_its_probes(self) -> None:
        checks = Counter(probe.check for probe in export.k5a1_probes())
        self.assertEqual(checks, Counter({
            'product error term': 5, 'no fused multiply-add': 3, 'double rounding (add)': 6, 'double rounding (mul)': 6,
            'Int is floor near 2^52': 8, 'plain subtraction': 2, 'plain comparison': 3, 'Sqr correctly rounded': 7,
            'subnormals kept': 4, 'Ulp': 3072, 'Ulp domain': 7, 'compensated sum': 73, 'plain accumulate': 24}))
        self.assertEqual(sum(checks.values()), PROBES)
        self.assertEqual(len(export.expected_ledger(export.k5a1_probes())), COMPARED)

    def test_the_double_rounding_and_product_probes_show_what_they_claim(self) -> None:
        for probe in export.host_probes():
            if not (probe.check.startswith('double rounding') or probe.check == 'product error term'):
                continue
            with self.subTest(check=probe.check, operands=probe.operands):
                a, b = (Fraction(value) for value in probe.operands)
                if probe.check.startswith('double rounding'):
                    exact = a + b if probe.op == 'add' else a * b
                    self.assertTrue(export.double_rounded(exact))
                    self.assertEqual(Fraction(probe.expected[0]), export.round_bits(exact, 53))
                if probe.check == 'product error term':
                    self.assertEqual(Fraction(probe.operands[0] * probe.operands[1]) + Fraction(probe.expected[0]), a * b)
        self.assertEqual(export.round_bits(Fraction(1) + Fraction(2) ** -53 + Fraction(2) ** -64, 53),
                         1 + Fraction(2) ** -52)

    def test_the_ulp_probes_reach_every_power_and_the_domain(self) -> None:
        probes = export.ulp_probes()
        powers = {math.frexp(probe.operands[0])[1] - 1 for probe in probes
                  if probe.check == 'Ulp' and math.frexp(probe.operands[0])[0] == 0.5}
        self.assertEqual(powers, set(range(1024)))
        self.assertIn(math.ldexp(1.0, 60), [probe.operands[0] for probe in probes])
        self.assertIn(sys.float_info.max, [probe.operands[0] for probe in probes])
        self.assertEqual({probe.status for probe in probes if probe.check == 'Ulp domain'}, {export.MATH_FAULT})

    def test_the_sum_and_accumulate_probes_tell_compensated_from_plain(self) -> None:
        # A plain sum differs from Python's sum() on 22 lists, so a port without compensation is red; a compensated
        # accumulate differs from the plain one on 15 lists, so a port that compensates it is red too.
        sums = export.sum_probes()
        self.assertEqual(sum(bits(export.plain_sum(probe.operands)) != bits(probe.expected[0]) for probe in sums), 22)
        self.assertEqual(min(len(probe.operands) for probe in sums if probe.operands not in ((), (5.0,), (-0.0,))), 3)

        def compensated(terms: tuple[float, ...]) -> tuple[float, ...]:
            return tuple(float(sum(terms[:k])) if k > 1 else terms[0] for k in range(1, len(terms) + 1))

        self.assertEqual(sum(tuple(map(bits, compensated(probe.operands))) != tuple(map(bits, probe.expected))
                             for probe in export.accumulate_probes()), 15)
        self.assertEqual(bits(export.accumulate_probes()[0].expected[0]), bits(-0.0))
        self.assertEqual(bits(next(probe for probe in sums if probe.operands == (-0.0, -0.0, -0.0)).expected[0]),
                         bits(0.0))

    def test_cpython_adds_a_whole_number_int_term_without_compensation(self) -> None:
        # The named limit of EngineMath_Sum: its terms are floats. An int term after the first float is added plainly.
        terms = [1e16, 1.0, -1e16]
        self.assertEqual(sum(terms), 1.0)
        self.assertEqual(sum([1e16, 1, -1e16]), 0.0)

    def test_the_checker_names_a_one_ulp_change(self) -> None:
        with TemporaryDirectory() as directory:
            folder = Path(directory)
            export.write_probes(folder, export.k5a1_probes())
            rows, _ = read_ledger(folder / 'expected.txt', PROBE_FIELDS)
            key = next(key for key, value in rows.items() if key[3] == 2 and value != 0.0)
            write_ledger(folder / 'actual.txt', {**rows, key: math.nextafter(rows[key], math.inf)})
            report = parity.compare(folder / 'expected.txt', folder / 'actual.txt', PROBE_FIELDS, subnormal_allowed=True)
            self.assertEqual((report.differing, report.first[0].year), (1, key[2]))


class FundingInLibreOffice(TestCase):
    """The funding harness beside the kernel modules in headless LibreOffice, one process at a time."""

    created: parity.Outcome
    profile: Path
    folder: Path
    did_not_finish: parity.Outcome | None = None
    started: float = 0.0

    @classmethod
    def setUpClass(cls) -> None:
        scratch = TemporaryDirectory(prefix='engine-funding-')
        cls.addClassCleanup(scratch.cleanup)
        cls.profile = Path(scratch.name).resolve() / 'profile'
        cls.folder = Path(scratch.name).resolve() / 'fixture'
        started = time.monotonic()
        cls.created = parity.create_profile(cls.profile)
        if cls.created.status == 'done':
            parity.install_profile(cls.profile, parity.loader_sources())
        TIMES['profile (created and installed)'] = time.monotonic() - started

    def setUp(self) -> None:
        self.did_not_finish = None
        self.started = time.monotonic()
        self.settled(self.created)

    def tearDown(self) -> None:
        TIMES[self.id().rpartition('.')[2]] = time.monotonic() - self.started
        # Outside the expected-failure marker: a red test whose host run did not finish is failed or skipped here.
        if self.did_not_finish is not None:
            self.settled(self.did_not_finish)

    def settled(self, outcome: parity.Outcome) -> None:
        """Apply the fail-not-skip rule to an outcome that should have been ``done``."""
        verdict, reason = parity.settle(outcome, required=parity.calc_required())
        if verdict == 'fail':
            self.fail(reason)
        if verdict == 'skip':
            SKIPPED.append(f'{self.id()}: {reason}')
            self.skipTest(reason)

    def run_mode(self, mode: str, counts: dict[str, int] | None = None, *, limit: float = 60.0) -> parity.Outcome:
        """Run ParityFunding on the fixture folder; a manifest is written first unless the caller wrote one."""
        self.folder.mkdir(parents=True, exist_ok=True)
        if mode != 'legal' or counts is not None:
            write_manifest(self.folder, Manifest(mode, fields_digest(mode_fields(mode)), counts or {}))
        return parity.run_macro(self.profile, ENTRY, {parity.FOLDER_VARIABLE: str(self.folder)},
                                done=self.folder / 'done.txt', limit=limit, started=self.folder / 'started.txt')

    def built(self, mode: str, counts: dict[str, int] | None = None, *, limit: float = 60.0) -> parity.Outcome:
        """Run one mode and require it to finish as built; a run that did not finish is handed to ``tearDown``."""
        outcome = self.run_mode(mode, counts, limit=limit)
        if outcome.status in ('timeout', 'missing'):
            self.did_not_finish = outcome
            raise HostDidNotFinish(f'{outcome.status}: {outcome.detail}')
        self.assertEqual((outcome.status, outcome.detail), ('done', ''))
        return outcome

    def test_host_probes_ulp_sum_and_accumulate_equal_python(self) -> None:
        probes = export.k5a1_probes()
        export.write_probes(self.folder, probes)
        outcome = self.built('legal', limit=PROBE_LIMIT)
        self.assertEqual((self.folder / 'answered.txt').read_text(encoding='ascii').strip(), str(PROBES))
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', PROBE_FIELDS,
                                subnormal_allowed=True)
        names = {number: probe.check for number, probe in enumerate(probes, 1)}
        self.assertTrue(report.exact, report.summary() + ''.join(
            f'\n  {names[d.year]} (probe {d.year}, output {d.policy}): {d.expected} != {d.actual}' for d in report.first))
        self.assertEqual((report.compared, report.differing, report.subnormal), (COMPARED, 0, SUBNORMAL))
        print(f'\nlegal probes: {PROBES} probes in {outcome.seconds:.1f} s of LibreOffice, {report.compared} values equal by hex '
              f'({report.subnormal} subnormal, named: {", ".join(report.first_subnormal)}); by check: '
              + ', '.join(f'{name} {count}' for name, count in sorted(Counter(names.values()).items())))

    def test_each_red_mode_fails_only_because_it_is_not_built(self) -> None:
        for mode in ('funding', 'table', 'base', 'audit', 'paths'):
            with self.subTest(mode=mode):
                outcome = self.run_mode(mode)
                if outcome.status in ('timeout', 'missing'):
                    self.settled(outcome)
                self.assertEqual((outcome.status, outcome.detail), (
                    'failed', f'Error 20708: Parity mode {mode} is not built yet (unit {MODE_UNITS[mode]}). (probe 0)'))
        export.write_probes(self.folder, export.w3_probes())
        outcome = self.run_mode('legal')
        if outcome.status in ('timeout', 'missing'):
            self.settled(outcome)
        self.assertEqual((outcome.status, outcome.detail), (
            'failed', 'Error 20708: Legal probe op 30 is not built yet (unit K-5a2). (probe 1)'))
        self.assertEqual({mode for mode, _ in RED.values()} - set(MODE_UNITS), set())

    def test_each_seeded_mutant_ends_as_the_table_says(self) -> None:
        probes = export.k5a1_probes()
        names = {number: probe.check for number, probe in enumerate(probes, 1)}
        export.write_probes(self.folder, probes)
        self.addCleanup(parity.install_profile, self.profile, parity.loader_sources())
        for name, (module, old, new, expected) in MUTANTS.items():
            with self.subTest(mutant=name):
                sources = parity.loader_sources()
                self.assertEqual(sources[module].count(old), 1, old)
                parity.install_profile(self.profile, {**sources, module: sources[module].replace(old, new)})
                outcome = self.built('legal', limit=PROBE_LIMIT)
                report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', PROBE_FIELDS,
                                        subnormal_allowed=True)
                rows, _ = read_ledger(self.folder / 'expected.txt', PROBE_FIELDS)
                got, _ = read_ledger(self.folder / 'actual.txt', PROBE_FIELDS)
                caught = {names[key[2]] for key in set(rows) | set(got) if key not in got or key not in rows
                          or bits(rows[key]) != bits(got[key])}
                self.assertEqual(caught, set(expected), report.summary())
                self.assertEqual(bool(expected), name not in EQUIVALENT)
                print(f'\nmutant {name!r}: ' + (f'caught by {", ".join(sorted(caught))} ({report.differing} differ, '
                                                 f'{report.missing} missing, {report.extra} extra)' if caught else
                                                 f'equivalent: {EQUIVALENT[name]}') + f' in {outcome.seconds:.1f} s')

    @expectedFailure
    def test_red_until_k5d_the_vba_walk_equals_python_on_the_seeded_cases(self) -> None:
        self.built('funding', {'seeds': SEEDED['seeds'], 'first': 0}, limit=3600.0)
        receipt = counts_in(self.folder / 'receipt.txt')
        self.assertEqual({name: receipt[name] for name in SEEDED}, SEEDED)
        self.assertEqual(receipt, counts_in(self.folder / 'receipt_expected.txt'))
        self.assertEqual((receipt['skips'], receipt['not_ported'], receipt['signed_zero']), (0, 0, 0))
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', mode_fields('funding'))
        self.assertTrue(report.exact, report.summary())

    @expectedFailure
    def test_red_until_k5d_every_walk_regression_case_equals_python_by_hex(self) -> None:
        kept = json.loads(SEEDS.read_text(encoding='utf-8'))
        names = [*(seed['name'] for seed in kept['seeds']), *(f'v4-{seed}' for seed in REGRESSION_SEEDS),
                 *kept['controls']]
        self.built('funding', {'regression': len(names)})
        self.assertEqual((self.folder / 'cases.txt').read_text(encoding='ascii').split(), names)
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', mode_fields('funding'))
        self.assertTrue(report.exact, report.summary())

    @expectedFailure
    def test_red_until_k5c_the_vba_walk_on_the_synthetic_margins(self) -> None:
        self.built('table', {'margins': SYNTHETIC})
        receipt = counts_in(self.folder / 'receipt.txt')
        self.assertEqual((receipt['margins'], receipt['lookup_misses'], receipt['walk_signed_zero']), (SYNTHETIC, 0, 1))
        self.assertEqual(receipt, counts_in(self.folder / 'receipt_expected.txt'))
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', mode_fields('table'))
        self.assertTrue(report.exact, report.summary())

    @expectedFailure
    def test_red_until_k5d_the_vba_walk_on_every_recorded_year(self) -> None:
        self.built('funding', {'recorded': 2169, 'constructed': 303}, limit=3600.0)
        receipt = counts_in(self.folder / 'receipt.txt')
        self.assertEqual(receipt, counts_in(self.folder / 'receipt_expected.txt'))
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', mode_fields('funding'),
                                subnormal_allowed=True)
        self.assertTrue(report.exact, report.summary())
        self.assertTrue(all(name.startswith('constructed-signed-zero') for name in report.first_subnormal),
                        report.first_subnormal)

    @expectedFailure
    def test_red_until_k5a2_the_legal_probes_equal_python(self) -> None:
        probes = export.w3_probes()
        export.write_probes(self.folder, probes)
        self.built('legal')
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', PROBE_FIELDS)
        self.assertTrue(report.exact, report.summary())
        self.assertEqual({probe.op for probe in probes} - export.BUILT_OPS, {'centof', 'edgepair', 'refuselarge'})

    @expectedFailure
    def test_red_until_k5f_the_chained_leg_equals_python_on_every_population(self) -> None:
        self.built('base', {'households': 71 + 21 + 13 + 3 + 22}, limit=3600.0)
        report = parity.compare(self.folder / 'expected_base.txt', self.folder / 'actual_base.txt', FIELDS,
                                subnormal_allowed=True)
        self.assertTrue(report.exact, report.summary())
        self.assertTrue(all('constructed-signed-zero' in name for name in report.first_subnormal))

    @expectedFailure
    def test_red_until_k5f_a_planted_identity_fault_ends_the_run_failed(self) -> None:
        outcome = self.run_mode('base', {'plant_identity': 6})
        if outcome.status in ('timeout', 'missing'):
            self.did_not_finish = outcome
            raise HostDidNotFinish(f'{outcome.status}: {outcome.detail}')
        self.assertEqual(outcome.status, 'failed')
        self.assertRegex(outcome.detail, r'^Error 2\d{4}: identity S6 fails in year \d{4} by ')
        self.assertFalse((self.folder / 'actual_base.txt').exists())
        self.assertEqual(parity.holders(self.profile), [])

    @expectedFailure
    def test_red_until_k5d_the_hand_priced_controls_equal_python(self) -> None:
        self.built('funding', {'controls': 1})
        controls = json.loads(CONTROLS.read_text(encoding='utf-8'))
        self.assertEqual(counts_in(self.folder / 'receipt.txt')['controls'], len(controls['controls']))
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', mode_fields('funding'))
        self.assertTrue(report.exact, report.summary())


class PythonSideRed(TestCase):
    """The one end-state test with no host run: Python's own identities (design 5, test 8; owner K-5d)."""

    @expectedFailure
    def test_red_until_k5d_python_identities_hold_on_every_population(self) -> None:
        identities = importlib.import_module('engine_identities')
        report = identities.check_all()
        self.assertEqual(report.failures, 0, report.summary())


class RedTests(TestCase):
    """The red tests against a stand-in for the host: what counts as their expected failure."""

    def result_of(self, test: str, answer: Callable[[Path, str], parity.Outcome], *, required: bool) -> TestResult:
        """Run one red test with ``run_mode`` replaced, and return what the runner recorded."""
        scratch = TemporaryDirectory(prefix='engine-funding-red-')
        self.addCleanup(scratch.cleanup)
        folder = Path(scratch.name).resolve() / 'fixture'

        class StandIn(FundingInLibreOffice):
            """The red tests with no LibreOffice behind them."""

            created = parity.Outcome('done', 0.0)

            def run_mode(self, mode: str, counts: dict[str, int] | None = None, *,
                         limit: float = 60.0) -> parity.Outcome:
                """Answer as the stand-in host does."""
                self.folder.mkdir(parents=True, exist_ok=True)
                return answer(self.folder, mode)

        StandIn.folder = folder
        StandIn.profile = folder.parent / 'profile'
        result = TestResult()
        with patch.dict(os.environ, {parity.REQUIRE_CALC: '1' if required else '0'}), patch.object(
                sys.modules[__name__], 'SKIPPED', []), patch.object(sys.modules[__name__], 'TIMES', {}):
            StandIn(test).run(result)
        self.assertEqual(result.testsRun, 1)
        return result

    @staticmethod
    def tally(result: TestResult) -> tuple[int, int, int, int, int]:
        """Failures, errors, skips, expected failures and unexpected successes."""
        return (len(result.failures), len(result.errors), len(result.skipped), len(result.expectedFailures),
                len(result.unexpectedSuccesses))

    def test_every_end_state_test_of_the_design_is_here_and_red(self) -> None:
        held = sorted(name for name in dir(FundingInLibreOffice) if name.startswith('test_red_until'))
        self.assertEqual(held, sorted(RED))
        self.assertEqual(len(RED) + 1, 9)  # the eight host tests and Python's identities (PythonSideRed)

    def test_a_run_that_does_not_finish_is_never_the_expected_failure(self) -> None:
        for status in ('timeout', 'missing'):
            def unfinished(folder: Path, mode: str, status: str = status) -> parity.Outcome:
                return parity.Outcome(status, 60.0, 'no done-file')

            for test in RED:
                with self.subTest(status=status, test=test):
                    self.assertEqual(self.tally(self.result_of(test, unfinished, required=True)), (1, 0, 0, 0, 0))
                    self.assertEqual(self.tally(self.result_of(test, unfinished, required=False)), (0, 0, 1, 0, 0))

    def test_the_harness_today_and_one_that_only_answers_done_are_both_red(self) -> None:
        def today(folder: Path, mode: str) -> parity.Outcome:
            return parity.Outcome('failed', 1.0, f'Error 20708: Parity mode {mode} is not built yet.')

        def hollow(folder: Path, mode: str) -> parity.Outcome:
            return parity.Outcome('done', 1.0)

        for test in RED:
            for answer in (today, hollow):
                with self.subTest(test=test, answer=answer.__name__):
                    self.assertEqual(self.tally(self.result_of(test, answer, required=True)), (0, 0, 0, 1, 0))


if __name__ == '__main__':
    main()
