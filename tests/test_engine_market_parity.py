"""The VBA market generator and paths against Python (unit K-7a), and the red end state of the market run (K-7c).

Design ``r3/design-k7.md`` (refreshed 2026-12-19 with its council record). Unit K-7a builds the generator
(``EngineRandom``), ``EngineMath_FSum``, the return model and the path specifications (``EnginePaths``) and the modes
``hostmath``, ``exact``, ``draws`` and ``words`` of ``ParityMarket``, each compared with Python by hex in headless
LibreOffice:

- ``hostmath`` (M19, first): the host's ``Log``, ``Sqr``, ``Exp``, ``Cos`` and ``Sin`` on every operand class of a
  1,000-pair batch, and the shared ``log1p`` form. Any class that differs stops K-7.
- ``exact`` (M17, M18): ``EngineMath_FSum`` on adversarial lists and every built constant.
- ``draws`` (M7, M8, M9): the words, normals, returns, inflation, last ages, medical floors and flexible flags of the
  market paths of the case matrix, constructed settings and every path and settings refusal of K-7a's part.
- ``words`` (M7): the 32-bit words of whole trials against ``tests/golden/market_draws_v170.json``.

The random returns rest on the CP2 stage LS that gives Python the shared ``log1p`` and ``sqrt`` forms (lead ruling
2026-12-17), merged into ``integration/1.8.0`` at 5dbf8d31: ``test_random_returns_equal_python`` compares them with
Python as it is, and ``test_random_returns_equal_python_under_the_ruled_forms`` with the forms the export itself
applies (they now patch nothing, so the two must agree). The end-state test of the market run (``test_market_batch_equals_python_end_state``) holds its assertion and is
red by name until unit K-7c builds mode ``full``. Each red test fails only for its own reason (``tearDown``).

States and invariants of K-7a (design M7, M8, M9, M17, M18, M19), each held by a test here:

- A path's specification depends only on its setting: equal settings give equal words, normals, returns and
  inflation by hex in both engines; a flexible code 1000 + i draws stream i; the stresses draw none.
- Every code but 2203 to 2205 ends at the plan's last age; those at max(last age, 100 or 105). A path has one
  inflation rate and four account returns a year.
- ``math.fsum`` is ``EngineMath_FSum`` everywhere Python calls it (``test_engine_sum_sites`` holds the map); every
  constant equals Python's literal by hex; host math is called only where Python calls it (M19, measured first).
- A setting Python refuses, VBA refuses with the same message, writing no path; one it accepts, VBA accepts whole.

The planted defects run with ``ENGINE_MARKET_MUTANTS=1`` (by hand before a merge, as K-4's and K-5's do); skipped by
name otherwise. A host run that does not finish fails with ``ENGINE_PARITY_REQUIRE_CALC=1`` (a named skip otherwise).
The module prints each Calc test's time and its skip count.

    PYTHONPATH=tools:tests python -m unittest test_engine_market_parity
"""

from __future__ import annotations

import json
import os
import re
import time
from collections import Counter
from collections.abc import Callable
from functools import wraps
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any
from unittest import TestCase, expectedFailure

import engine_fixture
import engine_market_export as export
import engine_parity as parity
from engine_fixture import Key, bits, read_ledger
from parity_fields import RECORD_FIELDS, DRAWS_FIELDS, EXACT_FIELDS, HOST_FIELDS, WORDS_FIELDS, fields_digest
from risk_engine import market

ROOT = Path(__file__).resolve().parents[1]
HARNESS = ROOT / 'tools' / 'vba' / 'harness' / 'ParityMarket.bas'
PATHS = ROOT / 'tools' / 'vba' / 'engine' / 'EnginePaths.bas'
ENTRY = 'Standard.ParityMarket.ParityMarket_Run'
MUTANTS_WANTED = os.environ.get('ENGINE_MARKET_MUTANTS') == '1'
TIMES: dict[str, float] = {}
SKIPPED: list[str] = []
HOUSEHOLDS: dict[str, object] = {}


def matrix() -> dict[str, object]:
    """The twelve state cases and the Texas Example, loaded once: the households of the market's case matrix."""
    if not HOUSEHOLDS:
        found = engine_fixture.fixture_households()
        HOUSEHOLDS.update({name: found[name] for name in list(found)[:13]})
    return HOUSEHOLDS


def held_constants(pattern: str, path: Path = HARNESS) -> dict[str, str]:
    """The private constants of a module (ParityMarket.bas unless named) whose names match ``pattern``, by name."""
    text = path.read_text(encoding='ascii')
    return dict(re.findall(rf'^Private Const ({pattern}) As \w+ = (\S+)$', text, re.MULTILINE))


def tearDownModule() -> None:
    """Print each Calc test's wall-clock time and the skips, so a figure in a description comes from a run."""
    for name, seconds in sorted(TIMES.items()):
        print(f'\n{name}: {seconds:.1f} s', end='')
    print(f'\ntest_engine_market_parity: {len(SKIPPED)} skipped' + ''.join(f'\n  {reason}' for reason in SKIPPED))


class MarketInLibreOffice(TestCase):
    """The market harness beside the kernel modules in headless LibreOffice (a base: it holds no test)."""

    created: parity.Outcome
    profile: Path
    folder: Path
    started: float = 0.0

    @classmethod
    def setUpClass(cls) -> None:
        scratch = TemporaryDirectory(prefix='engine-market-')
        cls.addClassCleanup(scratch.cleanup)
        cls.profile = Path(scratch.name).resolve() / 'profile'
        cls.folder = Path(scratch.name).resolve() / 'fixture'
        started = time.monotonic()
        cls.created = parity.create_profile(cls.profile)
        if cls.created.status == 'done':
            parity.install_profile(cls.profile, parity.loader_sources())
        TIMES['profile (created and installed)'] = time.monotonic() - started

    def setUp(self) -> None:
        self.started = time.monotonic()
        self.settled(self.created)

    def tearDown(self) -> None:
        TIMES[self.id().rpartition('.')[2]] = time.monotonic() - self.started

    def settled(self, outcome: parity.Outcome) -> None:
        """Apply the fail-not-skip rule to an outcome that should have been ``done``."""
        verdict, reason = parity.settle(outcome, required=parity.calc_required())
        if verdict == 'fail':
            self.fail(reason)
        if verdict == 'skip':
            SKIPPED.append(f'{self.id()}: {reason}')
            self.skipTest(reason)

    def ran(self, *, limit: float) -> parity.Outcome:
        """Run ParityMarket on the fixture folder, whose manifest the caller wrote; settle a run that did not end."""
        outcome = parity.run_macro(self.profile, ENTRY, {parity.FOLDER_VARIABLE: str(self.folder)},
                                   done=self.folder / 'done.txt', limit=limit, started=self.folder / 'started.txt')
        self.settled(outcome)
        self.assertEqual((outcome.status, outcome.detail), ('done', ''))
        return outcome



class HostMathInLibreOffice(MarketInLibreOffice):
    """M19, first: the host's math on every operand class of a 1,000-pair batch, against Python's."""

    def test_every_host_math_class_equals_python(self) -> None:
        probes = export.host_probes(matrix())
        export.write_host_probes(self.folder, probes)
        outcome = self.ran(limit=HOST_LIMIT)
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', HOST_FIELDS)
        classes = Counter(probe.check for probe in probes)
        differing = Counter(probes[d.year - 1].check for d in report.first)
        self.assertTrue(report.exact, report.summary() + ''.join(
            f'\n  {probes[d.year - 1].check} (probe {d.year}): {d.expected} != {d.actual}' for d in report.first))
        self.assertEqual((len(probes), report.compared, report.differing), (HOST_PROBES, HOST_PROBES, 0))
        self.assertEqual(dict(classes), HOST_CLASSES)
        print(f'\nhostmath: {len(probes):,} probes in {outcome.seconds:.1f} s of LibreOffice, {report.compared:,} '
              f'equal by hex, {report.differing} differ ({dict(differing)}); by class: '
              + ', '.join(f'{name} {count:,}' for name, count in sorted(classes.items())))


# The M19 measurement: the probe count and the count of each operand class (a 1,000-pair Texas Example batch with
# inflation varied, the parameter operands of the other twelve cases, and 10,000 sampled operands near 1).
HOST_PROBES = 1040318
HOST_CLASSES: dict[str, int] = {
    'cos: Box-Muller angle': 180_000, 'exp: asset shocks (_apply)': 300_000, 'log: Box-Muller uniforms': 180_000,
    'log: near 1 (shared log1p, a batch)': 57, 'log: near 1 (shared log1p, sampled)': 10_000,
    'log1p form: a batch': 65, 'log1p form: sampled': 10_000, 'sin: Box-Muller angle': 180_000,
    'sqr: Box-Muller radius': 180_000, 'sqr: Cholesky diagonal': 65, 'sqr: inflation 1 - p*p': 1,
    'sqr: log parameters (0.25 + v)': 65, 'sqr: log parameters (log variance)': 65}
HOST_LIMIT = 900.0


class HostDidNotFinish(Exception):
    """A red test's host run timed out or had no ``soffice``. ``tearDown`` fails or skips the test."""


class NotBuiltYet(Exception):
    """The harness refused a mode by name: "is not built yet (unit K-7x)", the unit that builds it."""


def red(test: Callable[[Any], None]) -> Callable[[Any], None]:
    """Hold a test red for its named reason: an assertion not met yet (the CP2 stage) or a mode a later unit builds
    (``NotBuiltYet``). Any other error is kept for ``tearDown``, which fails it."""
    @wraps(test)
    def marked(self: Any) -> None:
        try:
            test(self)
        except Exception as error:
            if not isinstance(error, (AssertionError, NotBuiltYet, HostDidNotFinish)):
                self.not_red = f'{type(error).__name__}: {error}'
            raise
    return expectedFailure(marked)


class MarketRuns(MarketInLibreOffice):
    """The exact, words and draws modes, the red tests and the planted defects, in headless LibreOffice."""

    not_red: str | None = None
    draws_run: dict[str, Any] = {}

    def tearDown(self) -> None:
        super().tearDown()
        if self.not_red is not None:
            self.fail(f'A red test failed for a reason other than its own: {self.not_red}')

    def test_fsum_and_every_constant_equal_python(self) -> None:
        probes = export.exact_probes()
        export.write_exact_probes(self.folder, probes)
        outcome = self.ran(limit=EXACT_LIMIT)
        report = parity.compare(self.folder / 'expected.txt', self.folder / 'actual.txt', EXACT_FIELDS,
                                subnormal_allowed=True)
        checks = Counter(probe.check for probe in probes)
        self.assertTrue(report.exact, report.summary() + ''.join(
            f'\n  {probes[d.year - 1].check} (probe {d.year}): {d.expected} != {d.actual}' for d in report.first))
        self.assertEqual((len(probes), dict(checks)), (EXACT_PROBES, EXACT_CHECKS))
        self.assertEqual(report.compared, EXACT_VALUES)
        print(f'\nexact: {len(probes):,} probes ({report.compared:,} values) equal by hex in {outcome.seconds:.1f} s '
              'of LibreOffice; by check: ' + ', '.join(f'{name} {count:,}' for name, count in sorted(checks.items())))

    def test_words_equal_the_record(self) -> None:
        recorded, _, years = export.golden_words()
        trials = [(seed, trial, years) for seed, trial in sorted(recorded)]
        export.write_word_trials(self.folder, trials)
        outcome = self.ran(limit=WORDS_LIMIT)
        found = export.read_words(self.folder / 'words.txt')
        self.assertEqual(set(found), set(recorded))
        differing = sorted(key for key in recorded if found[key] != recorded[key])
        self.assertEqual(differing, [])
        self.assertEqual((len(trials), sum(len(text) // 8 for text in found.values())), WORD_COUNTS)
        print(f'\nwords: {len(trials)} trials, {WORD_COUNTS[1]:,} words equal to the record in '
              f'{outcome.seconds:.1f} s of LibreOffice')

    def draws(self) -> dict[str, Any]:
        """Run mode draws once on the matrix, the constructed settings and the 1,000-pair subset; keep the settings,
        Python's ledgers (as they are, and under the ruled forms), both sides' refusals and the run's time."""
        if not self.draws_run:
            households = matrix()
            settings = (export.matrix_settings(households) + export.constructed_draws(households[export.HOST_HOUSEHOLD])
                        + [export.subset_setting(households[export.HOST_HOUSEHOLD])])
            _, refusals = export.write_draws(self.folder, settings)
            expected, _ = read_ledger(self.folder / 'expected.txt', DRAWS_FIELDS)
            export.write_draws(self.folder / 'ruled', settings, ruled=True)
            ruled, _ = read_ledger(self.folder / 'ruled' / 'expected.txt', DRAWS_FIELDS)
            outcome = parity.run_macro(self.profile, ENTRY, {parity.FOLDER_VARIABLE: str(self.folder)},
                                       done=self.folder / 'done.txt', limit=DRAWS_LIMIT,
                                       started=self.folder / 'started.txt')
            self.settled(outcome)
            self.assertEqual((outcome.status, outcome.detail), ('done', ''))
            actual, repeated = read_ledger(self.folder / 'actual.txt', DRAWS_FIELDS)
            self.assertEqual(repeated, [])
            type(self).draws_run.update(
                settings=settings, expected=expected, ruled=ruled, actual=actual, refusals=refusals,
                refused=export.read_refusals(self.folder / 'refused.txt'), seconds=outcome.seconds,
                random=export.random_return_keys(expected, settings))
            TIMES['draws (one run, shared)'] = outcome.seconds
        return self.draws_run

    def test_paths_equal_python_but_the_random_returns(self) -> None:
        run = self.draws()
        keep = [key for key in run['expected'] if key not in run['random']]
        report = parity.compare_values({key: run['expected'][key] for key in keep},
                                       {key: value for key, value in run['actual'].items()
                                        if key not in run['random']}, DRAWS_FIELDS)
        names = [setting.name for setting in run['settings']]
        self.assertTrue(report.exact, report.summary() + ''.join(
            f'\n  {names[d.trial - 1]}, code {d.policy}, slot {d.year}, {d.field}: {d.expected} != {d.actual}'
            for d in report.first) + f'\n  missing {report.first_missing}\n  extra {report.first_extra}')
        self.assertEqual((len(run['settings']), report.compared, len(run['random'])), DRAW_COUNTS)
        print(f'\ndraws: {len(run["settings"])} settings in {run["seconds"]:.1f} s of LibreOffice; '
              f'{report.compared:,} values equal by hex (by field: '
              + ', '.join(f'{name.partition("!")[2]} {count:,}' for name, count in report.compared_by_field.items())
              + f'); {len(run["random"]):,} random returns compared on their own')

    def test_every_refusal_equals_python(self) -> None:
        run = self.draws()
        names = [setting.name for setting in run['settings']]
        expected = {names[number - 1]: f'{export.ENGINE_ERROR} {message}' for number, message in run['refusals'].items()}
        found = {names[number - 1]: message for number, message in run['refused'].items()}
        self.assertEqual(found, expected)
        self.assertEqual(len(expected), REFUSALS)
        self.assertEqual(sorted(name for name in names if name.startswith('refused: ')), sorted(expected))
        print(f'\nrefusals: {len(expected)} settings refused by both engines with the same message')

    def test_random_returns_equal_python_under_the_ruled_forms(self) -> None:
        run = self.draws()
        self.assertEqual(export.sqrt_form_differs(run['settings']), [])
        report = parity.compare_values({key: run['ruled'][key] for key in run['random']},
                                       {key: run['actual'][key] for key in run['random'] if key in run['actual']},
                                       DRAWS_FIELDS)
        self.assertTrue(report.exact, report.summary())
        self.assertEqual(report.compared, DRAW_COUNTS[2])

    def test_random_returns_equal_python(self) -> None:
        """The random returns against Python as it is, now that the CP2 stage LS has given it the shared forms. It
        names the settings whose random returns differ, if any."""
        run = self.draws()
        report = parity.compare_values({key: run['expected'][key] for key in run['random']},
                                       {key: run['actual'][key] for key in run['random'] if key in run['actual']},
                                       DRAWS_FIELDS)
        settings = sorted({run['settings'][d.trial - 1].name for d in report.first})
        print(f'\nrandom returns against Python as it is: {report.differing:,} of {report.compared:,} differ; '
              f'first settings: {settings}')
        self.assertEqual(report.compared, DRAW_COUNTS[2])
        self.assertTrue(report.exact, report.summary())

    @red
    def test_market_batch_equals_python_end_state(self) -> None:
        """The end state of the market run (M1 to M19): red by name until unit K-7c builds mode full. Mode full runs
        the Texas Example's 5-pair batch and writes ``captures.json``, which must equal Python's
        ``native_bootstrap.build_captures`` of the same batch, value for value (floats compared by hex)."""
        engine_fixture.write_manifest(engine_fixture.fixture_folder(self.folder), engine_fixture.Manifest(
            'full', 'not-built', {'pairs': 5}))
        outcome = parity.run_macro(self.profile, ENTRY, {parity.FOLDER_VARIABLE: str(self.folder)},
                                   done=self.folder / 'done.txt', limit=RED_LIMIT, started=self.folder / 'started.txt')
        if outcome.status in ('timeout', 'missing'):
            raise HostDidNotFinish(outcome.detail)
        error = self.folder / 'error.txt'
        if error.exists() and 'is not built yet (unit K-7c)' in error.read_text(encoding='ascii'):
            raise NotBuiltYet(error.read_text(encoding='ascii'))
        self.assertEqual(outcome.status, 'done')
        found = json.loads((self.folder / 'captures.json').read_text(encoding='ascii'))
        self.assertEqual(found, end_state_captures())

    def test_each_planted_defect_ends_as_the_table_says(self) -> None:
        """The planted defects of K-7a (design section 9), each on the sentinel settings and the exact sentinel:
        each must be caught by exactly the settings (or ``exact``) the table names. Run by hand before a merge with
        ``ENGINE_MARKET_MUTANTS=1``; skipped by name otherwise."""
        if not MUTANTS_WANTED:
            reason = 'planted defects run with ENGINE_MARKET_MUTANTS=1 (by hand before a merge, not in CI)'
            SKIPPED.append(f'{self.id()}: {reason}')
            self.skipTest(reason)
        households = matrix()
        texas = households[export.HOST_HOUSEHOLD]
        settings = sentinel_settings(texas)
        names = {number: setting.name for number, setting in enumerate(settings, 1)}
        draws_folder, exact_folder = self.folder / 'draws', self.folder / 'exact'
        _, refusals = export.write_draws(draws_folder, settings)
        exact = export.exact_probes()[:EXACT_SENTINEL]
        export.write_exact_probes(exact_folder, exact)
        self.addCleanup(parity.install_profile, self.profile, parity.loader_sources())
        for name, (module, old, new, expected) in MUTANTS.items():
            with self.subTest(mutant=name):
                sources = parity.loader_sources()
                self.assertEqual(sources[module].count(old), 1, old)
                parity.install_profile(self.profile, {**sources, module: sources[module].replace(old, new)})
                caught: set[str] = set()
                for folder, fields in ((draws_folder, DRAWS_FIELDS), (exact_folder, EXACT_FIELDS)):
                    outcome = parity.run_macro(self.profile, ENTRY, {parity.FOLDER_VARIABLE: str(folder)},
                                               done=folder / 'done.txt', limit=MUTANT_LIMIT,
                                               started=folder / 'started.txt')
                    self.settled(outcome)
                    if outcome.status != 'done':
                        caught.add(f'{folder.name} failed')
                        continue
                    caught |= moved(folder, fields, names if folder is draws_folder else None)
                    if folder is draws_folder:
                        found = export.read_refusals(folder / 'refused.txt')
                        caught |= {names[number] for number in set(found) | set(refusals)
                                   if found.get(number) != (f'{export.ENGINE_ERROR} {refusals[number]}'
                                                            if number in refusals else None)}
                self.assertEqual(caught, set(expected))
                self.assertEqual(bool(expected), name not in EQUIVALENT)
                print(f'\nmutant {name!r}: ' + (f'caught by {", ".join(sorted(caught))}' if caught
                                                 else f'equivalent: {EQUIVALENT[name]}'))


def moved(folder: Path, fields: tuple[str, ...], names: dict[int, str] | None) -> set[str]:
    """What a run moved against ``expected.txt``: the settings by name (draws) or ``exact``."""
    rows, _ = read_ledger(folder / 'expected.txt', fields)
    got, _ = read_ledger(folder / 'actual.txt', fields)
    keys = {key for key in set(rows) | set(got)
            if key not in got or key not in rows or bits(rows[key]) != bits(got[key])}
    if names is None:
        return {'exact'} if keys else set()
    return {names[key[0]] for key in keys}


def sentinel_settings(texas: Any) -> list[export.DrawSetting]:
    """The planted defects' settings: the Texas Example at one pair, inflation varied, and the edges a defect of the
    stresses or the inflation draw needs."""
    wanted = (RETIRED, LONG, FLOOR, WIDE, ASYMMETRY, ZERO_BOUNDS, WEIGHTS, NEAR, YEARS, NO_EQUITY)
    one = export.DrawSetting('texas-example 1 pair', export.run_inputs(texas, pairs=1, seed=export.HOST_SEED,
                                                                         vary=True), 1, export.run_codes(1))
    return [one, *(setting for setting in export.constructed_draws(texas) if setting.name in wanted)]


def end_state_captures() -> dict[str, Any]:
    """Python's captures of the Texas Example's 5-pair batch, floats as hex: what mode full must write."""
    import native_bootstrap
    from risk_engine.native_annual import NativeAnnualModel

    texas = matrix()[export.HOST_HOUSEHOLD]
    risk = texas.risk
    settings = native_bootstrap.RunSettings(5, risk.seed, risk.volatility, risk.vary_inflation, risk.inflation_sd,
                                            risk.persistence, risk.inflation_lower, risk.inflation_upper)
    calendar = NativeAnnualModel(texas)
    captures = native_bootstrap.build_captures(calendar, settings, calendar.ages[-1], 'context', 0, progress=None)
    return json.loads(json.dumps(captures, default=str), parse_float=lambda text: float(text).hex())


class PythonSide(TestCase):
    """What the market modes rest on, without Calc."""

    def test_the_workbook_rank_position_agrees_with_python_ranks(self) -> None:
        # Design item 12 (M14): the workbook's status formula places a rank at 1 + INT(p * (n - 1) + 0.5) with p
        # the double .1, .5 or .9 (native_results._rank_position), and Python's _representative_trials takes the
        # index (p * (n - 1) + 50) // 100 in integers. They agree for every n in 1..1,000 at the three ranks.
        import inspect
        from math import floor

        import native_results
        from risk_engine import report

        self.assertIn('1+INT({percentile}*(Risk_Settings!B29-1)+0.5)', inspect.getsource(native_results._rank_position))
        self.assertIn('(p * last + 50) // 100', inspect.getsource(report._representative_trials))
        differing = [(n, p) for n in range(1, 1001) for p, rate in ((10, .1), (50, .5), (90, .9))
                     if 1 + floor(rate * (n - 1) + .5) != (p * (n - 1) + 50) // 100 + 1]
        self.assertEqual((3000 - len(differing), differing), (3000, []))

    def test_the_harness_holds_the_field_digests_and_codes(self) -> None:
        held = held_constants(r'\w+_FIELDS_DIGEST')
        self.assertEqual({name: value.strip('"') for name, value in held.items()}, {
            'HOST_FIELDS_DIGEST': fields_digest(HOST_FIELDS), 'EXACT_FIELDS_DIGEST': fields_digest(EXACT_FIELDS),
            'DRAWS_FIELDS_DIGEST': fields_digest(DRAWS_FIELDS), 'WORDS_FIELDS_DIGEST': fields_digest(WORDS_FIELDS),
            'RECORD_FIELDS_DIGEST': fields_digest(RECORD_FIELDS)})
        self.assertEqual({name: int(value) for name, value in held_constants(r'HOST_\w+').items()
                          if not name.endswith('DIGEST')},
                         {f'HOST_{op.upper()}': code for op, code in export.HOST_OPS.items()})
        self.assertEqual({name: int(value) for name, value in held_constants(r'EXACT_(?:FSUM|CONSTANTS)').items()},
                         {f'EXACT_{op.upper()}': code for op, code in export.EXACT_OPS.items()})
        self.assertEqual({name: int(value) for name, value in held_constants(r'DRAW_\w+').items()},
                         {f'DRAW_{name.upper()}': number for name, number in export.DRAW_FIELD.items()})

    def test_the_paths_hold_python_s_places_codes_and_counts(self) -> None:
        public = dict(re.findall(r'^Public Const (\w+) As Long = (\d+)$', PATHS.read_text(encoding='ascii'),
                                 re.MULTILINE))
        places = {name: int(value) for name, value in public.items() if name.startswith('PS_')}
        self.assertEqual(places, SETTING_PLACES)
        self.assertEqual({name: int(public[name]) for name in CODE_CONSTANTS}, {
            'PATH_FLEXIBLE': market.FLEXIBLE_PAIR, 'PATH_RETURN_STRESS': market.RETURN_STRESS,
            'PATH_FLEXIBLE_STRESS': market.FLEXIBLE_RETURN_STRESS, 'PATH_FIXED_STRESS': market.FIXED_STRESSES[0].code,
            'PATH_RETURN_STRESSES': market.RETURN_STRESSES, 'PATH_FIXED_STRESSES': len(market.FIXED_STRESSES),
            'PATH_PAIRS_LIMIT': market.MAX_PAIRS, 'PATH_CONSTANTS': len(export.PATH_CONSTANTS)})
        self.assertEqual([stress.code for stress in market.FIXED_STRESSES], list(range(2201, 2208)))
        texas = matrix()[export.HOST_HOUSEHOLD]
        vector = export.setting_vector(texas, 5)
        self.assertEqual(vector[SETTING_PLACES['PS_PAIRS'] - 1], 5.0)
        self.assertEqual(vector[SETTING_PLACES['PS_LAST'] - 1], float(texas.values[market.END_AGE_ROW]))
        self.assertEqual(len(vector), 15 + 13 + 1 + 5 * (2 + 5 + 8) + 8)
        self.assertEqual(len(export.run_codes(5)), 2 * 5 + 33)

    def test_the_review_edges_hold_what_their_names_say(self) -> None:
        # Each K-7a council edge is the one setting that tells its branch apart: check in Python that it holds the
        # property its name states, so a mutant it catches is caught for that reason.
        from math import fsum, nextafter

        settings = {setting.name: setting for setting in export.constructed_draws(matrix()[export.HOST_HOUSEHOLD])}
        correlation = settings[ASYMMETRY].inputs.allocation.correlation
        self.assertEqual((correlation[0][3], correlation[3][0]), (1e-12, 0.0))
        past = settings['refused: an asymmetry one unit past 1e-12'].inputs.allocation.correlation
        self.assertEqual(past[0][3], nextafter(1e-12, 1))
        risk = settings[ZERO_BOUNDS].inputs.risk
        self.assertEqual([str(risk.inflation_lower), str(risk.inflation_upper)], ['-0.0', '0.0'])
        self.assertEqual(fsum(settings[WEIGHTS].inputs.allocation.working[0]), 0.9995)
        matrix_ = export.NEAR_SINGULAR
        residuals = []
        lower = [[0.0] * (i + 1) for i in range(len(matrix_))]
        for i, row in enumerate(lower):
            for j in range(i + 1):
                residual = matrix_[i][j] - fsum(row[k] * lower[j][k] for k in range(j))
                if i == j:
                    residuals.append(residual)
                    row[j] = max(0.0, residual) ** .5
                elif lower[j][j] != 0:
                    row[j] = residual / lower[j][j]
        self.assertTrue(any(-1e-12 <= value < 0 for value in residuals), residuals)
        inputs = settings[YEARS].inputs
        self.assertEqual((inputs.values[market.OPENING_AGE_ROW], inputs.values[market.END_AGE_ROW]), (0, 125))
        rate = settings[NO_EQUITY].base.returns_retired[3]
        self.assertNotEqual((1 + rate) - 1, rate)
        self.assertEqual(settings[NO_EQUITY].inputs.allocation.retirement[3][:2], (0.0, 0.0))
        rows, refusal = export.draws_expected(1, settings['edge: return basis 2 at multiplier 1e152 (returns of -100%)'])
        self.assertIsNone(refusal)
        self.assertEqual({value for key, value in rows.items() if key[3] == export.DRAW_FIELD['return']
                          and export.stream_of(key[1], 2) is not None}, {-1.0})

    def test_the_constants_are_python_s_literals(self) -> None:
        self.assertEqual([value.hex() for value in export.PATH_CONSTANTS], CONSTANT_HEX)

    def test_each_planted_defect_is_defined_against_the_modules_as_written(self) -> None:
        sources = parity.loader_sources()
        for name, (module, old, new, _) in MUTANTS.items():
            with self.subTest(mutant=name):
                self.assertEqual(sources[module].count(old), 1, old)
                self.assertNotEqual(old, new)
        self.assertEqual(set(EQUIVALENT), {name for name, entry in MUTANTS.items() if not entry[3]})
        self.assertEqual(len(MUTANTS), MUTANT_COUNT)


# The exact fixture: the constants, CPython's documented fsum cases and 10,000 seeded adversarial lists.
EXACT_PROBES = 10_020
EXACT_CHECKS: dict[str, int] = {
    'constants': 1, 'fsum: cancelling magnitudes': 2500, 'fsum: documented': 10, 'fsum: empty': 1,
    'fsum: half-even ties': 2500, 'fsum: mixed signs': 2500, 'fsum: near the largest double': 2,
    'fsum: near the largest double (correction at 2^1023)': 1, 'fsum: near the largest double (correction at the top)': 1,
    'fsum: negative zero': 1, 'fsum: negative zeros': 1, 'fsum: signed zeros': 2501, 'fsum: zero': 1}
# Each probe's status, each fsum's answer and the nine constants.
EXACT_VALUES = 20_048
# Measured 15.9 to 16.8 s on the Mac; x 1.7 hosted, plus 50%, rounded up.
EXACT_LIMIT = 60.0
# The words fixture: 7 seeds x 4 trials of the record, 750 words each.
WORD_COUNTS = (28, 21_000)
WORDS_LIMIT = 60.0
# The draws fixture: the settings, the values compared but the random returns, and the random returns.
# 52 matrix settings (13 cases x inflation varied or not x 2 seeds, 5 pairs), 56 constructed (21 edges, 35 refused)
# and the 1,000-pair subset.
DRAW_COUNTS = (109, 1_044_977, 121_856)
REFUSALS = 35
# The draws run measured 203.6 s on a quiet Mac and 301.1 s loaded; x 1.7 hosted, plus 50%, rounded up.
DRAWS_LIMIT = 800.0
RED_LIMIT = 120.0
MUTANT_LIMIT = 120.0
EXACT_SENTINEL = 200
SETTING_PLACES = {'PS_PAIRS': 1, 'PS_SEED': 2, 'PS_VOLATILITY': 3, 'PS_BASIS': 4, 'PS_VARY': 5, 'PS_DEVIATION': 6,
                  'PS_PERSISTENCE': 7, 'PS_LOWER': 8, 'PS_UPPER': 9, 'PS_INFLATION': 10, 'PS_RETIREMENT': 11,
                  'PS_OPENING': 12, 'PS_LAST': 13, 'PS_SHOCK_YEARS': 14, 'PS_STRESS_COUNT': 15}
CODE_CONSTANTS = ('PATH_FLEXIBLE', 'PATH_RETURN_STRESS', 'PATH_FLEXIBLE_STRESS', 'PATH_FIXED_STRESS',
                  'PATH_RETURN_STRESSES', 'PATH_FIXED_STRESSES', 'PATH_PAIRS_LIMIT', 'PATH_CONSTANTS')
# 1e-12, 0.001, -0.02, 0.04, 0.05, 0.01, pi, 18,000 and 25,000, as Python's literals give them.
CONSTANT_HEX = ['0x1.19799812dea11p-40', '0x1.0624dd2f1a9fcp-10', '-0x1.47ae147ae147bp-6', '0x1.47ae147ae147bp-5',
                '0x1.999999999999ap-5', '0x1.47ae147ae147bp-7', '0x1.921fb54442d18p+1', '0x1.1940000000000p+14',
                '0x1.86a0000000000p+14']
# The planted defects: module, text replaced (once), its replacement, and what must catch it (settings by name, or
# 'exact'); an empty set is an equivalent mutant, with the reason in EQUIVALENT.
ONE = 'texas-example 1 pair'
RETIRED = 'edge: retired before the first plan year'
LONG = 'edge: last age 110 (no longevity stress lengthens)'
FLOOR = 'edge: 2205 floored at -100%'
WIDE = 'edge: wide inflation draws (clamped both ways)'
# The K-7a council review's edges, each the one setting that tells its branch apart.
ASYMMETRY = 'edge: an asymmetry of exactly 1e-12 (0 against 1e-12)'
ZERO_BOUNDS = 'edge: bounds -0 and +0 at a rate of 0'
WEIGHTS = 'edge: working weights totalling 99.95%'
NEAR = 'edge: a near-singular factor (diagonal residual -2.2e-16)'
YEARS = 'edge: 125 years'
NO_EQUITY = 'edge: a no-equity account whose base return r has (1 + r) - 1 != r'
SENTINELS = frozenset({ONE, RETIRED, LONG, FLOOR, WIDE, ASYMMETRY, ZERO_BOUNDS, WEIGHTS, NEAR, YEARS, NO_EQUITY})
MUTANTS: dict[str, tuple[str, str, str, frozenset[str]]] = {
    'flexible stream offset by one (trial vs trial + 1)': (
        'EnginePaths', 'EngineRandom_SeedState mSeed, trial, stream',
        'EngineRandom_SeedState mSeed, trial + 1, stream', SENTINELS),
    '1,001+ not reusing streams 1 to n': (
        'EnginePaths', 'MarketPath code - PATH_FLEXIBLE\n', 'MarketPath code - PATH_FLEXIBLE + mPairs\n', SENTINELS),
    'clamp order swapped': (
        'EnginePaths', """            floored = mLower
            If drawn > mLower Then floored = drawn
            last = mUpper
            If floored < mUpper Then last = floored""", """            floored = mUpper
            If drawn < mUpper Then floored = drawn
            last = mLower
            If floored > mLower Then last = floored""", frozenset({ZERO_BOUNDS})),
    'persistence term reordered': (
        'EnginePaths', """drawn = (mInflation + mPersistence * (last - mInflation)) + _
                    ((mDeviation * Sqr(1 - mPersistence * mPersistence)) * normals(5))""",
        """drawn = mInflation + (mPersistence * (last - mInflation) + _
                    ((mDeviation * Sqr(1 - mPersistence * mPersistence)) * normals(5)))""",
        SENTINELS - {ZERO_BOUNDS}),
    'stress last age not max': (
        'EnginePaths', 'If LONGER_LIFE > mLast Then lastAge = LONGER_LIFE', 'lastAge = LONGER_LIFE',
        frozenset({LONG, YEARS})),
    '2205 floor at -1 dropped': (
        'EnginePaths', 'If shifted > -1 Then gross(asset) = 1 + shifted', 'gross(asset) = 1 + shifted', frozenset({FLOOR})),
    "2205's _apply given True": (
        'EnginePaths', 'Apply year, (age >= mRetirement), age, gross\n        Else\n            For account',
        'Apply year, True, age, gross\n        Else\n            For account', SENTINELS - {RETIRED}),
    'sequence stress ignoring first_retired_age': (
        'EnginePaths', 'If mRetirement > firstRetired Then firstRetired = mRetirement',
        'firstRetired = mRetirement', frozenset({RETIRED})),
    'plain sum for fsum': (
        'EngineMath', '    EngineMath_FSum = hi\n', '    EngineMath_FSum = EngineMath_Sum(values, first, last)\n',
        frozenset({'exact'})),
    'correlation tolerance 1e-11': (
        'EnginePaths', 'DecimalOf(1, 1000000000000#)', 'DecimalOf(1, 100000000000#)', frozenset({'exact'})),
    'pi one unit off': (
        'EngineRandom', 'PI_NUMERATOR As Double = 884279719003555#', 'PI_NUMERATOR As Double = 884279719003556#',
        SENTINELS | {'exact'}),
    'Box-Muller angle as 2 pi times the uniform': (
        'EngineRandom', 'angle = twoPi * (second + 0.5) / TWO32', 'angle = twoPi * ((second + 0.5) / TWO32)',
        frozenset()),
    'isclose at 1e-12 made strict': (
        'EnginePaths', 'Close12 = (Abs(expected - value) <= EnginePaths_Constant(1))',
        'Close12 = (Abs(expected - value) < EnginePaths_Constant(1))', frozenset({ASYMMETRY})),
    'allocation not normalised': (
        'EnginePaths', 'mWeights(mixPhase, account, asset) = mix(asset) / total',
        'mWeights(mixPhase, account, asset) = mix(asset)', frozenset({WEIGHTS})),
    'Cholesky diagonal tolerance dropped': (
        'EnginePaths', 'If i = j And residual >= -EnginePaths_Constant(1) Then', 'If i = j And residual >= 0 Then',
        frozenset({NEAR})),
    'years limit 125 made strict': (
        'EngineRandom', 'If Not (years >= 0 And years <= YEAR_LIMIT) Then',
        'If Not (years >= 0 And years < YEAR_LIMIT) Then', frozenset({YEARS})),
    "_apply's value = expected branch dropped": (
        'EnginePaths', '        If value = expected Then\n', '        If False Then\n', frozenset({NO_EQUITY})),
    'log1p by the host where the shared form belongs': (
        'EnginePaths', 'EnginePaths_Log1p = Log(u) * x / (u - 1)', 'EnginePaths_Log1p = Log(u)', SENTINELS),
}
EQUIVALENT: dict[str, str] = {
    'Box-Muller angle as 2 pi times the uniform': (
        'dividing by 2^32 is exact for every operand here (no subnormal, no overflow), so (a * b) / 2^32 and '
        'a * (b / 2^32) round once and alike: the mutant cannot differ'),
}
MUTANT_COUNT = 18


class FixedRanking(MarketInLibreOffice):
    def test_fixed_codes_match_python_at_all_three_positions(self) -> None:
        """Run the actual rank helper on fixed records and sweep every supported batch size."""
        import market_rank_probes as ranks

        sources = parity.loader_sources()
        self.assertIn('Public Sub EngineKernel_Rank(', sources['EngineKernel'])
        expected = ranks.write(self.folder)
        ranks.instrument(sources)
        parity.install_profile(self.profile, sources)
        self.ran(limit=300)
        self.assertEqual((self.folder / 'chosen.txt').read_text().splitlines(), expected)
        self.assertEqual((self.folder / 'answered.txt').read_text().strip(), str(len(expected) - 1000))
        print(f'{len(expected) - 1000} fixed populations and 3,000 rank positions matched.')


class RankedAudit(MarketInLibreOffice):
    def test_fresh_ranked_funding_rows(self):
        """Check the fixed records and the three separate 38-field reruns against Python."""
        import market_rerun_probes

        market_rerun_probes.run(self)

    def test_ranked_audit_failure_recovery(self):
        """Preserve review, refusal and fault details and discard every incomplete result."""
        import market_rerun_probes

        market_rerun_probes.failures(self)


class BatchOrder(MarketInLibreOffice):
    def test_execution_order_and_storage_positions(self):
        """Resolve every active code and reject invalid counts, steps and inactive codes."""
        import market_order_probes

        market_order_probes.run(self)


class BatchOutcomes(MarketInLibreOffice):
    def test_review_precedence_and_invalid_transitions(self):
        """An incomplete or interrupted batch cannot be published, even after a prior success."""
        import market_outcome_probes

        market_outcome_probes.run(self)


class ReferenceBatch(MarketInLibreOffice):
    def test_actual_run_and_reruns_without_reuse(self):
        """Pair and stress rows, blanks, and three funding ledgers match independent release captures."""
        import market_batch_probes

        market_batch_probes.run(self)

    def test_batch_diagnostics_and_reloads(self):
        """Discard reads across mixed households and retain both first review and later stop."""
        import market_batch_probes

        market_batch_probes.failures(self)


class PairWitness(TestCase):
    def test_optimized_batch_has_both_guardrail_branches(self) -> None:
        """Verify the disposable probe anchors and the independent reference population without Calc."""
        import market_pair_probes as paired

        paired.instrument(self)
        trials, audits = paired.batch.expected(paired.plan())
        self.assertEqual([trials[h, 0, 0, 9] for h in (3, 4)], [0., 7.])
        self.assertEqual({h for h, *_ in trials}, set(range(1, 38)))
        self.assertEqual(len(audits), 3 * 13 * 38)


class PairedBatch(MarketInLibreOffice):
    def test_independent_full_batches_with_and_without_substitution(self) -> None:
        """One draw per pair with both guardrail branches, 33 stresses and three fresh audits."""
        import market_pair_probes as paired

        paired.run(self)

    def test_preflight_and_between_legs(self) -> None:
        """Keep failures, abandon incomplete runs and reject stale or mismatched inputs."""
        import market_pair_probes as paired

        paired.failures(self)
