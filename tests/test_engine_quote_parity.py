"""The VBA quote (unit K-4) against the Python quote: constants, reachability, the checker and parity in Calc.

The checks that need no LibreOffice hold the VBA constants to the Python lists they copy, prove
that no workbook input reaches the quotes VBA refuses (``VBA_ONLY_STATUSES``), and show that the
checker names a one-ulp change. The Calc test writes the standing fixture (the first recorded
year of each state kind, with and without a premium credit and a conversion, the constructed
refusal years and every Missouri owner percent pair), runs ``ParityQuote_Run`` in LibreOffice
and requires every value equal by hex, with the pinned totals. The seeded mutants run when
``ENGINE_QUOTE_MUTANTS=1``; each must be caught.

    PYTHONPATH=tools:tests python -m unittest test_engine_quote_parity
"""

from __future__ import annotations

import ast
import os
import re
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

import engine_parity as parity
import engine_quote_fixture as fixture
import engine_quote_mutants as mutants
from engine_fixture import encode
from parity_fields import QUOTE_FIELDS, QUOTE_PLAIN_FIELDS, fields_digest, harness_constants
from risk_engine.schedule_rules import RULES

ROOT = Path(__file__).resolve().parents[1]
ENGINE = ROOT / 'tools' / 'vba' / 'engine'
HARNESS = ROOT / 'tools' / 'vba' / 'harness'
CONSTANT = re.compile(r'^Public Const (\w+) As Long = (\d+)$', re.MULTILINE)
PRIVATE_CONSTANT = re.compile(r'^Private Const (\w+) As Long = (\d+)$', re.MULTILINE)

# The standing fixture: 13 recorded years, 5 constructed ones, their requests and values.
CASES = 18
REQUESTS = 1443
VALUES = 30881
REFUSED = 163
PERCENTS = 741
STATUSES = {'answered': 1280, 'DrawAboveCapacity': 60, 'BadSide': 18, 'TakeoverOrder': 16, 'SharedNoHousehold': 26,
            'NeedsReviewMissouriHousehold': 12, 'SharedBeforeFirstYear': 19, 'NeedsReviewCaliforniaSteps': 12}


def constants(path: Path, pattern: re.Pattern[str] = CONSTANT) -> dict[str, int]:
    """Read the whole-number constants a module declares, by name."""
    return {name: int(value) for name, value in pattern.findall(path.read_text(encoding='ascii'))}


class Constants(unittest.TestCase):
    """The VBA constants are the Python lists they copy, in the same order."""

    def test_facts_places_follow_the_fixture_field_list(self) -> None:
        held = constants(ENGINE / 'EngineQuote.bas')
        places = {name[3:]: value for name, value in held.items() if name.startswith('QF_') and name != 'QF_TOTAL'}
        self.assertEqual(places, {name: index for index, name in enumerate(fixture.QUOTE_FACT_FIELDS, 1)})
        self.assertEqual(held['QF_TOTAL'], len(fixture.QUOTE_FACT_FIELDS))

    def test_rule_codes_are_the_places_of_the_rule_register(self) -> None:
        held = {name: value for name, value in constants(ENGINE / 'EngineQuote.bas').items() if name.startswith('RULE_')}
        self.assertEqual(held, {fixture.vba_rule_name(rule.name): fixture.rule_code(rule.name) for rule in RULES})
        self.assertEqual(len(held), 65)

    def test_status_codes_are_the_fixture_statuses(self) -> None:
        held = {name: value for name, value in constants(ENGINE / 'EngineSchedule.bas').items() if name.startswith('QS_')}
        self.assertEqual(sorted(held.values()), list(range(19)))
        self.assertEqual(set(fixture.STATUS.values()) | set(fixture.VBA_ONLY_STATUSES), set(range(1, 19)))
        self.assertEqual(set(fixture.STATUS_NAMES), set(range(1, 19)))

    def test_plain_outputs_follow_the_quote_field_list(self) -> None:
        held = {name: value for name, value in constants(ENGINE / 'EngineQuote.bas').items()
                if name.startswith('QO_') and name != 'QO_TOTAL'}
        self.assertEqual(held, {f'QO_{name.upper()}': index for index, name in enumerate(QUOTE_PLAIN_FIELDS, 1)})

    def test_harness_writes_the_fields_of_the_list(self) -> None:
        held = constants(HARNESS / 'ParityQuote.bas', PRIVATE_CONSTANT)
        self.assertEqual(held['FIELD_STATUS'], QUOTE_FIELDS.index('Quote!status') + 1)
        self.assertEqual(held['FIELD_PLAIN'] + 1, QUOTE_FIELDS.index('Quote!margin') + 1)
        self.assertEqual(held['FIELD_LOCAL'], QUOTE_FIELDS.index('Quote!value') + 1)
        self.assertEqual(held['FIELD_CHANGE'], QUOTE_FIELDS.index('Quote!change_distance') + 1)
        harness = (HARNESS / 'ParityHarness.bas').read_text(encoding='ascii')
        self.assertIn(f'Private Const QUOTE_FIELDS_DIGEST As String = "{fields_digest(QUOTE_FIELDS)}"', harness)
        self.assertIn(harness_constants()[-1], harness)


class Reachability(unittest.TestCase):
    """No module under tools builds, from a workbook, the facts of a quote VBA refuses as not ported."""

    def calls(self, name: str) -> list[tuple[Path, ast.Call]]:
        """Every call of a function or class of this name in the Python under tools."""
        found = []
        for path in sorted((ROOT / 'tools').rglob('*.py')):
            for node in ast.walk(ast.parse(path.read_text(encoding='utf-8'))):
                if isinstance(node, ast.Call):
                    func = node.func
                    called = func.attr if isinstance(func, ast.Attribute) else getattr(func, 'id', '')
                    if called == name:
                        found.append((path, node))
        return found

    def test_no_workbook_input_reaches_the_quotes_vba_refuses(self) -> None:
        # The Kansas candidate and the dated California credit enter only through for_year's keywords.
        year_calls = self.calls('for_year')
        self.assertEqual(len(year_calls), 3)
        for path, call in year_calls:
            self.assertEqual({keyword.arg for keyword in call.keywords} & {'kansas_filers', 'california_exemption'}, set(),
                             path)
            self.assertLessEqual(len(call.args), 6, path)
        for name in ('KansasTaxInputs', 'CaliforniaExemptionPolicy', 'BrokerageOwnership', 'MissouriAtParFacts'):
            self.assertEqual(self.calls(name), [], name)
        # Owned brokerage and the Missouri at-par facts enter only through the scenario, which no reader sets.
        for path, call in self.calls('Scenario'):
            self.assertEqual({keyword.arg for keyword in call.keywords} & {'brokerage_ownership', 'missouri_at_par'}, set(),
                             path)
            self.assertLess(len(call.args), 16, path)


class Checker(unittest.TestCase):
    """The comparison names a one-ulp change, a missing or extra value and excuses only VBA-only refusals."""

    def write(self, folder: Path, expected: dict[fixture.Key, float], actual: dict[fixture.Key, float]) -> None:
        """Write a minimal fixture folder with these answers."""
        folder.mkdir(parents=True, exist_ok=True)
        (folder / 'manifest.txt').write_text(f'mode {fixture.MODE}\n', encoding='ascii')
        (folder / 'names.txt').write_text('fictional/plan 2030 #0\n', encoding='ascii')
        for name, rows in (('expected.txt', expected), ('actual.txt', actual)):
            (folder / name).write_text(''.join(f'{k[0]} {k[1]} {k[2]} {k[3]} {encode(v)}\n' for k, v in rows.items()),
                                       encoding='ascii')

    def test_a_one_ulp_change_is_named(self) -> None:
        status, margin = fixture.FIELD['status'], fixture.FIELD['margin']
        expected = {(1, 0, 1, status): 0.0, (1, 0, 1, margin): 1234.5, (1, 0, 2, status): 0.0, (1, 0, 2, margin): -0.0}
        with TemporaryDirectory() as scratch:
            folder = Path(scratch)
            self.write(folder, expected, dict(expected))
            self.assertTrue(fixture.compare(folder).exact)
            moved = dict(expected)
            moved[(1, 0, 1, margin)] = 1234.5000000000002
            self.write(folder, expected, moved)
            report = fixture.compare(folder)
            self.assertFalse(report.exact)
            self.assertEqual(len(report.differing), 1)
            self.assertIn('request 1 Quote!margin', report.differing[0])
            signed = dict(expected)
            signed[(1, 0, 2, margin)] = 0.0
            self.write(folder, expected, signed)
            self.assertEqual(len(fixture.compare(folder).differing), 1)

    def test_missing_extra_and_vba_only_values(self) -> None:
        status, margin = fixture.FIELD['status'], fixture.FIELD['margin']
        expected = {(1, 0, 1, status): 0.0, (1, 0, 1, margin): 5.0}
        with TemporaryDirectory() as scratch:
            folder = Path(scratch)
            self.write(folder, expected, {(1, 0, 1, status): 0.0, (1, 0, 2, margin): 5.0})
            report = fixture.compare(folder)
            self.assertEqual((len(report.missing), len(report.extra)), (1, 1))
            self.write(folder, expected, {(1, 0, 1, status): 17.0})
            report = fixture.compare(folder)
            self.assertTrue(report.compared == 0 and not report.missing and not report.differing)
            self.assertEqual({code: len(names) for code, names in report.vba_only.items()}, {17: 1})

    def test_a_fixture_from_another_tools_tree_is_refused(self) -> None:
        with self.assertRaisesRegex(ValueError, 'export it again'):
            fixture.check_tree({'tools_tree': '0' * 40})

    def test_the_owner_percent_pairs_hold_decimal_ties_the_binary_amounts_miss(self) -> None:
        from fractions import Fraction
        from math import floor

        from risk_engine.missouri_tax import _primary_income_percent

        missed = [pair for pair in fixture.SYNTHETIC_PAIRS if sum(pair) != 0 and _primary_income_percent(pair)
                  != min(100, max(0, floor(100 * Fraction(pair[0]) / (Fraction(pair[0]) + Fraction(pair[1]))
                                           + Fraction(1, 2))))]
        self.assertEqual(len(missed), 3)
        self.assertIn((0.3, 59.7), missed)


class Calc(unittest.TestCase):
    """The VBA quote in LibreOffice equals the Python quote by hex on the standing fixture."""

    folder: Path
    profile: Path
    cases: list[fixture.Case]
    pairs: list[tuple[float, float]]
    created: parity.Outcome
    scratch: TemporaryDirectory[str]

    @classmethod
    def setUpClass(cls) -> None:
        cls.scratch = TemporaryDirectory(prefix='engine-quote-calc-')
        base = Path(cls.scratch.name).resolve()
        cls.folder, cls.profile = base / 'fixture', base / 'profile'
        pairs: list[tuple[float, float]] = []
        cases = fixture.capture(pairs=pairs)
        cls.cases, cls.pairs = cases, pairs
        cls.counts = fixture.write_fixture(cls.folder, fixture.build([*fixture.standing(cases), *fixture.constructed(cases)]),
                                           pairs)
        cls.created = parity.create_profile(cls.profile)
        if cls.created.status == 'done':
            parity.install_profile(cls.profile, parity.loader_sources())

    @classmethod
    def tearDownClass(cls) -> None:
        cls.scratch.cleanup()

    def settled(self, outcome: parity.Outcome) -> None:
        """Skip or fail as the environment says, for an outcome that is not done."""
        verdict, reason = parity.settle(outcome, required=parity.calc_required())
        if verdict == 'skip':
            self.skipTest(reason)
        if verdict == 'fail':
            self.fail(reason)

    def test_the_fixture_totals_are_pinned(self) -> None:
        self.assertEqual(self.counts, {'cases': CASES, 'requests': REQUESTS, 'values': VALUES, 'refused': REFUSED,
                                       'percents': PERCENTS})

    def test_vba_quote_equals_python_by_hex(self) -> None:
        self.settled(self.created)
        outcome, report = fixture.run_quote(self.profile, self.folder)
        self.settled(outcome)
        assert report is not None
        self.assertEqual((report.compared, report.differing[:5], report.missing[:5], report.extra[:5], report.repeated[:5]),
                         (VALUES, [], [], [], []))
        self.assertEqual(report.vba_only, {})
        self.assertEqual(report.statuses, STATUSES)
        self.assertEqual((report.percents, report.percents_differing), (PERCENTS, []))
        self.assertTrue(report.exact)
        print(f'\nquote parity in LibreOffice: {report.compared} values of {REQUESTS} requests on {CASES} years and '
              f'{report.percents} owner percents equal by hex, in {outcome.seconds:.1f} s')

    def test_each_seeded_mutant_is_caught(self) -> None:
        if os.environ.get(mutants.ALL_MUTANTS) != '1':
            self.skipTest(f'The {len(mutants.SEEDED)} seeded mutants run with {mutants.ALL_MUTANTS}=1.')
        self.settled(self.created)
        self.addCleanup(parity.install_profile, self.profile, parity.loader_sources())
        # Each mutant runs on the standing fixture first; one that survives there runs again on the review fixture,
        # the selected years of every plan (fixture.select) and the constructed ones.
        review = self.folder.parent / 'review'
        fixture.write_fixture(review, fixture.build([*fixture.select(self.cases), *fixture.constructed(self.cases)]),
                              self.pairs)
        survived = []
        for mutant in mutants.SEEDED:
            for folder in (self.folder, review):
                run = mutants.run_mutant(self.profile, folder, mutant)
                if run.status in ('timeout', 'missing'):
                    self.settled(parity.Outcome(run.status, run.seconds, run.detail))
                if run.status == 'caught':
                    break
            else:
                survived.append(mutant.label)
        self.assertEqual(sorted(survived), sorted(mutants.SURVIVING))


if __name__ == '__main__':
    unittest.main()
