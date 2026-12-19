"""The VBA quote (unit K-4) against the Python quote: constants, reachability, the checker, coverage and parity.

The checks that need no LibreOffice hold the VBA constants to the Python lists they copy, prove
that no workbook input reaches the quotes VBA refuses (``VBA_ONLY_STATUSES``), show that the
checker names a one-ulp change, that the Python mirror of VBA's shortest decimal is ``repr``
and reaches each of its branches, and print and pin which rules the standing fixture reaches on
each side. The Calc tests write two fixtures: the quote fixture (the first recorded year of each
state kind, with and without a premium credit and a conversion, every rule change walked on
both sides, and the constructed boundary years) and the decimal fixture (every Missouri owner
percent pair and the shortest-decimal values). They run ``ParityQuote_Run`` in LibreOffice and
require every value equal by hex, VBA's self-check (I3) to agree with Python's, repeated answers
equal and every year's facts and schedules unchanged (I6), with the pinned totals. The seeded
mutants run when ``ENGINE_QUOTE_MUTANTS=1``; each must end as ``engine_quote_mutants.EXPECTED``
says (``python tests/engine_quote_mutants.py OUT`` runs them alone).

    PYTHONPATH=tools:tests python -m unittest test_engine_quote_parity
"""

from __future__ import annotations

import ast
import math
import os
import re
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import mock

import engine_parity as parity
import engine_quote_fixture as fixture
import engine_quote_mutants as mutants
from engine_fixture import encode
from parity_fields import QUOTE_FIELDS, QUOTE_PLAIN_FIELDS, fields_digest, harness_constants
from risk_engine import state_schedules
from risk_engine.schedule_rules import RULES

ROOT = Path(__file__).resolve().parents[1]
ENGINE = ROOT / 'tools' / 'vba' / 'engine'
HARNESS = ROOT / 'tools' / 'vba' / 'harness'
CONSTANT = re.compile(r'^Public Const (\w+) As Long = (\d+)$', re.MULTILINE)
PRIVATE_CONSTANT = re.compile(r'^Private Const (\w+) As Long = (\d+)$', re.MULTILINE)

# The quote fixture: 13 recorded years and 27 constructed ones, their requests and values.
CASES = 40
REQUESTS = 18151
VALUES = 321795
REFUSED = 411
STATUSES = {'answered': 17740, 'DrawAboveCapacity': 146, 'BadSide': 38, 'TakeoverOrder': 32, 'SharedNoHousehold': 58,
            'NeedsReviewMissouriHousehold': 28, 'SharedBeforeFirstYear': 43, 'NeedsReviewCaliforniaSteps': 28,
            'NeedsReviewOwned': 25, 'NeedsReviewMissouriAtPar': 13}
# Local quotes whose prediction halfway to the next change misses the plain margin by more than the check
# threshold, in both engines alike (I3): each is a draw at or below zero or beside a change, none a legal request.
SELF_CHECK_FLAGS = 24
# The decimal fixture: owner percent pairs (the populations' and SYNTHETIC_PAIRS) and shortest-decimal values.
PERCENTS = 748
DIGITS = 989
# Rules the quote fixture never reports as a change, by side, and why.
NOT_REACHED = {
    1: ['FederalPayroll', 'StatePayroll', 'MissouriFederalDeductionCap'],
    -1: ['Conversion balance cap', 'FederalPayroll', 'StatePayroll', 'MissouriFederalDeductionCap'],
}
WHY_NOT_REACHED = {
    'FederalPayroll': 'a constant rule: payroll tax does not depend on the draw, so no quote reports it as a change',
    'StatePayroll': 'a constant rule: the SDI charge does not depend on the draw, so no quote reports it as a change',
    'MissouriFederalDeductionCap': 'the cap ($5,000; $10,000 joint) is above the tier rate times the federal tax at '
                                   'every AGI the 2026 tiers apply to (at most $1,933 single and $1,126 joint '
                                   'over the recorded Missouri years), so it never binds',
    'Conversion balance cap': 'Python reports it walking up only: from one unit above the knot, walking down, the '
                              'nearest change is another rule (checked at all 5 recorded conversion years)',
}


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
        (folder / 'purity.txt').write_text('1 1\n', encoding='ascii')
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
        self.assertEqual(len(missed), 7)
        self.assertIn((0.3, 59.7), missed)
        # The half-percent ties at 98.5 and 99.5 and the constructed Missouri tie year's owner amounts are among them.
        self.assertIn((0.995, 0.005), missed)
        self.assertIn((11174.142565, 25462.390435), missed)
        self.assertIn((0.985, 0.015), fixture.SYNTHETIC_PAIRS)

    def test_the_shortest_decimal_mirror_is_repr_and_reaches_every_branch(self) -> None:
        values = fixture.digit_values()
        self.assertEqual(len(values), DIGITS)
        branches: dict[str, int] = {}
        for x in values:
            digits, power, taken = fixture.shortest_branches(x)
            self.assertEqual((digits, power), fixture.python_digits(x), x.hex())
            for name in taken:
                branches[name] = branches.get(name, 0) + 1
        print(f'\nshortest decimal branches over {len(values)} values: {dict(sorted(branches.items()))}')
        self.assertEqual(set(branches), {'low-inclusive', 'high-inclusive', 'tie-even', 'tie-odd'})
        smallest, largest = math.ldexp(1.0, -1074), sys.float_info.max
        self.assertTrue({smallest, largest, sys.float_info.min, math.nextafter(1.0, 2.0)} <= set(values))

    def test_the_checker_names_repeated_answers_purity_and_digits(self) -> None:
        status, margin = fixture.FIELD['status'], fixture.FIELD['margin']
        expected = {(1, 0, 1, status): 0.0, (1, 0, 1, margin): 5.0}
        with TemporaryDirectory() as scratch:
            folder = Path(scratch)
            self.write(folder, expected, dict(expected))
            (folder / 'again.txt').write_text(f'1 0 1 {margin} {encode(5.5)}\n', encoding='ascii')
            (folder / 'purity.txt').write_text('1 0\n', encoding='ascii')
            report = fixture.compare(folder)
            self.assertEqual((report.asked_again, len(report.again_differing), report.pure, len(report.impure)),
                             (1, 1, 0, 1))
            self.assertFalse(report.exact)
            (folder / 'again.txt').write_text(f'1 0 1 {margin} {encode(5.0)}\n', encoding='ascii')
            (folder / 'purity.txt').write_text('1 1\n', encoding='ascii')
            self.assertTrue(fixture.compare(folder).exact)
            fixture.write_digits(folder, [0.1, 5e-324])
            (folder / 'digits_actual.txt').write_text('1 1 -1\n2 5 -324\n', encoding='ascii')
            self.assertEqual(fixture.compare_digits(folder), (2, []))
            (folder / 'digits_actual.txt').write_text('1 1 -1\n2 5 -323\n', encoding='ascii')
            self.assertEqual(len(fixture.compare_digits(folder)[1]), 1)


class Coverage(unittest.TestCase):
    """The quote fixture's requests reach every rule on each side but the named ones, and the constructed years meet
    the boundaries they were built for."""

    cases: list[fixture.Case]
    built: list[fixture.Case]

    @classmethod
    def setUpClass(cls) -> None:
        cls.cases = fixture.capture()
        cls.built = fixture.build([*fixture.standing(cls.cases), *fixture.constructed(cls.cases)], thorough=True)

    def test_rules_reached_by_side_are_pinned_and_printed(self) -> None:
        reached = fixture.coverage(self.built)
        names = [rule.name for rule in RULES]
        for side in (1, -1):
            missing = [name for name in names if name not in reached[side]]
            print(f'\nside {side:+d}: {len(reached[side])} of {len(names)} rules reached; not reached: '
                  + '; '.join(f'{name} ({WHY_NOT_REACHED[name]})' for name in missing))
            self.assertEqual(missing, NOT_REACHED[side])

    def test_the_constructed_years_are_all_built(self) -> None:
        labels = sorted(case.name.split(' ', 1)[0].split('/', 1)[1] for case in fixture.constructed(self.cases))
        self.assertEqual(len(labels), 27)
        for label in ('missouri-percent-tie', 'changes-5.0e-08-apart', 'changes-1.5e-07-apart', 'kansas-disability-charge',
                      'poverty-line-edge', 'four-times-poverty-line', 'california-half-dollars-even-threshold',
                      'missouri-single-aged-63', 'owned-brokerage', 'missouri-at-par'):
            self.assertIn(label, labels)

    def test_the_missouri_tie_year_prices_the_decimal_percent(self) -> None:
        tie = next(case for case in self.built if case.name.startswith('constructed/missouri-percent-tie'))
        owners = (fixture.MISSOURI_TIE[0], fixture.MISSOURI_TIE[1] - fixture.MISSOURI_TIE[0])
        from risk_engine.missouri_tax import _primary_income_percent
        self.assertEqual(_primary_income_percent(owners), 31)
        self.assertEqual(math.floor(100 * owners[0] / (owners[0] + owners[1]) + 0.5), 30)
        self.assertIn(fixture.MISSOURI_TIE[1], tie.extra)
        # The binary percent changes the state tax of the year at the tie draw: the mutant has a value to move.
        binary = (lambda pair: math.floor(100 * pair[0] / (pair[0] + pair[1]) + 0.5) if pair[0] + pair[1] else 0)
        request = (fixture.OP_PLAIN, False, 1, fixture.MISSOURI_TIE[1])
        decimal_answer = fixture.expected_answer(tie.facts, *request)
        with mock.patch.object(state_schedules, '_primary_income_percent', binary):
            self.assertNotEqual(fixture.expected_answer(tie.facts, *request)[1][0], decimal_answer[1][0])

    def test_changes_within_near_are_reported_together(self) -> None:
        apart = {}
        for gap in fixture.NEAR_GAPS:
            case = next(case for case in self.built if case.name.startswith(f'constructed/changes-{gap:.1e}-apart'))
            counts = {len(fixture.expected_answer(case.facts, *request)[2]) for request in case.requests
                      if request[0] == fixture.OP_LOCAL and request[2] == 1}
            apart[gap] = max(counts)
        self.assertGreater(apart[fixture.NEAR_GAPS[0]], apart[fixture.NEAR_GAPS[1]])

    def test_the_self_check_flags_are_counted(self) -> None:
        flagged = [f'{case.name} request {number}' for case in self.built
                   for number, request in enumerate(case.requests, 1)
                   if request[0] == fixture.OP_LOCAL and request[2] in (1, -1)
                   and (answer := fixture.expected_answer(case.facts, *request))[0] == 0 and answer[1][-1]]
        print(f'\n{len(flagged)} local quotes fail the self-check in Python (I3), each named in the Calc receipt')
        self.assertEqual(len(flagged), SELF_CHECK_FLAGS)


class Calc(unittest.TestCase):
    """The VBA quote in LibreOffice equals the Python quote by hex on the quote and decimal fixtures."""

    folder: Path
    decimal: Path
    profile: Path
    created: parity.Outcome
    scratch: TemporaryDirectory[str]

    @classmethod
    def setUpClass(cls) -> None:
        cls.scratch = TemporaryDirectory(prefix='engine-quote-calc-')
        base = Path(cls.scratch.name).resolve()
        cls.folder, cls.decimal, cls.profile = base / 'fixture', base / 'decimal', base / 'profile'
        pairs: list[tuple[float, float]] = []
        cases = fixture.capture(pairs=pairs)
        cls.counts = fixture.write_fixture(cls.folder, fixture.build([*fixture.standing(cases), *fixture.constructed(cases)],
                                                                     thorough=True))
        cls.decimal_counts = fixture.write_fixture(cls.decimal, [], pairs, fixture.digit_values())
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
                                       'percents': 0, 'digits': 0})
        self.assertEqual(self.decimal_counts, {'cases': 0, 'requests': 0, 'values': 0, 'refused': 0,
                                               'percents': PERCENTS, 'digits': DIGITS})

    def test_vba_quote_equals_python_by_hex(self) -> None:
        self.settled(self.created)
        outcome, report = fixture.run_quote(self.profile, self.folder)
        self.settled(outcome)
        assert report is not None
        self.assertEqual((report.compared, report.differing[:5], report.missing[:5], report.extra[:5], report.repeated[:5]),
                         (VALUES, [], [], [], []))
        self.assertEqual(report.vba_only, {})
        self.assertEqual(report.statuses, STATUSES)
        self.assertEqual(len(report.self_check_failed), SELF_CHECK_FLAGS)
        self.assertEqual((report.again_differing, report.impure, report.pure), ([], [], CASES))
        self.assertGreater(report.asked_again, 0)
        self.assertTrue(report.exact)
        print(f'\nquote parity in LibreOffice: {report.compared} values of {REQUESTS} requests on {CASES} years equal by '
              f'hex, in {outcome.seconds:.1f} s ({1e6 * outcome.seconds / REQUESTS:.0f} microseconds a request); '
              f'self-check (I3) agrees, failing alike at {len(report.self_check_failed)}: '
              + '; '.join(report.self_check_failed)
              + f'; {report.asked_again} requests asked twice gave the same bits and all {report.pure} years kept '
                'their facts and schedules (I6)')

    def test_vba_decimals_equal_python(self) -> None:
        self.settled(self.created)
        outcome, report = fixture.run_quote(self.profile, self.decimal)
        self.settled(outcome)
        assert report is not None
        self.assertEqual((report.percents, report.percents_differing), (PERCENTS, []))
        self.assertEqual((report.digits, report.digits_differing[:5]), (DIGITS, []))
        print(f'\ndecimals in LibreOffice: {report.percents} Missouri owner percents and {report.digits} shortest '
              f'decimals equal Python, in {outcome.seconds:.1f} s')

    def test_each_seeded_mutant_ends_as_expected(self) -> None:
        if os.environ.get(mutants.ALL_MUTANTS) != '1':
            self.skipTest(f'The {len(mutants.SEEDED)} seeded mutants run with {mutants.ALL_MUTANTS}=1.')
        self.settled(self.created)
        fixtures = mutants.write_fixtures(self.folder.parent / 'mutants')
        ended = mutants.run_all(self.profile, fixtures)
        for label, (run, folder) in ended.items():
            print(mutants.describe(label, run, folder))
            if run.status in ('timeout', 'missing'):
                self.settled(parity.Outcome(run.status, run.seconds, run.detail))
        self.assertEqual({label: mutants.outcome_of(run, label) for label, (run, _) in ended.items()},
                         {mutant.label: mutants.EXPECTED.get(mutant.label, ('caught', ''))[0] for mutant in mutants.SEEDED})


if __name__ == '__main__':
    unittest.main()
