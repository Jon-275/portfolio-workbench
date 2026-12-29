"""The VBA state policy (unit K-4a) against Python's ``TaxTables.for_year``: constants, reachability, parity, mutants.

The checks that need no LibreOffice hold ``EngineStatePolicy``'s constants to the Python lists
they copy and prove which state policies a workbook reaches: every policy a workbook input can
name is ported, and the two Kansas 2027 policies, which no workbook input reaches, are priced
for parity yet refused as not admitted, counted and named. The Calc test writes the policy
fixture (every household of the facts fixture, design section 6, and the constructed policy
households), runs ``ParityQuote_Run`` in mode ``policy`` and requires every federal and state
policy value and every state schedule number equal to Python's by hex (invariant I7), with the
pinned totals. The seeded policy mutants run when ``ENGINE_POLICY_MUTANTS=1``; each must end as
``POLICY_EXPECTED`` says.

    PYTHONPATH=tools:tests python -m unittest test_engine_state_policy
"""

from __future__ import annotations

import ast
import os
import re
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

import engine_parity as parity
import engine_policy_fixture as fixture
from engine_quote_mutants import Mutant
from parity_fields import POLICY_FIELDS, STATE_POLICY_FIELDS, fields_digest, harness_constants
from state_policy import (
    CALIFORNIA_POLICIES, KANSAS_CANDIDATE_POLICY, KANSAS_PLANNING_POLICY, TABLE_POLICIES, resolve_engine_state_policy,
    resolve_multi_state_policy, resolve_state_policy, resolve_table_state_policy, saved_california,
)

ROOT = Path(__file__).resolve().parents[1]
ENGINE = ROOT / 'tools' / 'vba' / 'engine'
HARNESS = ROOT / 'tools' / 'vba' / 'harness'
CONSTANT = re.compile(r'^Public Const (\w+) As Long = (\d+)$', re.MULTILINE)
RESOLVE = re.compile(r'If jurisdiction = "(\w+)" And version = "([\w.-]+)" Then code = (SP_\w+)')
ALL_MUTANTS = 'ENGINE_POLICY_MUTANTS'

# The policy fixture: 71 households of the facts fixture and 20 constructed ones, on both price paths.
HOUSEHOLDS = 91
YEARS = 7884
REFUSED = 260
VALUES = 1795938
STATUSES = {'priced': 7624, 'LawMissing': 120, 'FloorsNotAscending': 120, 'KansasOnly2027': 18, 'KansasUnpublished': 2}
NOT_ADMITTED = ['policy-kansas-candidate-single', 'policy-kansas-candidate-joint', 'policy-kansas-candidate-unpublished',
                'policy-kansas-planning-single', 'policy-kansas-planning-joint']
# The modules under tools that name a Kansas 2027 policy, and why none builds it from a workbook input.
KANSAS_2027_NAMED = {
    'tools/state_policy.py': 'defines the two policies; no resolver catalog lists them',
    'tools/risk_engine/tax.py': 'TaxTables accepts them when handed one, and for_year prices them',
    'tools/risk_engine/state_quote.py': 'KansasQuote is the quote for_year builds for them',
}

# The seeded mutants of the state policy (design section 5, K-4a), and the outcome each must reach.
POLICY_MUTANTS: tuple[Mutant, ...] = (
    Mutant('the SDI year off by one', 'EngineStatePolicy', 'calendarYear >= mLaw(SL_CA_SDI_YEAR)',
           'calendarYear > mLaw(SL_CA_SDI_YEAR)'),
    Mutant('the Kansas factor not 1', 'EnginePolicy',
           'calendarYear = FIRST_PUBLISHED_YEAR Then factor = 1', 'calendarYear = FIRST_PUBLISHED_YEAR Then factor = factor'),
    Mutant('the Kansas factor set to the tax index', 'EnginePolicy',
           'calendarYear = FIRST_PUBLISHED_YEAR Then factor = 1',
           'calendarYear = FIRST_PUBLISHED_YEAR Then factor = taxIndex'),
    Mutant('a Kansas unpublished year using the published table', 'EnginePolicy',
           'If calendarYear = BASE_YEAR Or calendarYear = FIRST_PUBLISHED_YEAR Then factor = 1',
           'If calendarYear >= BASE_YEAR Then factor = 1'),
    Mutant('the Oregon 50 floor set to 5', 'EngineStatePolicy',
           'MaxOf(1, index), _\n        mLaw(SL_OR_BRACKET_MULTIPLE))', 'MaxOf(1, index), _\n        mLaw(SL_OR_DEDUCTION_MULTIPLE))'),
    Mutant('whole dollars rounded to even', 'EngineStatePolicy', '    WholeDollars = Int(amount + 0.5)',
           '    WholeDollars = Round(amount)'),
    Mutant('the Oregon floor not held at its 2026 value', 'EngineStatePolicy',
           'mLaw(SL_OR_SINGLE_FLOOR_1 + which - 1) * MaxOf(1, index)', 'mLaw(SL_OR_SINGLE_FLOOR_1 + which - 1) * index'),
    Mutant('equal floors refused', 'EngineStatePolicy',
           '        If floorValues(j - 1) > floorValues(j) Then Refuse k, PS_FLOORS',
           '        If floorValues(j - 1) >= floorValues(j) Then Refuse k, PS_FLOORS'),
    Mutant('California steps reviewed at a zero reduction', 'EngineStatePolicy',
           'mValue(k, SPV_CA_CREDIT_REDUCTION) < 0 Then', 'mValue(k, SPV_CA_CREDIT_REDUCTION) <= 0 Then'),
)
POLICY_EXPECTED: dict[str, tuple[str, str]] = {
    'the SDI year off by one': ('caught', 'a California year 2027 with B251 takes the older rate'),
    'the Kansas factor not 1': ('equivalent', 'in the facts a confirmed Kansas year has tax_index = 1 in 2026 and '
                                              '1 + its dating rate in 2027, exactly, so tax_index / (1 + inflation) '
                                              'is already 1 (for_year refuses any other index: KansasFirstProjection); '
                                              'the variant below is seeded in its place and caught'),
    'the Kansas factor set to the tax index': ('caught', 'a confirmed Kansas 2027 year prices federal amounts at '
                                                         '1 + its rate'),
    'a Kansas unpublished year using the published table': ('caught', 'a projected Kansas planning year (2028 on) '
                                                                      'prices federal amounts at a factor of 1'),
    'the Oregon 50 floor set to 5': ('caught', "an Oregon year's lower bracket break floors to $5, not $50"),
    'whole dollars rounded to even': ('caught', 'policy-ca-half-dollar-even: an indexed credit of $162.50 is $163, '
                                                "not banker's $162"),
    'the Oregon floor not held at its 2026 value': ('caught', 'policy-oregon-deflation-single and -joint: a tax index '
                                                              'below 1 would lower the Single floors'),
    'equal floors refused': ('caught', 'policy-ca-floors-equal: for_year allows equal floors (a zero-width band) and '
                                       'refuses only floors that descend'),
    'California steps reviewed at a zero reduction': ('caught', 'policy-ca-no-credit-reduction: a credit reduction of '
                                                                '0 needs no review; only a negative one does'),
}


def constants(path: Path) -> dict[str, int]:
    """Read the whole-number public constants a module declares, by name."""
    return {name: int(value) for name, value in CONSTANT.findall(path.read_text(encoding='ascii'))}


def run_names(held: dict[str, int], prefix: str) -> dict[str, int]:
    """The places a module names with ``prefix``, by their lower-case names; a run is named by its first place."""
    found = {}
    for name, value in held.items():
        if name.startswith(prefix) and not name.endswith('_TOTAL') and name != f'{prefix}ADMITTED_LAST':
            found[name[len(prefix):].lower()] = value
    return found


class Constants(unittest.TestCase):
    """EngineStatePolicy's constants are the Python lists they copy, in the same order."""

    held = constants(ENGINE / 'EngineStatePolicy.bas')

    def test_value_places_follow_the_state_policy_fields(self) -> None:
        places = run_names(self.held, 'SPV_')
        for name, place in places.items():
            self.assertEqual(STATE_POLICY_FIELDS[place - 1], name)
        self.assertEqual(self.held['SPV_TOTAL'], len(STATE_POLICY_FIELDS))
        self.assertEqual(len(POLICY_FIELDS), 1 + 54 + len(STATE_POLICY_FIELDS))

    def test_law_places_follow_the_state_law_vector(self) -> None:
        places = run_names(self.held, 'SL_')
        for name, place in places.items():
            self.assertEqual(fixture.STATE_LAW[place - 1], name)
        self.assertEqual(self.held['SL_TOTAL'], len(fixture.STATE_LAW))
        law = dict(fixture.state_law())
        self.assertEqual((law['ks_confirmed_last'], law['ks_last_year'], law['or_bracket_multiple']), (2027, 9999, 50))

    def test_policy_codes_follow_the_policies_for_year_prices(self) -> None:
        codes = {name: value for name, value in self.held.items() if name.startswith('SP_') and name != 'SP_ADMITTED_LAST'}
        self.assertEqual(sorted(codes.values()), list(range(len(fixture.POLICIES) + 1)))
        text = (ENGINE / 'EngineStatePolicy.bas').read_text(encoding='ascii')
        resolved = {(jurisdiction, version): codes[code] for jurisdiction, version, code in RESOLVE.findall(text)}
        self.assertEqual(resolved, {(policy.jurisdiction, policy.version): code
                                    for code, policy in enumerate(fixture.POLICIES, 1)})
        self.assertNotIn(fixture.MISSOURI_OWNER_PREVIEW.version, text)

    def test_statuses_follow_the_fixture(self) -> None:
        statuses = {name: value for name, value in self.held.items() if name.startswith('PS_') and name != 'PS_PRICED'}
        self.assertEqual(sorted(statuses.values()), sorted(set(fixture.STATUS.values())))
        self.assertEqual(set(fixture.STATUS_NAMES), set(fixture.STATUS.values()))

    def test_harness_holds_the_policy_digest(self) -> None:
        harness = (HARNESS / 'ParityHarness.bas').read_text(encoding='ascii')
        self.assertIn(f'Private Const POLICY_FIELDS_DIGEST As String = "{fields_digest(POLICY_FIELDS)}"', harness)
        self.assertIn(harness_constants()[-1], harness)


class Reachability(unittest.TestCase):
    """Every policy a workbook input names is ported; the Kansas 2027 policies are reached from none."""

    def test_every_policy_a_workbook_names_is_ported_and_admitted(self) -> None:
        named = {*TABLE_POLICIES, *CALIFORNIA_POLICIES.values()}
        for policy in named:
            self.assertIn(policy, fixture.POLICIES)
            self.assertTrue(fixture.admitted(policy), policy.version)
        admitted_last = constants(ENGINE / 'EngineStatePolicy.bas')['SP_ADMITTED_LAST']
        self.assertEqual({policy for policy in fixture.POLICIES[:admitted_last]}, named)
        self.assertEqual(saved_california(None), fixture.POLICIES[2])

    def test_no_resolver_admits_a_kansas_2027_policy(self) -> None:
        resolvers = (resolve_state_policy, resolve_multi_state_policy, resolve_table_state_policy,
                     resolve_engine_state_policy)
        for policy in (KANSAS_CANDIDATE_POLICY, KANSAS_PLANNING_POLICY):
            self.assertFalse(fixture.admitted(policy))
            self.assertIn(policy.version, fixture.NOT_ADMITTED)
            for resolver in resolvers:
                with self.assertRaises(ValueError, msg=f'{resolver.__name__} {policy.version}'):
                    resolver(policy.jurisdiction, policy.version)
            self.assertNotEqual(saved_california(policy.version), policy)

    def test_only_the_named_modules_name_a_kansas_2027_policy(self) -> None:
        names = {'KANSAS_CANDIDATE_POLICY', 'KANSAS_PLANNING_POLICY'}
        versions = {KANSAS_CANDIDATE_POLICY.version, KANSAS_PLANNING_POLICY.version}
        found = set()
        texts = set()
        for path in sorted((ROOT / 'tools').rglob('*.py')):
            text = path.read_text(encoding='utf-8')
            if any(word in text for word in (*names, *versions)):
                texts.add(path.relative_to(ROOT).as_posix())
            for node in ast.walk(ast.parse(text)):
                # A bare name, an attribute (state_policy.KANSAS_CANDIDATE_POLICY), an imported name (also under
                # another name) or the version text.
                if ((isinstance(node, ast.Name) and node.id in names)
                        or (isinstance(node, ast.Attribute) and node.attr in names)
                        or (isinstance(node, ast.alias) and node.name in names)
                        or (isinstance(node, ast.Constant) and node.value in versions)):
                    found.add(path.relative_to(ROOT).as_posix())
        self.assertEqual(found, set(KANSAS_2027_NAMED))
        # The plain text search finds the same modules, so no reference in another form escapes the walk.
        self.assertEqual(texts, set(KANSAS_2027_NAMED))
        print('\nthe Kansas 2027 policies are named in ' + '; '.join(f'{path} ({why})'
                                                                     for path, why in KANSAS_2027_NAMED.items())
              + f'; not admitted from a workbook: {len(fixture.NOT_ADMITTED)} policies, '
              + '; '.join(fixture.NOT_ADMITTED.values()) + '; not a for_year policy: '
              + '; '.join(fixture.NOT_PRICED.values()))

    def test_no_for_year_output_is_a_seeded_year_vba_refuses(self) -> None:
        # K-4c: on every year of every policy household, both price paths, the Kansas 2027 policies included, for_year
        # builds no dated California credit and a Kansas return only on its own year and filing status; the seeded
        # base years VBA refuses (test_engine_quote_parity.UNREACHABLE_BASE_YEARS) are neither.
        from risk_engine.facts import law_cells, plan_facts
        from risk_engine.state_quote import CaliforniaQuote, KansasQuote
        from risk_engine.tax import TaxTables, YearTax

        def shape(tax: YearTax) -> str:
            """Name a return's state quote by the shapes no for_year output may have."""
            state = tax.state
            if isinstance(state, CaliforniaQuote) and state.exemption is not None:
                return 'dated California'
            if isinstance(state, KansasQuote) and (state.filing_status != tax.filing_status
                                                   or state.year.tax_year != tax.tax_year):
                return 'Kansas off its return'
            return 'Kansas' if isinstance(state, KansasQuote) else 'other'

        import seeded_cases
        seeded_cases.pool()  # built first, so a change to for_year fails the assertions below, not the pool's build
        shapes: dict[str, int] = {}
        refused = 0
        for name, inputs in fixture.households().items():
            tables = TaxTables.from_cells(law_cells(inputs), state_policy=inputs.state_policy)
            for path in (0, 1):
                inflation = None if path == 0 else tuple(fixture.price_path(name, inputs))
                for year in plan_facts(inputs, inflation).years:
                    try:
                        tax = tables.for_year(year.year, year.dating_rate, year.tax_index, year.filing_status,
                                              year.age, year.spouse_age)
                    except ValueError:
                        refused += 1
                        continue
                    shapes[shape(tax)] = shapes.get(shape(tax), 0) + 1
        seeded = {shape(year.facts.tax) for year in seeded_cases.pool()
                  if isinstance(year.facts.tax.state, (CaliforniaQuote, KansasQuote))}
        print(f'\nK-4c: for_year on the policy fixture builds {shapes} and refuses {refused} years; '
              f'the seeded pool also holds {sorted(seeded)}')
        self.assertEqual(set(shapes) & {'dated California', 'Kansas off its return'}, set())
        self.assertEqual((sum(shapes.values()), shapes.get('Kansas')), (STATUSES['priced'], 20))
        self.assertEqual(refused, sum(count for status, count in STATUSES.items() if status != 'priced'))
        self.assertEqual(seeded - {'other'}, {'dated California', 'Kansas off its return'})

    def test_the_statuses_no_household_reaches_are_named(self) -> None:
        reached = {name for name in STATUSES if name != 'priced'}
        self.assertEqual(reached | set(fixture.STATUS_NOT_REACHED), set(fixture.STATUS_NAMES.values()))
        self.assertFalse(reached & set(fixture.STATUS_NOT_REACHED))


class Calc(unittest.TestCase):
    """The VBA state policy in LibreOffice equals for_year by hex on the policy fixture (I7)."""

    folder: Path
    profile: Path
    created: parity.Outcome
    scratch: TemporaryDirectory[str]

    @classmethod
    def setUpClass(cls) -> None:
        cls.scratch = TemporaryDirectory(prefix='engine-policy-calc-')
        base = Path(cls.scratch.name).resolve()
        cls.folder, cls.profile = base / 'fixture', base / 'profile'
        cls.households = fixture.households()
        cls.counts = fixture.write_fixture(cls.folder, cls.households)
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
        self.assertEqual(self.counts, {'households': HOUSEHOLDS, 'years': YEARS, 'refused': REFUSED, 'values': VALUES,
                                       'not_admitted': len(NOT_ADMITTED)})

    def test_vba_policy_equals_for_year_by_hex(self) -> None:
        self.settled(self.created)
        outcome, report = fixture.run_policy(self.profile, self.folder)
        self.settled(outcome)
        assert report is not None
        self.assertEqual((report.compared, report.differing[:5], report.missing[:5], report.extra[:5],
                          report.repeated[:5], report.admitted_differing), (VALUES, [], [], [], [], []))
        self.assertEqual(report.statuses, STATUSES)
        self.assertEqual(report.not_admitted, NOT_ADMITTED)
        self.assertTrue(report.exact)
        print(f'\npolicy parity in LibreOffice, in {outcome.seconds:.1f} s: {fixture.summary(report)}')

    def test_each_policy_mutant_ends_as_expected(self) -> None:
        if os.environ.get(ALL_MUTANTS) != '1':
            self.skipTest(f'the {len(POLICY_MUTANTS)} policy mutants run when {ALL_MUTANTS}=1')
        self.settled(self.created)
        self.assertEqual(set(POLICY_EXPECTED), {mutant.label for mutant in POLICY_MUTANTS})
        ended = {}
        try:
            for mutant in POLICY_MUTANTS:
                parity.install_profile(self.profile, mutated_sources(mutant))
                outcome, report = fixture.run_policy(self.profile, self.folder)
                if outcome.status == 'failed':
                    ended[mutant.label] = 'stopped'
                elif outcome.status != 'done' or report is None:
                    ended[mutant.label] = outcome.status
                elif report.exact:
                    ended[mutant.label] = 'equivalent' if POLICY_EXPECTED[mutant.label][0] == 'equivalent' else 'survived'
                else:
                    ended[mutant.label] = 'caught'
                moved = len(report.differing) + len(report.missing) + len(report.extra) if report else 0
                print(f'\n{mutant.label}: {ended[mutant.label]} in {outcome.seconds:.0f} s, {moved} values moved; '
                      + (report.differing[0] if report and report.differing else outcome.detail.strip()[:200]))
        finally:
            parity.install_profile(self.profile, parity.loader_sources())
        self.assertEqual(ended, {label: outcome for label, (outcome, _) in POLICY_EXPECTED.items()})


def mutated_sources(mutant: Mutant) -> dict[str, str]:
    """The installed module set with the mutant's one change; refuse a text not found exactly once."""
    sources = parity.loader_sources()
    text = sources[mutant.module]
    if text.count(mutant.old) != 1:
        raise ValueError(f'{mutant.label}: the text to replace occurs {text.count(mutant.old)} times in {mutant.module}.')
    sources[mutant.module] = text.replace(mutant.old, mutant.new)
    return sources


if __name__ == '__main__':
    sys.exit(unittest.main())
