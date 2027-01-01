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
from collections import Counter
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any
from unittest import mock

import engine_chained_fixture as chained
import engine_parity as parity
import engine_quote_fixture as fixture
import engine_quote_mutants as mutants
from engine_fixture import encode
from parity_fields import QUOTE_FIELDS, QUOTE_PLAIN_FIELDS, fields_digest, harness_constants
from risk_engine import state_schedules
from risk_engine.quote import QuoteFacts
from risk_engine.schedule_rules import RULES

ROOT = Path(__file__).resolve().parents[1]
ENGINE = ROOT / 'tools' / 'vba' / 'engine'
HARNESS = ROOT / 'tools' / 'vba' / 'harness'
CONSTANT = re.compile(r'^Public Const (\w+) As Long = (\d+)$', re.MULTILINE)
PRIVATE_CONSTANT = re.compile(r'^Private Const (\w+) As Long = (\d+)$', re.MULTILINE)

# The quote fixture: 13 recorded years and 32 constructed ones, their requests and values.
CASES = 45
REQUESTS = 18556
VALUES = 330064
REFUSED = 429
STATUSES = {'answered': 18127, 'DrawAboveCapacity': 159, 'BadSide': 43, 'TakeoverOrder': 32, 'SharedNoHousehold': 58,
            'NeedsReviewMissouriHousehold': 28, 'SharedBeforeFirstYear': 43, 'NeedsReviewCaliforniaSteps': 28,
            'NeedsReviewOwned': 25, 'NeedsReviewMissouriAtPar': 13}
# Local quotes whose prediction halfway to the next change misses the plain margin by more than the check
# threshold, in both engines alike (I3): each is a draw at or below zero or beside a change, none a legal request.
SELF_CHECK_FLAGS = 25
# The decimal fixture: owner percent pairs (the populations' and SYNTHETIC_PAIRS) and shortest-decimal values.
PERCENTS = 748
DIGITS = 989
# I8 (nothing moves): the Python quote's outputs on the recorded population (every year the households and the older
# plans quote, each asked as the review fixture asks it), pinned by SHA-256. The same digest comes from the Python of
# integration/1.8.0 at 3f603bf9, the tree this branch last merged: the branch changes no Python under tools but the
# module list (tools/vba_modules.py). Before that merge it was 6aced585..., at the branch's base 86e7e089; the
# integration's Oregon units OR-1 (the 2026 Department of Revenue figures, with the 1e-9 index guard) and OR-2 (the
# chart rounding) moved it. K-5b1 adds one fact, PAYING (place 112 of the facts vector, design K-5 section 0), to every
# year's facts: the digest moved from b2fb82b2... to 612458a6...; with PAYING left out of the facts the branch gives
# b2fb82b2... again, so no other output moved. Task cp5-h4-3 gives places 55 and 56 the primary's own saving in place of the
# household's. Place 55 moves in 29 years: 24 of mo-joint, to half of it, and 5 of x-ks-joint-save-cobra-sell, whose share is
# 0.55 (20,500 to 11,275 in 2027). Every request and every answer is the same. Task
# cp5-h1-5 gives place 53 the primary's share of the benefits, here the half of v1.7.0, and adds each spouse's benefits last.
# Answers of the three Missouri couples with a taxed benefit differ in their last bits, in 37 years, and in 10 requests of mo-joint
# two rule changes on one point are now one.
# The quote part of cp5-m1 adds four facts, all 0 (places 113 to 116): the digest moved from 1faddd04...
# The Treasury interest adds one fact, 0 in every recorded year (place 117): the digest moved from b31c191f..., and
# test_risk_senior_deduction.NothingMoves still holds 1faddd04... with the five left out.
POPULATION = {'cases': 2195, 'requests': 81193, 'values': 1665437, 'refused': 6992, 'percents': 0, 'digits': 0}
POPULATION_DIGEST = 'c6f95a3c848b7a84d118b83feaef074e4b486e8034eb2691291fcc47566a11ec'
# Rules the quote fixture never reports as a change, by side, and why.
NOT_REACHED = {
    1: ['FederalPayroll', 'StatePayroll', 'MissouriFederalDeductionCap', 'SeniorPhaseOut', 'SeniorDeductionGone'],
    -1: ['Conversion balance cap', 'FederalPayroll', 'StatePayroll', 'MissouriFederalDeductionCap', 'SeniorPhaseOut',
         'SeniorDeductionGone'],
}
WHY_NOT_REACHED = {
    **dict.fromkeys(('SeniorPhaseOut', 'SeniorDeductionGone'),
                    'the recorded years are replayed as v1.7.0, without the deduction; test_risk_senior_deduction walks both'),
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
        self.assertEqual(len(held), 67)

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


# K-4c: the seeded batch's base years VBA refuses as not ported, and why no workbook input builds each. They are the
# hand-built state-quote variants of test_risk_state_schedules.california_variants that the H3 jump inventory
# (test_risk_h3_jump_inventory.variants) adds to the seeded pool, made with dataclasses.replace on the first recorded
# ca-single year (plan year 2027, a Single federal return).
UNREACHABLE_BASE_YEARS = {
    'California dated credit': 'a dated 2026 Form 540 exemption credit (CaliforniaExemptionPolicy, two dependents) '
                               'on a 2026 return in plan year 2027: for_year sets an exemption only through its '
                               'california_exemption keyword, which no call under tools passes, and returns the plan '
                               "year's own tax year",
    'California dated credit widened': 'the same quote on a $600,000 traditional account',
    'Kansas candidate, joint, one aged 65': 'a KansasQuote on the 2026 Kansas tables, filed jointly (ages 66 and 60) '
                                            'under a Single federal return in 2027, over KansasTaxInputs: no module '
                                            'under tools builds KansasTaxInputs, for_year builds a KansasQuote only '
                                            'under the Kansas 2027 policies no resolver admits, and then on the '
                                            "year's own tables and the return's own filing status",
    'Kansas candidate, joint, one aged 65 widened': 'the same quote on a $600,000 traditional account',
}
# The state quotes (jump_inventory.state_quote) of those years: a year is not ported exactly when it holds one.
UNREACHABLE_STATE_QUOTES = ('California dated', 'Kansas')
# The seeded strata whose base years are all unreachable, so VBA refuses every seed of them (K-5d's REFUSED_STRATA).
UNREACHABLE_STRATA = (
    ('California dated', 'jump', False), ('California dated', 'knot', False), ('California dated', 'knot', True),
    ('California dated', 'exhaustion', False), ('California dated', 'exhaustion', True),
    ('California dated', 'mandatory', False), ('California dated', 'mandatory', True),
    ('California dated', 'interior', False), ('California dated', 'interior', True),
    ('California dated', 'staircase', False), ('Kansas', 'knot', False), ('Kansas', 'knot', True),
    ('Kansas', 'exhaustion', False), ('Kansas', 'exhaustion', True), ('Kansas', 'mandatory', False),
    ('Kansas', 'mandatory', True), ('Kansas', 'interior', False), ('Kansas', 'interior', True),
)


class SeededStrata(unittest.TestCase):
    """K-4c: why the seeded batch reaches the not-ported status that no workbook year reaches.

    K-4's reachability proof holds for every year a workbook builds; the seeded pool also holds
    hand-built years no workbook builds. Each is named with why (``UNREACHABLE_BASE_YEARS``); they
    fill the named strata whole and no other population VBA answers holds one, so a new unreachable
    year in any of them fails here, without Calc.
    """

    pool: tuple[Any, ...]
    others: list[tuple[str, QuoteFacts]]

    @classmethod
    def setUpClass(cls) -> None:
        import engine_funding_export as funding_export
        import seeded_cases

        cls.pool = seeded_cases.pool()
        recorded = fixture.capture()
        cls.others = [(f'quote fixture {case.name}', case.facts) for case in [*recorded, *fixture.constructed(recorded)]]
        cls.others += [(f'funding {source} {year.household} {year.year}', year.facts)
                       for source, year in funding_export.population_years()]

    def unreachable(self) -> list[Any]:
        """The base years of the seeded pool VBA refuses as not ported."""
        return [year for year in self.pool if fixture.state_kind(year.facts) == fixture.STATE_NOT_PORTED]

    def test_a_year_is_not_ported_exactly_when_its_state_quote_is_unreachable(self) -> None:
        import jump_inventory

        for name, facts in [*((year.household, year.facts) for year in self.pool), *self.others]:
            self.assertEqual(fixture.state_kind(facts) == fixture.STATE_NOT_PORTED,
                             jump_inventory.state_quote(facts.tax) in UNREACHABLE_STATE_QUOTES, name)

    def test_the_seeded_pool_holds_only_the_named_hand_built_years_vba_refuses(self) -> None:
        from risk_engine.state_quote import CaliforniaQuote, KansasQuote
        from risk_engine.tax import KansasTaxInputs
        from test_risk_state_schedules import california_variants

        found = self.unreachable()
        self.assertEqual(sorted(year.household for year in found), sorted(UNREACHABLE_BASE_YEARS))
        built = set(california_variants())
        for year in found:
            tax, state = year.facts.tax, year.facts.tax.state
            self.assertIn(year.household.removesuffix(' widened'), built)
            self.assertEqual((year.year, tax.filing_status), (2027, 'Single'), year.household)
            if isinstance(state, CaliforniaQuote):
                # A dated 2026 credit on a 2026 return, in plan year 2027.
                self.assertIsNotNone(state.exemption)
                self.assertEqual((tax.tax_year, state.exemption.year), (2026, 2026), year.household)
            else:
                # A joint Kansas return on the 2026 Kansas tables, under a Single federal return in 2027.
                self.assertIsInstance(state, KansasQuote)
                self.assertIsInstance(year.facts.income, KansasTaxInputs)
                self.assertEqual((tax.tax_year, state.year.tax_year, state.filing_status), (2027, 2026, 'MFJ'),
                                 year.household)
        print('\nK-4c: the seeded pool holds ' + str(len(self.pool)) + ' base years; VBA refuses '
              + str(len(found)) + ' as not ported, each hand-built: '
              + '; '.join(f'{name} ({why})' for name, why in UNREACHABLE_BASE_YEARS.items()))

    def test_the_unreachable_years_fill_the_named_strata_whole(self) -> None:
        import seeded_cases

        names = set(UNREACHABLE_BASE_YEARS)
        groups = seeded_cases.by_state()
        for state in UNREACHABLE_STATE_QUOTES:
            self.assertEqual({year.household for year in groups[state]} - names, set(), state)
        for state, years in groups.items():
            if state not in UNREACHABLE_STATE_QUOTES:
                self.assertEqual({year.household for year in years} & names, set(), state)
        strata = tuple(cell for cell in seeded_cases.STRATA if cell[0] in UNREACHABLE_STATE_QUOTES)
        self.assertEqual(strata, UNREACHABLE_STRATA)
        print(f'\nK-4c: {len(strata)} of {len(seeded_cases.STRATA)} seeded strata draw only on unreachable base years: '
              + ', '.join(f'{state} {target}{" yielding" if yielding else ""}' for state, target, yielding in strata))

    def test_no_other_population_vba_answers_holds_an_unreachable_year(self) -> None:
        held = [name for name, facts in self.others if fixture.state_kind(facts) == fixture.STATE_NOT_PORTED]
        self.assertEqual(held, [])
        print(f'\nK-4c: none of {len(self.others)} years of the quote fixture and the funding populations is '
              'refused as not ported')

    def test_every_vba_seed_stratum_uses_only_ported_base_years(self) -> None:
        """The historical pool still exercises the named four unreachable bases."""
        import seeded_cases
        import vba_seed_cases
        chosen = {seeded_cases.STRATA[i] for i in vba_seed_cases.POSITIONS}
        self.assertEqual(chosen, set(seeded_cases.STRATA) - set(UNREACHABLE_STRATA))
        for cell in chosen:
            candidates = seeded_cases.candidates(*cell)
            self.assertTrue(candidates, cell)
            self.assertFalse(any(fixture.state_kind(y.facts) == fixture.STATE_NOT_PORTED for y in candidates), cell)


class PythonUnchanged(unittest.TestCase):
    """I8: the Python quote's outputs on the recorded population are the pinned ones; K-4 moves no Python output."""

    def test_the_python_quote_outputs_on_the_population_are_pinned(self) -> None:
        with TemporaryDirectory(prefix='engine-quote-i8-') as scratch:
            folder = Path(scratch)
            counts = fixture.write_fixture(folder, fixture.build(fixture.capture()))
            digest = fixture.outputs_digest(folder)
        self.assertEqual(counts, POPULATION)
        self.assertEqual(digest, POPULATION_DIGEST)
        print(f'\nI8: the Python quote on {counts["cases"]} recorded years, {counts["requests"]} requests and '
              f'{counts["values"]} values ({counts["refused"]} refused) gives the pinned digest {digest[:16]}')


# The chained leg (design section 4.2): the recorded years of the policy fixture's households, by household.
CHAINED_HOUSEHOLDS = 55
CHAINED_YEARS = 2178  # The 17 of chained.NOT_BUILT are left out since cp5-h1-1.
# Its Calc run on the standing recorded years (each asked as the review fixture asks a year); 13 places more from K-5b1,
# one PAYING fact a case, and 52 from the quote part of cp5-m1, four facts a case, and 13 from the Treasury interest. Its wiring gives two of the years the
# deduction: 18,186 values before.
CHAINED_STANDING = {'households': 12, 'cases': 13, 'requests': 874, 'values': 18202, 'refused': 57, 'places': 3934}
CHAIN_LINE = re.compile(r'^ +v\(QF_(\w+)\) = (EnginePolicy\.mPolicy|EngineStatePolicy\.mValue|EngineFacts\.mFact)\(k, '
                        r'(POLICY|SPV|FACT)_(\w+)\)$', re.MULTILINE)


class Chained(unittest.TestCase):
    """The chained leg's table: every fixed place is built by VBA from its own facts and policy or named as Python's,
    VBA's ChainVector writes the places the table names, and the same assembly in Python is ``flatten`` on every
    recorded year, so each quote place derived from for_year or the facts is a policy or fact field."""

    def test_every_place_is_chained_or_named(self) -> None:
        self.assertEqual(set(chained.CHAINED) & set(chained.FROM_PYTHON), set())
        self.assertEqual(set(chained.CHAINED) | set(chained.FROM_PYTHON), set(fixture.QUOTE_FACT_FIELDS))
        print(f'\nchained leg: {len(chained.CHAINED)} of {len(fixture.QUOTE_FACT_FIELDS)} fixed places and the tables '
              f'built by VBA; from Python ({len(chained.FROM_PYTHON)}): '
              + '; '.join(f'{name} ({why})' for name, why in chained.FROM_PYTHON.items()))

    def check_policy_assignments(self, harness: str, year: str) -> None:
        """The harness delegates its final writes to the same policy builder as a production year."""
        chain = harness.split('Private Function ChainVector(', 1)[1].split('\nEnd Function', 1)[0]
        self.assertEqual(chain.rstrip().splitlines()[-1].strip(), 'ChainVector = EngineYear_PolicyPlaces(k, v)')
        self.assertEqual(chain.count('EngineYear_PolicyPlaces('), 1)
        self.assertIn('    mVectorTotal = EngineYear_PolicyPlaces(k, v)\n', year)
        body = year.split('Public Function EngineYear_PolicyPlaces(', 1)[1].split('\nEnd Function', 1)[0]
        sources = {'EnginePolicy.mPolicy': ('policy', 'POLICY'), 'EngineStatePolicy.mValue': ('state', 'SPV'),
                   'EngineFacts.mFact': ('fact', 'FACT')}
        written = {}
        for place, source, prefix, held in CHAIN_LINE.findall(body):
            label, expected_prefix = sources[source]
            self.assertEqual(prefix, expected_prefix, place)
            self.assertNotIn(place, written)
            written[place] = (label, held.lower())
        # K-5e moved the assignments into the shared year opener and folded six four-field
        # bands into one loop. Recover the actual paired slots from both numbered registers.
        loop = ('    For j = 0 To 23\n'
                '        v(QF_ACA_1_START + j) = EnginePolicy.mPolicy(k, POLICY_ACA_BAND_1_START + j)\n'
                '    Next j')
        self.assertEqual(body.count(loop), 1)

        def slots(filename: str, prefix: str) -> dict[int, str]:
            text = (ENGINE / filename).read_text(encoding='ascii')
            pairs = re.findall(rf'^Public Const {prefix}(ACA_\w+) As Long = (\d+)$', text, re.MULTILINE)
            found = {int(position): label for label, position in pairs}
            self.assertEqual(len(found), len(pairs))
            return found

        quote = slots('EngineQuote.bas', 'QF_')
        policy = slots('EngineFactFields.bas', 'POLICY_')
        start = next(i for i, key in quote.items() if key == 'ACA_1_START')
        first = next(i for i, key in policy.items() if key == 'ACA_BAND_1_START')
        for j in range(24):
            key = quote[start + j]
            self.assertNotIn(key, written)
            written[key] = ('policy', policy[first + j].lower())
        table = {place: (('fact' if source == 'household' else source), held)
                 for place, (source, held) in chained.CHAINED.items() if held and source not in ('share', 'senior')}
        self.assertEqual(written, table)
        share = ('        v(QF_HH_PRIMARY_BENEFIT_SHARE) = EngineSocialSecurity_PrimaryShare( _\n'
                 '            EngineFacts.mFact(k, FACT_BENEFIT_BY_OWNER_PRIMARY), EngineFacts.mFact(k, FACT_BENEFIT_BY_OWNER_SPOUSE))\n')
        self.assertEqual(body.count(share), 1)
        senior = ('    v(QF_SENIOR_PEOPLE) = EnginePolicy_Senior(k, SENIOR_PEOPLE)\n'
                  '    If v(QF_SENIOR_PEOPLE) <> 0 Then\n'
                  '        v(QF_SENIOR_AMOUNT) = EnginePolicy_Senior(k, SENIOR_AMOUNT)\n'
                  '        v(QF_SENIOR_PHASEOUT_RATE) = EnginePolicy_Senior(k, SENIOR_RATE)\n'
                  '        v(QF_SENIOR_PHASEOUT_START) = EnginePolicy_Senior(k, SENIOR_START_JOINT)\n')
        self.assertEqual(body.count(senior), 1)

    def test_vba_chains_the_places_the_table_names(self) -> None:
        harness = (HARNESS / 'ParityQuote.bas').read_text(encoding='ascii')
        year = (ENGINE / 'EngineYear.bas').read_text(encoding='ascii')
        self.check_policy_assignments(harness, year)
        assignment = '    v(QF_FEDERAL_DEDUCTION) = EnginePolicy.mPolicy(k, POLICY_FEDERAL_DEDUCTION)'
        self.assertEqual(year.count(assignment), 1)
        for mutant in ('', assignment + '\n' + assignment, assignment.replace('POLICY_', 'FACT_')):
            with self.subTest(change=mutant), self.assertRaises(AssertionError):
                self.check_policy_assignments(harness, year.replace(assignment, mutant))
        for original, change in (('For j = 0 To 23', 'For j = 0 To 22'),
                                 ('POLICY_ACA_BAND_1_START + j', 'POLICY_ACA_BAND_1_END + j')):
            with self.subTest(change=change), self.assertRaises(AssertionError):
                self.check_policy_assignments(harness, year.replace(original, change))
        with self.assertRaises(AssertionError):
            self.check_policy_assignments(harness.replace('EngineYear_PolicyPlaces(k, v)', 'QF_TOTAL'), year)

    def test_the_chained_vector_is_flatten_on_every_recorded_year(self) -> None:
        from risk_engine.facts import law_cells, plan_facts, senior_law
        from risk_engine.tax import TaxTables

        households = chained.quoted_households()
        chosen = chained.chained_cases(fixture.capture(), households)
        differing = []
        for name, cases in chosen.items():
            inputs = households[name]
            tables = TaxTables.from_cells(law_cells(inputs), state_policy=inputs.state_policy)
            years = {year.year: year for year in plan_facts(inputs, None).years}
            for case in cases:
                year = years[chained.year_of(case)]
                tax = tables.for_year(year.year, year.dating_rate, year.tax_index, year.filing_status, year.age,
                                      year.spouse_age, senior_law=senior_law(inputs))
                vector = [float(value) for value in fixture.flatten(case.facts)]
                built = chained.chained_vector(vector, year, tax)
                if [value.hex() for value in built] != [value.hex() for value in vector]:
                    differing.append(case.name)
        self.assertEqual(differing, [])
        self.assertEqual((len(chosen), sum(len(cases) for cases in chosen.values())), (CHAINED_HOUSEHOLDS, CHAINED_YEARS))
        # The end state's chained places are these years' vectors (each moves with QUOTE_FACT_FIELDS), held here
        # without Calc so a new fact cannot leave the opt-in end-state pin behind.
        places = sum(len(fixture.flatten(case.facts)) for cases in chosen.values() for case in cases)
        self.assertEqual(places, END_STATE_CHAINED['places'])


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

    def test_owner_percent_route_around_every_half_and_magnitude_limit(self) -> None:
        """Make the fallback observable in memory, even where both paths give the same integer."""
        from pyopenvba.interpreter import Interpreter

        from risk_engine.missouri_tax import _primary_income_percent

        source = (ENGINE / 'EngineDecimal.bas').read_text(encoding='ascii')
        anchor = '    ownerPower = ReadAmount(owner, R_OWNER, ownerSign)'
        self.assertEqual(source.count(anchor), 1)
        sentinel = '    EngineDecimal_OwnerPercent = -1\n    Exit Function\n'
        vm = Interpreter()
        vm.add_module(source.replace(anchor, sentinel + anchor), name='EngineDecimal')

        def check(x: float, y: float, fast: bool) -> None:
            """The sentinel is outside the range of a valid share. A short route answers before it."""
            expected = _primary_income_percent((x, y)) if fast else -1
            self.assertEqual(vm.run('EngineDecimal_OwnerPercent', [x, y]), expected, (x, y))

        for x, y in ((0., 1.), (1., -0.), (12., 36.), (1e-6, 1e15), (1e15, 1e-6), (0., -0.), (1., -1.), (-3., 2.), (2., -3.)):
            check(x, y, True)
        for k in range(100):
            x, y = 2. * k + 1, 199. - 2 * k
            # Near a half the digits decide where both amounts are 8 or more, and the exact decimals below that.
            digits = min(x, y) >= 8
            check(x, y, digits)
            for direction in (0., math.inf):
                check(math.nextafter(x, direction), y, digits)
                check(x, math.nextafter(y, direction), digits)
        # The 2e-9 guard is in percentage points, with room for binary rounding.
        for sign in (-1., 1.):
            for power in (28, 29, 30):
                delta = sign * 2. ** -power
                check(2.5 + delta, 97.5 - delta, power == 28)
        # Exactly on the binary guard boundary, the shortest-decimal path must still run.
        check(0.499999998, 99.500000002, False)
        check(0.14500000002, 0.85499999998, False)
        check(0.14500000003, 0.85499999997, True)
        for x, y in ((2.500000001, 97.499999999), (0.145, 0.855), (99.5, 0.5000000000000001),
                     (-1., -3.), (sys.float_info.max, sys.float_info.max)):
            check(x, y, False)
        for limit, inside, outside in ((1e-6, math.inf, 0.), (1e15, 0., math.inf)):
            for x, fast in ((math.nextafter(limit, inside), True), (math.nextafter(limit, outside), False)):
                check(x, 1., fast)
                check(1., x, fast)

    def test_owner_percent_uses_original_amounts_and_preserves_public_digits(self) -> None:
        """Price ties and their neighbors with the uninstrumented VBA and the rational oracle."""
        from pyopenvba.interpreter import Interpreter

        from risk_engine.missouri_tax import _primary_income_percent

        vm = Interpreter()
        vm.add_module((ENGINE / 'EngineDecimal.bas').read_text(encoding='ascii'), name='EngineDecimal')
        self.assertEqual(vm.run('EngineDecimal_Shortest', [1.23456789, 0]), -8)
        # The two sums in the last pair of cases round to the same Double.
        pairs = [(sys.float_info.max, sys.float_info.max), (12., 36.), (0.145, 0.855),
                 (0.3, 59.7), (math.nextafter(0.3, 0.), 59.7), (math.nextafter(0.3, 1.), 59.7),
                 (1., -math.nextafter(1., 0.)), (0.14500000002, 0.85499999998),
                 (99.5, 0.5000000000000001), (99.5, 0.5)]
        self.assertEqual([_primary_income_percent(p) for p in pairs], [50, 25, 15, 1, 0, 1, 100, 15, 99, 100])
        for pair in (*pairs, *fixture.SYNTHETIC_PAIRS):
            self.assertEqual(vm.run('EngineDecimal_OwnerPercent', list(pair)), _primary_income_percent(pair), pair)
        self.assertEqual([vm.run('EngineDecimal_DigitLimb', [k]) for k in (0, 1)], [3456789, 12])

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


class MissouriOffline(unittest.TestCase):
    """The VBA quote in an interpreter, with no office program, on every constructed Missouri year."""

    def test_the_vba_quote_is_pythons_on_the_constructed_missouri_years(self) -> None:
        """Status, plain outputs, piece and changes are Python's by hex, on both sides of each named draw and of three others.

        One year has a draw that leaves the couple an income of 0 but for a rounding below it. No engine refuses it.
        """
        from pyopenvba.interpreter import Interpreter, VBAArray

        vm = Interpreter()
        for name, text in parity.kernel_sources().items():
            for size in set(re.findall(r'\bTo ([A-Z_0-9]+)\b', text)):  # the interpreter reads array sizes from public constants
                text = text.replace(f'Private Const {size} As', f'Public Const {size} As')
            vm.add_module(text, name=name)

        def answer(op: int, side: int, draw: float) -> tuple[int, list[float], list[tuple[float, int]]]:
            """Return the VBA answer to one request, in the order of ``fixture.expected_answer``."""
            status = vm.run('EngineQuote_Plain', [draw, False]) if op == fixture.OP_PLAIN else vm.run('EngineQuote_Local', [draw, False, side])
            if status:
                return status, [], []
            if op == fixture.OP_PLAIN:
                return 0, [vm.run('EngineQuote_Out', [k]) for k in range(1, len(QUOTE_PLAIN_FIELDS) + 1)], []
            changes = [(vm.run('EngineQuote_ChangeDistance', [k]), vm.run('EngineQuote_ChangeRule', [k]))
                       for k in range(1, vm.run('EngineQuote_LocalChanges') + 1)]
            return 0, [vm.run('EngineQuote_LocalValue'), *(vm.run('EngineQuote_LocalPiece', [k]) for k in (1, 2, 3)),
                       vm.run('EngineQuote_LocalDistance')], changes

        years = [case for case in fixture.constructed(fixture.capture(('households',))) if case.name.startswith('constructed/missouri')]
        self.assertEqual(len(years), 10)
        for case in years:
            facts = fixture.flatten(case.facts)
            vm.run('EngineQuote_Load', [VBAArray([(1, len(facts))], element_type='Double', items=facts), len(facts)])
            for draw in (0.0, 1_000.5, 60_000.0, *case.extra):
                for op, side in ((fixture.OP_PLAIN, 1), (fixture.OP_LOCAL, 1), (fixture.OP_LOCAL, -1)):
                    with self.subTest(year=case.name, draw=draw, op=op, side=side):
                        status, values, changes = fixture.expected_answer(case.facts, op, False, side, draw)
                        wanted = values if op == fixture.OP_PLAIN else values[:5]
                        found = answer(op, side, draw)
                        self.assertEqual(found[0], status)
                        self.assertEqual([float(value).hex() for value in found[1]], [value.hex() for value in wanted])
                        self.assertEqual([(float(far).hex(), rule) for far, rule in found[2]], [(far.hex(), rule) for far, rule, *_ in changes])
                        if 'no-income-left' in case.name:
                            self.assertEqual(status, 0)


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
        self.assertEqual(len(labels), 32)
        for label in ('missouri-percent-tie', 'changes-5.0e-08-apart', 'changes-1.5e-07-apart', 'kansas-disability-charge',
                      'poverty-line-edge', 'four-times-poverty-line', 'california-half-dollars-even-threshold',
                      'missouri-single-aged-63', 'owned-brokerage', 'missouri-at-par',
                      'missouri-joint-spouse-aged-62', 'oregon-social-security', 'kansas-social-security',
                      'california-social-security'):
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
        households = chained.quoted_households()
        cls.chained_folder = base / 'chained'
        cls.chained_counts = chained.write_fixture(
            cls.chained_folder, chained.chained_cases(fixture.build(fixture.standing(cases)), households), households)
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

    def test_vba_chained_leg_equals_python_by_hex(self) -> None:
        self.assertEqual(self.chained_counts, CHAINED_STANDING)
        self.settled(self.created)
        outcome, report = chained.run_chained(self.profile, self.chained_folder)
        self.settled(outcome)
        assert report is not None
        self.assertEqual((report.quote.compared, report.quote.differing[:5], report.quote.missing[:5],
                          report.quote.extra[:5], report.places, report.places_differing[:5]),
                         (CHAINED_STANDING['values'], [], [], [], CHAINED_STANDING['places'], []))
        self.assertEqual(report.quote.vba_only, {})
        self.assertTrue(report.exact)
        print(f'\nchained leg in LibreOffice (VBA facts and policy into the VBA quote), {CHAINED_STANDING["cases"]} '
              f'recorded years of {CHAINED_STANDING["households"]} households in {outcome.seconds:.1f} s: '
              + chained.summary(report))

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


END_STATE = 'ENGINE_QUOTE_END_STATE'
# The end-state population (K-4d): every year the recorded populations quote, asked as the review fixture asks it,
# and the constructed years, with the totals of its run.
END_STATE_COUNTS = {'cases': 2227, 'requests': 82916, 'values': 1699100, 'refused': 7224, 'percents': 0, 'digits': 0}
END_STATE_COMPARED = 1699100
END_STATE_STATUSES = {'answered': 75692, 'DrawAboveCapacity': 4876, 'BadSide': 2225, 'TakeoverOrder': 16,
                      'SharedNoHousehold': 26, 'NeedsReviewMissouriHousehold': 12, 'SharedBeforeFirstYear': 19,
                      'NeedsReviewCaliforniaSteps': 12, 'NeedsReviewOwned': 25, 'NeedsReviewMissouriAtPar': 13}
END_STATE_VBA_ONLY: dict[int, int] = {}
# The chained leg on every recorded year of the end state, asked as the end state asks it. 2,195 places more from
# K-5b1, one PAYING fact a case (479,299 before); Chained.test_the_chained_vector_is_flatten_on_every_recorded_year
# holds the places without Calc. Since cp5-h1-1 the 17 years of chained.NOT_BUILT are left out: before, 2,195 cases, 81,193 requests,
# 1,665,477 values, 6,992 of the requests refused, and 481,494 places. Since cp5-h1-5 each Missouri year has the share of its own facts:
# 1,650,319 values before.
# The quote part of cp5-m1 adds four places a case: 479,029 before. Its wiring gives 23 of the years the deduction: 1,648,735 values before.
END_STATE_CHAINED = {'households': 55, 'cases': 2178, 'requests': 80503, 'values': 1648979, 'refused': 6939,
                     'places': 489919}


class EndState(unittest.TestCase):
    """K-4d's end-state test: the whole population, the state policy and the pins, in one opt-in run.

    It runs with ENGINE_QUOTE_END_STATE=1 (about 30 minutes in Calc). It passes only when the VBA quote
    equals Python's by hex on every request of every recorded year and every constructed one (I1 to
    I6), refusals equal both ways with none missing or extra, the VBA-only refusals are the pinned
    ones, the state policy equals for_year on the policy fixture (I7), the Python outputs are the
    pinned digest (I8), the chained leg (VBA's own facts and policy into its quote, design section 4.2)
    equals Python by hex on every recorded year, the fixtures were written from this tools tree (I9) and the mutant tables
    name every design mutant, and every seeded quote mutant ended as ``EXPECTED`` says on this tools
    tree, by the receipts of its runs (``python tests/engine_quote_mutants.py OUT`` writes one; name
    them in ENGINE_QUOTE_MUTANT_RECEIPTS). The policy mutants run in their own opt-in test
    (ENGINE_POLICY_MUTANTS=1), which asserts each outcome.
    """

    def test_vba_quote_parity_end_state(self) -> None:
        if os.environ.get(END_STATE) != '1':
            self.skipTest(f'the end-state run takes about 30 minutes in Calc; it runs when {END_STATE}=1')
        import platform

        import engine_policy_fixture as policy
        import test_engine_state_policy as policy_test

        named = os.environ.get(mutants.RECEIPTS, '')
        if not named:
            self.fail(f'the end state needs the receipts of the quote mutants run on this tools tree: run '
                      f'"python tests/engine_quote_mutants.py OUT" and name OUT/receipt.json in {mutants.RECEIPTS}')
        ran = mutants.read_receipts([Path(path) for path in named.split(os.pathsep)])
        with TemporaryDirectory(prefix='engine-quote-end-') as scratch:
            base = Path(scratch).resolve()
            recorded = fixture.capture()
            cases = fixture.build([*recorded, *fixture.constructed(recorded)])
            counts = fixture.write_fixture(base / 'quote', cases)
            fixture.write_fixture(base / 'population', fixture.build(fixture.capture()))
            self.assertEqual(fixture.outputs_digest(base / 'population'), POPULATION_DIGEST)
            policy_counts = policy.write_fixture(base / 'policy', policy.households())
            households = chained.quoted_households()
            chained_counts = chained.write_fixture(base / 'chained', chained.chained_cases(recorded, households),
                                                   households)
            created = parity.create_profile(base / 'profile')
            verdict, reason = parity.settle(created, required=parity.calc_required())
            if verdict == 'skip':
                self.skipTest(reason)
            if verdict == 'fail':
                self.fail(reason)
            parity.install_profile(base / 'profile', parity.loader_sources())
            outcome, report = fixture.run_quote(base / 'profile', base / 'quote', limit=fixture.ALL_LIMIT)
            self.assertEqual(outcome.status, 'done', outcome.detail)
            assert report is not None
            policy_outcome, policy_report = policy.run_policy(base / 'profile', base / 'policy')
            self.assertEqual(policy_outcome.status, 'done', policy_outcome.detail)
            assert policy_report is not None
            chained_outcome, chained_report = chained.run_chained(base / 'profile', base / 'chained',
                                                                  limit=fixture.ALL_LIMIT)
            self.assertEqual(chained_outcome.status, 'done', chained_outcome.detail)
            assert chained_report is not None
            tree = fixture.read_manifest(base / 'quote')['tools_tree']
        self.assertEqual(counts, END_STATE_COUNTS)
        self.assertEqual((report.compared, report.differing[:5], report.missing[:5], report.extra[:5],
                          report.repeated[:5], report.again_differing, report.impure),
                         (END_STATE_COMPARED, [], [], [], [], [], []))
        self.assertEqual(report.statuses, END_STATE_STATUSES)
        self.assertEqual({code: len(names) for code, names in report.vba_only.items()}, END_STATE_VBA_ONLY)
        self.assertTrue(report.exact)
        self.assertTrue(policy_report.exact)
        self.assertEqual(chained_counts, END_STATE_CHAINED)
        self.assertEqual((chained_report.quote.compared, chained_report.places, chained_report.quote.vba_only),
                         (END_STATE_CHAINED['values'], END_STATE_CHAINED['places'], {}))
        self.assertTrue(chained_report.exact, chained_report.places_differing[:5] + chained_report.quote.differing[:5])
        self.assertEqual(policy_counts['values'], policy_test.VALUES)
        designed = {*mutants.EXPECTED, *mutants.EXCLUDED, *mutants.SAME_AS, *(m.label for m in mutants.SEEDED)}
        self.assertTrue({m.label for m in mutants.SEEDED} <= designed)
        # Every seeded quote mutant ended as EXPECTED says on this tools tree, by the receipts of its runs.
        self.assertEqual(ran, {m.label: mutants.EXPECTED.get(m.label, ('caught', ''))[0] for m in mutants.SEEDED})
        self.assertEqual(set(policy_test.POLICY_EXPECTED), {m.label for m in policy_test.POLICY_MUTANTS})
        by_state: dict[str, list[int]] = {}
        for case in cases:
            tally = by_state.setdefault(STATE_NAMES[fixture.state_kind(case.facts)], [0, 0, 0])
            tally[0] += 1
            tally[1] += len(case.requests)
            tally[2] += len({(convert, draw) for _, convert, _, draw in case.requests})
        reached = fixture.coverage(cases)
        names = [rule.name for rule in RULES]
        print(f'\nend state on {platform.platform()}, tools tree {tree}: quote parity {report.compared} values of '
              f'{counts["requests"]} requests on {counts["cases"]} years equal by hex in {outcome.seconds:.0f} s; '
              + '; '.join(f'{state}: {years} years, {asked} quotes, {positions} positions'
                          for state, (years, asked, positions) in sorted(by_state.items()))
              + f'; refusals {counts["refused"]} equal both ways, statuses {report.statuses}; VBA-only '
              + '; '.join(f'{fixture.STATUS_NAMES[code]} {len(found)}' for code, found in report.vba_only.items())
              + f'; rules reached on side +1: {len(reached[1])} of {len(names)}, not reached '
              + ', '.join(name for name in names if name not in reached[1])
              + f'; on side -1: {len(reached[-1])}, not reached '
              + ', '.join(name for name in names if name not in reached[-1])
              + f'; self-check failing alike at {len(report.self_check_failed)}; policy parity (I7): '
              + policy.summary(policy_report)
              + f' in {policy_outcome.seconds:.0f} s; chained leg (VBA facts and policy into the VBA quote): '
              + chained.summary(chained_report) + f' in {chained_outcome.seconds:.0f} s; I8 digest {POPULATION_DIGEST[:16]} held; skipped here: the '
              f'{len(policy_test.POLICY_MUTANTS)} policy mutants, which run in their own opt-in test; the '
              f'{len(ran)} quote mutants ended as expected by their receipts on this tree: '
              + ', '.join(f'{outcome} {count}' for outcome, count in sorted(Counter(ran.values()).items())))


STATE_NAMES = {0: 'no state income tax', 1: 'California', 2: 'Kansas', 3: 'Oregon', 4: 'Missouri', 5: 'Kansas candidate'}


if __name__ == '__main__':
    unittest.main()
