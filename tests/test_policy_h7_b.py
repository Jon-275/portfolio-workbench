"""Required withdrawals, part two: the forced withdrawal of a year is counted exactly once (task cp5-h7-b).

The forced withdrawal is the larger of a series of equal payments and the required withdrawal. It is part of the
year's draw from the traditional account: it pays tax and spending first, it is income once, it takes up room under
the conversion target once, and only what is left of it is saved. No figure moves; the two engines check it now.

    PYTHONPATH=tools:tests python -m unittest test_policy_h7_b
"""
from __future__ import annotations

import json
import unittest
from collections import Counter
from collections.abc import Callable
from dataclasses import replace
from fractions import Fraction
from functools import cache
from types import MappingProxyType
from typing import Any
from unittest.mock import patch

import engine_identities as identities
import engine_parity as parity
import engine_year_opening as opening
import policy_moves as chain
import python_baseline_model
import saved_ledger
import test_policy_h7_a as start_age
import test_written_rows as written_rows
from policy_reference import LAW, MODULES, rmd
from risk_engine import annual, facts
from risk_engine.ledger import BY_NAME
from risk_engine.plan_inputs import PlanInputs
from test_policy_h7_a import FORCED, HAND, REQUIRED, ROOT, WITHDRAWN, household, plan, years

JOINT = {'r9': 70, 'r136': 'MO', 'r137': 'Joint'}
SAVED = 'projection.taxable_savings_deposited'
CONVERTED = 'projection.roth_conversion'
INTEREST = 'projection.taxable_account_interest'
# One household for each way a forced withdrawal meets the rest of a year, all born in 1954 with $1,000,000.
HOUSEHOLDS: dict[str, dict[str, Any]] = {
    'pension pays everything': {},
    'draws more than the forced withdrawal': {'r52': 0, 'r37': 80_000},
    'converts all it can': {'r47': 5_000_000, 'r50': 90, 'r52': 1_000_000},
    'converts up to a target': {'r47': 5_000_000, 'r50': 90, 'r48': 2, 'r49': 200_000},
    'the spouse owns the account and dies in 2028': {'r97': 2, 'r54': 74, **JOINT},
    'starts at 75 by entry': {},
}
PARTS = ('a', 'b', 'c', 'd', 'e', 'f', 'g')


def held(name: str) -> chain.Priced:
    """Price one of the households."""
    return plan(1954, 75 if 'by entry' in name else None, **HOUSEHOLDS[name])


@cache
def asked(name: str) -> tuple[identities.Asked, ...]:
    """Return each year's funding question and answer of one of the households."""
    found = held(name)
    return tuple(identities._questions(lambda: found.model.run(found.model.baseline_returns, audit=True)))


def both(found: Any) -> list[int]:
    """Return the years in which a plan has both a series of equal payments and a required withdrawal."""
    return [year.year for year in found.years if year.sepp_window and year.rmd_divisor]


class Rule(unittest.TestCase):
    """The forced withdrawal in the Python engine."""

    def test_forced_cash_posts_once(self) -> None:
        """Every identity holds in every year of each household, and each part of S12 is seen."""
        for name in HOUSEHOLDS:
            with self.subTest(household=name):
                report = identities.Report()
                found = held(name)
                identities.check_path(report, 'policy', name, lambda: found.model.run(found.model.baseline_returns, audit=True))
                self.assertEqual((dict(report.failed), report.first), ({}, []))
                self.assertGreater(report.checks['S12'], 5 * report.years['policy'])
                self.assertGreater(sum(found.ledger(FORCED, year) > 0 for year in years(found)), 0)

    def test_surplus_of_the_worked_case(self) -> None:
        """Pension 60,000 and 37,735.85 forced, less 42,000 spent and 10,909.50 of tax: 44,826.35 is saved, once.

        Before task cp5-m1 the tax was 11,929.39, as the hand figure says: the deduction for a person of 65 or over takes 1,019.89 off."""
        found = held('pension pays everything')
        tax = 11_929.3867925 - 0.22 * (6_000 - 0.06 * (97_735.8490566 - 75_000))
        self.assertAlmostEqual(tax, float(HAND['m1.with_required_withdrawal.tax']), delta=0.005)
        self.assertAlmostEqual(found.ledger(SAVED, 2027), float(HAND['h7b.surplus_before_m1']) + 11_929.3867925 - tax, delta=1e-6)
        self.assertAlmostEqual(found.ledger(SAVED, 2027), 60_000 + 37_735.8490566 - 42_000 - tax, delta=1e-6)
        question = asked('pension pays everything')[0]
        self.assertAlmostEqual(question.result.tax.ordinary_before_ss, 97_735.8490566, delta=1e-6)
        self.assertEqual(question.result.requested_draw, 0)

    def test_spending_takes_the_forced_cash_first(self) -> None:
        """A year that needs 88,834 draws 88,834 in all: the forced 37,735.85 is part of it and not on top of it."""
        found = held('draws more than the forced withdrawal')
        self.assertAlmostEqual(found.ledger(FORCED, 2027), 37_735.85, delta=0.005)
        self.assertEqual(found.ledger(WITHDRAWN, 2027), 88_834)
        cash = MODULES['cash']
        kept = [draw - cash.federal_tax(LAW, 'single', Fraction(draw), 1, 2027) for draw in (88_833, 88_834)]
        self.assertTrue(kept[0] < 80_000 <= kept[1], kept)
        self.assertLess(found.ledger(SAVED, 2027), 1)

    def test_the_conversion_gets_what_is_left(self) -> None:
        """A conversion takes at most the balance after the draw, and at most the room under the target after it."""
        found = held('converts all it can')
        self.assertEqual(found.ledger(WITHDRAWN, 2027), found.ledger(FORCED, 2027))
        self.assertAlmostEqual(found.ledger(CONVERTED, 2027), float(HAND['h7b.conversion_room']), delta=0.005)
        self.assertEqual(found.ledger('projection.traditional_balance', 2027), 0)
        # A target of 200,000 and a deduction of 18,700, less the pension of 60,000 and the 37,735.85.
        found = held('converts up to a target')
        self.assertAlmostEqual(found.ledger(CONVERTED, 2027), 218_700 - 60_000 - 37_735.8490566, delta=1e-6)
        self.assertAlmostEqual(asked('converts up to a target')[0].result.tax.ordinary_before_ss, 218_700, delta=1e-6)

    def test_after_the_owner_dies(self) -> None:
        """The account of a spouse who died in 2028 pays its withdrawal once, into the survivor's own return."""
        name = 'the spouse owns the account and dies in 2028'
        found = held(name)
        self.assertEqual([found.ledger('projection.household_profile', year) for year in (2028, 2029)], ['Joint', 'Survivor'])
        question = asked(name)[2]
        self.assertAlmostEqual(found.ledger(FORCED, 2029), 42_297.79, delta=0.005)
        self.assertAlmostEqual(question.result.tax.ordinary_before_ss - question.income.ordinary_income,
                               found.ledger(FORCED, 2029) + found.ledger(INTEREST, 2029), delta=1e-8)

    def test_sepp_and_rmd_take_the_larger(self) -> None:
        """Equal payments of 30,000 and a required 37,735.85 force 37,735.85, not 67,735.85, and never more than the balance."""
        required = Fraction(1_000_000) / Fraction('26.5')
        self.assertAlmostEqual(float(rmd.forced(Fraction(1_000_000), Fraction(30_000), required)), float(HAND['h7b.larger_of_two']), delta=0.005)
        # No household reaches both, so the engine is given a year with both: 1,000,000 at 3% and 1,000,000 / 26.5.
        inputs = household(1954, r69=0.03)
        given = facts.plan_facts(inputs)
        for balance, payments, forced in ((1_000_000, 0.03, 37_735.85), (1_000_000, 0.05, 50_000), (1_000_000, 0.0, 37_735.85)):
            with self.subTest(payments=payments):
                own = replace(inputs, values=MappingProxyType({**inputs.values, 69: payments}))
                first = replace(given, years=(replace(given.years[0], sepp_window=True), *given.years[1:]))
                year = annual.AnnualModel.from_facts(own, first)
                row = year.run(year.baseline_returns, audit=True).years[0].audit['Projection']
                self.assertAlmostEqual(row['T'], forced, delta=0.005)
                self.assertAlmostEqual(row['T'], float(rmd.forced(Fraction(balance), Fraction(payments) * balance, required)), delta=1e-6)

    def test_no_household_reaches_both(self) -> None:
        """Equal payments end by 64 and required withdrawals start at 72 or later, for every age, owner and start age."""
        checked, paying = 0, 0
        for opening_age in range(40, 76, 5):
            for retires in range(max(50, opening_age), 76, 3):
                for owner, spouse_age in ((1, opening_age), (2, opening_age - 9), (2, opening_age + 9)):
                    inputs = household(2026 - opening_age, 72, r9=spouse_age, r10=retires, r53=90, r68=1, r97=owner, r137='Joint', r136='MO')
                    found = facts.plan_facts(inputs)
                    self.assertEqual(both(found), [], (opening_age, retires, owner, spouse_age))
                    checked += 1
                    paying += any(year.sepp_window for year in found.years)
        reached = [name for population in ('households', 'added') for name in chain.names(population)
                   if both(facts.plan_facts(chain.priced(population, name).model.plan_inputs))]
        self.assertEqual((checked, paying, reached), (141, 47, []))


class Planted(unittest.TestCase):
    """A forced withdrawal counted twice, or not at all, is named by its part of S12."""

    def fails(self, change: Callable[[identities.Asked, Any], identities.Asked], name: str) -> str:
        """Return the parts of S12 that see a changed first year."""
        found = held(name)
        first = found.model.run(found.model.baseline_returns, audit=True).years[0]
        report = identities.Report()
        identities.check_year(report, name, change(asked(name)[0], first), first, None)
        return ''.join(sorted({line.split(': ')[1] for line in report.first if line.startswith('S12 ')}))

    def test_each_part_sees_its_own_mistake(self) -> None:
        """One changed figure for each part, on the first year of a household that reaches it."""
        def ledger(name: str, amount: float) -> Callable[[identities.Asked, Any], identities.Asked]:
            """Change one figure of the written year."""
            field = BY_NAME[name]

            def changed(question: identities.Asked, row: Any) -> identities.Asked:
                row.audit[field.sheet][field.column] += amount
                return question
            return changed

        def answer(**fields: float) -> Callable[[identities.Asked, Any], identities.Asked]:
            """Change the income the tax was worked out on."""
            return lambda question, row: question._replace(result=replace(question.result, tax=replace(
                question.result.tax, **{key: getattr(question.result.tax, key) + value for key, value in fields.items()})))

        room = 'converts up to a target'
        plain = 'pension pays everything'
        cases: tuple[tuple[str, str, Callable[[identities.Asked, Any], identities.Asked]], ...] = (
            ('a', plain, ledger(FORCED, 1.0)),
            ('b', plain, ledger('projection.taxable_withdrawal', 1.0)),
            ('c', 'converts all it can', ledger(CONVERTED, 1.0)),
            ('d', plain, answer(ordinary_before_ss=37_735.85)),
            ('e', plain, ledger(WITHDRAWN, 1.0)),
            ('f', room, lambda question, row: question._replace(cash=replace(question.cash, headroom=question.cash.headroom - 37_735.85))),
            ('g', plain, ledger('cash_flow.taxable_deposit', 37_735.85)),
        )
        for part, name, change in cases:
            with self.subTest(part=part):
                self.assertIn(part, self.fails(change, name))
        self.assertEqual(self.fails(lambda question, row: question, plain), '')
        self.assertEqual(tuple(part for part, _, _ in cases), PARTS)


class Words(unittest.TestCase):
    """What a person is told, and that the workbook's engine checks the same."""

    def test_the_caption(self) -> None:
        """The head of Annual Detail says that required withdrawals pay spending first."""
        self.assertIn('Required withdrawals pay spending first; only the rest is saved.', chain.now('formulas')['Annual Detail']['B4'][''])

    def test_vba_checks_every_part(self) -> None:
        """The workbook's engine stops on each part by its own name, before it keeps the year."""
        source = (ROOT / 'tools' / 'vba' / 'engine' / 'EngineSettle.bas').read_text(encoding='ascii')
        for part in PARTS:
            self.assertIn(f'"S12{part}"', source)
        self.assertLess(source.index('    CheckForced k,'), source.index('    EngineYear_Commit k,'))

    def test_the_plans_a_reader_may_ask_about(self) -> None:
        """Name the plans that go on with a dead owner's schedule, and those that start at or before the opening age.

        After the first death a plan goes on with the primary's ages, so only an account of the spouse has a dead owner.
        """
        dead: list[str] = []
        begun: list[str] = []
        for population in ('households', 'added'):
            for name in chain.names(population):
                inputs = chain.priced(population, name).model.plan_inputs
                first = facts.rmd_start(inputs).age
                owner = int(inputs.values[97])
                found = facts.plan_facts(inputs)
                dead += [name] if owner == 2 and any(year.survivor and year.rmd_divisor for year in found.years) else []
                begun += [name] if first <= int(inputs.values[7 + owner]) else []
        print(f"\nplans on a dead owner's schedule: {dead}\nplans that start at or before the opening age: {begun}")
        self.assertEqual((dead, begun), (DEAD_OWNER, BEGUN))


DEAD_OWNER: list[str] = []
BEGUN = ['x-tx-single-cohort1950', 'x-tx-single-cohort1953']


class InCalc(written_rows.LedgerInCalc):
    """The same households in the VBA engine, in LibreOffice, and its answer to a miscount."""

    def test_vba_equals_python_on_every_household(self) -> None:
        """Every ledger value is Python's by hex, with the checks of S12 passed in every year."""
        for name in HOUSEHOLDS:
            with self.subTest(household=name):
                inputs = household(1954, 75 if 'by entry' in name else None, **HOUSEHOLDS[name])
                entries = {**start_age.STAGED_ENTRIES, **(start_age.JOINT_ENTRIES if inputs.values[137] == 'Joint' else {})}
                self.compare(f'h7b-{name.replace(" ", "-")}', replace(inputs, values=MappingProxyType({**inputs.values, **entries})), (None,))

    def test_a_miscount_stops_the_year(self) -> None:
        """The engine with one mistake planted ends the run on the part of S12 that sees it, and keeps no result."""
        plain, room = 'pension pays everything', 'converts up to a target'
        cases: tuple[tuple[str, str, str, str, str], ...] = (
            ('a', plain, 'EngineSettle', '    CheckSign k, "S12a"', '    If k = 2 Then forced = forced + 1\n    CheckSign k, "S12a"'),
            ('b', plain, 'EngineSettle', '    If EngineFunding_Posted(1) = 0 Then CheckGap',
             '    If k = 2 Then others = others + 1\n    If EngineFunding_Posted(1) = 0 Then CheckGap'),
            ('c', room, 'EngineSettle', '    CheckSign k, "S12c"', '    If k = 2 Then conversion = conversion + 1000000\n    CheckSign k, "S12c"'),
            ('d', plain, 'EngineQuote', '    beforeSs = ((mF(QF_ORDINARY_INCOME) + traditionalDraw)',
             '    beforeSs = ((mF(QF_ORDINARY_INCOME) + mF(QF_MANDATORY) + traditionalDraw)'),
            ('e', plain, 'EngineSettle', '    available = available + EngineMath_Sum(draws, 1, 3)',
             '    available = available + EngineMath_Sum(draws, 1, 3) + EngineYear_Vector(QF_MANDATORY)'),
            ('f', room, 'EngineYear', '- (mandatory + EngineFacts.mFact(k, FACT_OTHER_INCOME)', '- (mandatory + mandatory + EngineFacts.mFact(k, FACT_OTHER_INCOME)'),
            ('g', plain, 'EngineSettle', '    CheckForced k, contribution + deposit', '    CheckForced k, contribution + deposit + EngineYear_Vector(QF_MANDATORY)'),
        )
        self.assertEqual(tuple(case[0] for case in cases), PARTS)
        clean = parity.loader_sources()
        for part, name, module, old, new in cases:
            with self.subTest(part=part):
                self.assertEqual(clean[module].count(old), 1)
                base = opening.run_household('h7b-planted', household(1954, **HOUSEHOLDS[name]))
                opening.write_supplied(self.folder, base, (None,))
                parity.install_profile(self.profile, {**clean, module: clean[module].replace(old, new)})
                try:
                    result = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run', {parity.FOLDER_VARIABLE: str(self.folder)},
                                              done=self.folder / 'done.txt', started=self.folder / 'started.txt', limit=600)
                finally:
                    parity.install_profile(self.profile, clean)
                self.assertEqual(result.status, 'failed', result)
                self.assertIn(f'S12{part}', result.detail)


class Movement(chain.ChainTests):
    """This unit moves no figure: it adds checks to the workbook's engine and a sentence to Annual Detail.

    Its file also holds what the review of both units changed: the refusal of birth years that overlap or leave a gap
    (``EngineFacts``, ``EngineSheetRead``) and two texts of the start-age notice (``Inputs`` B155 and C155).
    """

    TASK = 'cp5-h7-b'
    EDITS = {
        'formulas': {'Annual Detail': ('B4',), 'Inputs': ('B155', 'C155')},
        'looks': {'Annual Detail': ('sheetData',)},
        'modules': {
            'EngineFacts': ('(order)', 'LastBirthYear', 'WithdrawalStart'),
            'EngineSettle': ('(order)', 'CheckBalance', 'CheckForced'),
            'EngineSheetRead': ('(declarations)', 'CheckStartFigures')},
    }
    UNUSED = start_age.Movement.UNUSED

    def test_chain_is_the_engine_now(self) -> None:
        """(a, b) The base and every unit's moves are, by hex, what this tree gives in every population."""
        self.hold_the_engine()

    def test_no_plan_moves(self) -> None:
        """(c) No result, fact, new field or input of any plan moves."""
        self.hold_the_named_plans()

    def test_unused_inputs_change_no_figure(self) -> None:
        """(f) An input or law block no rule uses yet gives the same figures blank and with a value."""
        self.hold_the_unused_inputs()

    def test_only_the_named_edits(self) -> None:
        """(g) The formulas and VBA procedures that change are those typed here."""
        self.hold_the_named_edits()


if __name__ == '__main__':
    unittest.main()
