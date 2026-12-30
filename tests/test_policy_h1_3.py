"""Task cp5-h1-3: a Social Security amount is for the claim age or for full retirement age, and the plan says which.

The rule: a person states which age their amount is for (rows 148 and 149). An amount at the claim age is paid as it is entered.
One at full retirement age is multiplied by the claim factor of their birth year and claim age, once, before the price index. In a
survivor year each amount has its own factor before the share. An amount without its basis is refused, and so is an amount at full
retirement age when the claim age is reached by the opening year. Nothing is assumed for a blank.

``Rule`` holds that in the Python engine against ``reference/social_security.py`` and the hand figures ``h13.*`` of
``reference/worked_cases.json``. ``Entries`` holds what is refused and by which cell. ``Written`` holds the reader of a saved
workbook, ``Shown`` the printed record, ``InCalc`` the VBA engine and the workbook's checks, and ``Movement`` what moves.
"""
from __future__ import annotations

import json
import re
import unittest
from collections.abc import Mapping, Sequence
from dataclasses import replace
from fractions import Fraction
from pathlib import Path
from types import MappingProxyType
from typing import Any
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

import engine_candidate_workbook
import engine_fixture as fixture
import engine_parity as parity
import engine_year_opening as opening
import input_order
import input_validation
import policy_moves as chain
import python_baseline as baseline
import python_baseline_model
import reader_refusal_census_cases as reader
import reader_refusal_census_live as live
import saved_ledger
import test_policy_c1 as c1
import test_policy_h1_1 as h11
import test_policy_h1_2 as h12
import test_policy_h5b as h5b
import test_written_rows as written_rows
from parity_fields import LEDGER_FIELDS, fields_digest
from policy_reference import LAW, social_security
from risk_engine import facts, ledger, plan_inputs, scenario
from risk_engine.facts import YearFacts
from risk_engine.market import FIXED_STRESSES, PathSpec, path_model, plan_ages
from risk_engine.plan_inputs import PlanInputs, ScenarioError
from workbook_recalc import recalculate

HAND = json.loads((Path(__file__).parent / 'reference' / 'worked_cases.json').read_text(encoding='utf-8'))
AMOUNT, CLAIM, SHARE, THEIRS, THEIR_CLAIM = h12.AMOUNT, h12.CLAIM, h12.SHARE, h12.THEIRS, h12.THEIR_CLAIM
BASIS, THEIR_BASIS = 148, 149
AT_CLAIM, AT_FULL = 1, 2
CLAIMS = range(62, 71)
# What each entry is refused with, typed by hand: rows 21, 23, 25 and 26 of Plan Inputs are the ones a person sees.
STATUS = {BASIS: 'Enter 1 or 2 on Plan Inputs row 25, or leave it blank if there is no benefit.',
          THEIR_BASIS: 'Enter 1 or 2 on Plan Inputs row 26, or leave it blank if there is no benefit.'}
STARTED = {
    BASIS: 'Enter 1 on Plan Inputs row 25, and on row 21 the yearly amount before any is withheld for wages, or at claim age if not '
           'claimed yet. That age is reached by the opening year.',
    THEIR_BASIS: 'Enter 1 on Plan Inputs row 26, and on row 23 the yearly amount before any is withheld for wages, or at claim age if not '
                 'claimed yet. That age is reached by the opening year.'}
CELL = {BASIS: 'Plan Inputs!D25', THEIR_BASIS: 'Plan Inputs!D26'}
ENGINE_SAYS = {
    BASIS: 'Inputs row 148 needs 1 or 2, for a benefit in row 44 at the claim age or at full retirement age.',
    THEIR_BASIS: 'Inputs row 149 needs 1 or 2, for a benefit in row 146 at the claim age or at full retirement age.'}
ENGINE_STARTED = {
    BASIS: 'Inputs row 148 needs 1, and row 44 the yearly amount before anything is withheld for wages, or the amount at the claim age if '
           'it is not claimed yet: the claim age is reached by the opening year.',
    THEIR_BASIS: 'Inputs row 149 needs 1, and row 146 the yearly amount before anything is withheld for wages, or the amount at the claim '
                 'age if it is not claimed yet: the claim age is reached by the opening year.'}
FACTORS = ('The claim factors in Tax_Tables!B476:B484 must be numbers above 0, and the full retirement ages in Tax_Tables!B485:B488 '
           'at most 12 months below the last of them.')
BLANK: tuple[Any, ...] = (None, '')
WRONG: tuple[Any, ...] = (0, 3, 1.5, -1, '1', 'at 67', True)
ERROR = '#N/A'


def single(age: int = 56, claim: int = 67, amount: float = 40_000, basis: Any = AT_FULL, **changes: Any) -> PlanInputs:
    """Return a retired Single of this age in 2026 with an amount on a basis, and prices that stand still unless ``r14`` says more."""
    return h5b.changed(h12.single(age, claim, amount, **changes), {BASIS: basis})


def couple(ages: tuple[int, int] = (56, 56), claims: tuple[int, int] = (62, 70), amounts: tuple[Any, Any] = (30_000, 10_000),
           bases: tuple[Any, Any] = (AT_FULL, AT_FULL), **changes: Any) -> PlanInputs:
    """Return a retired couple of these ages in 2026 with an amount each on a basis each."""
    return h5b.changed(h12.couple(ages, claims, amounts, **changes), {BASIS: bases[0], THEIR_BASIS: bases[1]})


def reference(values: Mapping[int, Any], found: Sequence[YearFacts]) -> list[tuple[float, float]]:
    """Return each year's two benefits by the reference, on the prices of those years."""
    prices, first = [Fraction(1), *(Fraction(year.cpi) for year in found)], int(values[130])
    joint, result = values[137] == 'Joint', []
    rows = ((AMOUNT, CLAIM, BASIS, 8), (THEIRS, THEIR_CLAIM, THEIR_BASIS, 9)) if joint else ((AMOUNT, CLAIM, BASIS, 8),)
    amounts = [social_security.yearly_amount(LAW, Fraction(values[amount]), values[basis], first - int(values[age]), int(values[claim]),
                                             int(values[age])) for amount, claim, basis, age in rows]
    for step, year in enumerate(found, 1):
        yours = social_security.price_index(prices, int(values[CLAIM]), int(values[8]), step)
        if year.survivor:
            result.append((float(social_security.survivor_amount(Fraction(values[SHARE]), amounts[0], amounts[1]) * yours), 0.0))
        else:
            theirs = amounts[1] * social_security.price_index(prices, int(values[THEIR_CLAIM]), int(values[9]), step) if joint else 0
            result.append((float(amounts[0] * yours), float(theirs)))
    return result


def off(held: PlanInputs, path: Sequence[float] | None = None) -> list[str]:
    """List each year whose benefits are not the reference's, or whose household figure is not their sum."""
    found = h12.years(held, path)
    wrong = [f'{year.year}: {year.benefit_by_owner} for {expected}' for year, expected in zip(found, reference(held.values, found), strict=True)
             if any(abs(one - other) > 1e-12 * max(1.0, other) for one, other in zip(year.benefit_by_owner, expected, strict=True))]
    return wrong + [f'{year.year}: the sum' for year in found if year.social_security != sum(year.benefit_by_owner)]


def first_benefit(held: PlanInputs, person: int = 0) -> float:
    """Return the first benefit a person is paid."""
    return next(year.benefit_by_owner[person] for year in h12.years(held) if year.benefit_by_owner[person])


class Rule(unittest.TestCase):
    """The rule in the Python engine."""

    def test_factors_62_to_70(self) -> None:
        """For births from 1960 on, 40,000 at full retirement age is the hand figure at each claim age, for either person, by hex."""
        for claim in CLAIMS:
            with self.subTest(claim=claim):
                expected = 40_000 * (float(HAND[f'h13.numerator_{claim}']) / 3_600)
                self.assertEqual(first_benefit(single(claim=claim)).hex(), expected.hex())
                self.assertEqual(first_benefit(couple(claims=(70, claim), amounts=(0, 40_000)), 1).hex(), expected.hex())
        for claim in (62, 67, 70):
            with self.subTest(hand=claim):
                self.assertEqual(first_benefit(single(claim=claim)), float(HAND[f'h13.40000_claim_{claim}']))

    def test_the_claim_at_67_is_the_amount_on_either_basis(self) -> None:
        """At 67 the factor is 1, so both bases give the entered amount by hex, and basis 1 gives it at every claim age."""
        self.assertEqual(facts.plan_facts(single(r14=0.0251)), facts.plan_facts(single(basis=AT_CLAIM, r14=0.0251)))
        for claim in CLAIMS:
            with self.subTest(claim=claim):
                self.assertEqual(first_benefit(single(claim=claim, basis=AT_CLAIM)).hex(), float(HAND['h13.basis_1']).hex())

    def test_born_1957(self) -> None:
        """A person born in 1957, 1958 or 1959 has an earlier full retirement age, and more for waiting to 70."""
        for birth in (1957, 1958, 1959):
            with self.subTest(birth=birth):
                self.assertEqual(first_benefit(single(2026 - birth, 70, 1)), float(Fraction(HAND[f'h13.born_{birth}_claim_70'])))
                self.assertEqual(first_benefit(couple((56, 2026 - birth), (70, 70), (0, 1)), 1),
                                 float(Fraction(HAND[f'h13.born_{birth}_claim_70'])))

    def test_every_birth_year_and_claim_age(self) -> None:
        """Every opening age and claim age either has a factor, the reference's, or is refused. No birth before 1957 needs one."""
        earliest = []
        for year in (2026, 2027, 2031):
            for age in range(40, 90):
                for claim in CLAIMS:
                    held = single(age, claim, 1, r53=max(age, claim) + 1)
                    held = h5b.changed(held, {130: year, 8: age})
                    with self.subTest(year=year, age=age, claim=claim):
                        if age >= claim:
                            self.assertEqual(h11.refusal(held), ENGINE_STARTED[BASIS])
                            continue
                        earliest.append(year - age)
                        self.assertEqual(first_benefit(held), float(social_security.factor(LAW, year - age, claim)))
        self.assertEqual(min(earliest), 1957)

    def test_the_factor_comes_before_the_index(self) -> None:
        """The benefit is the amount times its factor, times the index: in that order, by hex, and the factor applies once."""
        for claim, person in ((62, 0), (70, 1)):
            held = couple(claims=(62, 70), amounts=(24_000.37, 9_999.99), r14=0.0251)
            amount, numerator = (24_000.37, 9_999.99)[person], float(HAND[f'h13.numerator_{claim}'])
            for year in h12.years(held):
                if year.age >= claim:
                    with self.subTest(person=person, year=year.year):
                        self.assertEqual(year.benefit_by_owner[person].hex(), (amount * (numerator / 3_600) * year.cpi).hex())

    def test_every_pair_of_claims_and_bases(self) -> None:
        """On rising, falling and changing prices each pair of claims, bases and deaths is the reference's in every year."""
        paths = None, tuple(0.03 * (-1) ** step for step in range(16)), (-0.02,) * 16
        for claims in ((62, 62), (62, 70), (70, 62), (66, 68)):
            for bases in ((1, 2), (2, 1), (2, 2)):
                for alive in (h12.NEVER, 61, 65, 69):
                    held = couple((60, 59), claims, (24_000.37, 9_999.99), bases, alive=alive, share=0.55, r14=0.0251, r53=76)
                    for number, path in enumerate(paths):
                        with self.subTest(claims=claims, bases=bases, alive=alive, path=number):
                            self.assertEqual(off(held, path), [])

    def test_survivor(self) -> None:
        """A survivor has the share of both amounts, each with its own factor: 0.6 of 21,000 and 12,400 is 20,040."""
        found = {year.age: year for year in h12.years(couple(alive=65))}
        self.assertEqual((found[65].benefit_by_owner, found[66].benefit_by_owner), ((21_000, 0), (float(HAND['h13.survivor']), 0)))
        # The spouse had not claimed when they died. Their own claim age still says what their amount is.
        for theirs, amount in ((62, 7_000), (67, 10_000), (70, 12_400)):
            with self.subTest(theirs=theirs):
                self.assertAlmostEqual(h12.years(couple(claims=(62, theirs), alive=61))[-1].social_security, 0.6 * (21_000 + amount), delta=1e-9)
        # One amount at the claim age and one at full retirement age.
        self.assertAlmostEqual(h12.years(couple(bases=(1, 2), alive=65))[-1].social_security, 0.6 * (30_000 + 12_400), delta=1e-9)

    def test_before_the_claim_is_a_whole_zero(self) -> None:
        """Before the claim the benefit is the integer 0 on either basis, as the digests of stored plans hold it."""
        for bases in ((1, 1), (2, 2)):
            first = h12.years(couple(bases=bases))[0]
            self.assertEqual([(type(part), part) for part in first.benefit_by_owner], [(int, 0)] * 2)

    def test_blank_basis_refused(self) -> None:
        """An amount with no basis stops the plan before any year is built, for either person, alive or not at the claim. With no amount it does not."""
        self.assertEqual((HAND['h13.blank_basis'], HAND['h13.blank_basis_no_amount']), ('refused', 'accepted'))
        self.assertEqual(h11.refusal(single(basis=None)), ENGINE_SAYS[BASIS])
        self.assertEqual(h11.refusal(single(basis=None, r53=60)), ENGINE_SAYS[BASIS])
        self.assertEqual(h11.refusal(couple(bases=(None, None))), ENGINE_SAYS[BASIS])
        for alive in (h12.NEVER, 57):
            self.assertEqual(h11.refusal(couple(bases=(1, None), alive=alive)), ENGINE_SAYS[THEIR_BASIS])
        for held in (single(amount=0, basis=None), couple(amounts=(0, 10_000), bases=(None, 2)), couple(amounts=(30_000, 0), bases=(2, None)),
                     couple(amounts=(0, 0), bases=(None, None))):
            self.assertEqual(h11.refusal(held), '')
        with self.assertRaisesRegex(ValueError, ENGINE_SAYS[BASIS]):
            h12.years(single(basis=None), (0.02,) * 24)

    def test_another_basis_refused(self) -> None:
        """A number but 1 or 2, or anything but a number, is refused whatever the amount is."""
        for amount in (0, 40_000):
            for value in (0, 3, 1.5, float('nan')):
                with self.subTest(amount=amount, value=value):
                    self.assertEqual(h11.refusal(single(amount=amount, basis=value)), ENGINE_SAYS[BASIS])
                    self.assertEqual(h11.refusal(couple(amounts=(0, amount), bases=(None, value))), ENGINE_SAYS[THEIR_BASIS])
            for value in ('1', '', True):
                with self.subTest(amount=amount, value=value):
                    self.assertEqual(h11.refusal(single(amount=amount, basis=value)), 'Inputs row 148 needs a number.')
                    self.assertEqual(h11.refusal(couple(amounts=(0, amount), bases=(None, value))), 'Inputs row 149 needs a number.')

    def test_in_payment_refused(self) -> None:
        """An amount at full retirement age is refused from the claim age itself on. Basis 1 is not.

        The last two may have nothing paid yet: born 1953 and told to enter 70, and born 1960 with a claim later in 2026.
        """
        self.assertEqual(HAND['h13.basis_2_in_payment'], 'refused')
        for age, claim in ((62, 62), (66, 62), (70, 70), (80, 70), (73, 70), (66, 66)):
            with self.subTest(age=age, claim=claim):
                self.assertEqual(h11.refusal(single(age, claim, r53=age + 5)), ENGINE_STARTED[BASIS])
                self.assertEqual(h11.refusal(couple((56, age), (62, claim), bases=(2, 2))), ENGINE_STARTED[THEIR_BASIS])
                self.assertEqual(h11.refusal(single(age, claim, basis=1, r53=age + 5)), '')
                self.assertEqual(h11.refusal(single(age, claim, amount=0, r53=age + 5)), '')
        self.assertEqual(h11.refusal(single(61, 62)), '')

    def test_no_amount_no_basis(self) -> None:
        """With an amount of 0 the basis moves nothing, in payment or not."""
        for age in (56, 68):
            plans = [facts.plan_facts(single(age, amount=0, basis=basis)) for basis in (None, 1, 2)]
            self.assertEqual(plans[1:], plans[:1] * 2)

    def test_single_ignores_the_spouse_row(self) -> None:
        """What row 149 holds changes nothing in a Single plan, with an amount in the spouse's row too."""
        plain = facts.plan_facts(single(r14=0.02))
        for value in (None, 1, 2, 0, 3, 'x', True):
            for amount in (0, 9_000):
                with self.subTest(value=value, amount=amount):
                    self.assertEqual(facts.plan_facts(h5b.changed(single(r14=0.02), {THEIR_BASIS: value, THEIRS: amount})), plain)

    def test_a_figure_that_cannot_be_used_is_refused(self) -> None:
        """A blank, a 0 or a retirement age out of order stops a plan that needs a factor, and no other plan."""
        def with_law(held: PlanInputs, place: str, value: Any) -> PlanInputs:
            """Put a figure in the law block of a plan."""
            return replace(held, sources=MappingProxyType({**held.sources, place: value}))

        for place, value, said in (('B476', None, 'Tax_Tables!B476 needs a number.'), ('B488', None, 'Tax_Tables!B488 needs a number.'),
                                   ('B484', 0, FACTORS), ('B480', -1, FACTORS), ('B485', 791, FACTORS), ('B486', 805, FACTORS), ('B488', 0, FACTORS)):
            with self.subTest(place=place, value=value):
                self.assertEqual(h11.refusal(with_law(single(), place, value)), said)
                self.assertEqual(h11.refusal(with_law(couple(bases=(1, 2)), place, value)), said)
                plain = couple(bases=(1, 1))
                self.assertEqual(facts.plan_facts(with_law(plain, place, value)), facts.plan_facts(plain))
        self.assertEqual(first_benefit(with_law(single(), 'B481', 3_240)), 36_000)

    def test_either_basis_gives_one_plan(self) -> None:
        """An amount at full retirement age gives, by hex, every result of the benefit it comes to: in the base plan and in each stress."""
        compared = 0
        for name in ('x-or-joint-o2-conv', 'x-ks-joint-survivor-health', 'x-mo-joint-survivor-sales', 'ca-joint'):
            base = h5b.changed(python_baseline_model.inputs(baseline.read(name)), {CLAIM: 62, THEIR_CLAIM: 62, AMOUNT: 40_000, THEIRS: 20_000})
            if min(base.values[8], base.values[9]) >= 62:
                continue
            open_ = [base.values[age] < 62 for age in (8, 9)]
            entered = h5b.changed(base, {BASIS: 2 if open_[0] else 1, THEIR_BASIS: 2 if open_[1] else 1})
            paid = h5b.changed(base, {AMOUNT: 28_000 if open_[0] else 40_000, THEIRS: 14_000 if open_[1] else 20_000})
            with self.subTest(plan=name):
                self.assertEqual(*(chain.price(c1.model(held)).view.values for held in (entered, paid)))
                ages = plan_ages(base, base.values[53])
                for stress in FIXED_STRESSES:
                    tapes = tuple((0.01, 0.02, 0.03, 0.02) for _ in ages), (0.021,) * len(ages)
                    spec = PathSpec(stress.code, *tapes, base.values[53], stress.medical_floor, False)
                    self.assertEqual(*(repr(path_model(held, spec).run(tapes[0], audit=False)) for held in (entered, paid)))
                    compared += 1
        self.assertGreaterEqual(compared, 2 * len(FIXED_STRESSES))


# States in which each row moves money, for the person whose row it is.
STATES: Mapping[str, tuple[int, Mapping[int, Any]]] = {
    'single': (BASIS, h5b.PERSON), 'joint': (BASIS, h5b.PAIR), 'survivor': (BASIS, {**h5b.PAIR, 54: 70}),
    'single, by person': (BASIS, {**h5b.PERSON, 101: 1, 102: 3, 104: 65, 106: 0, 108: 0}),
    'the spouse': (THEIR_BASIS, {**h5b.PAIR, THEIRS: 9_000}), 'the spouse, a survivor': (THEIR_BASIS, {**h5b.PAIR, THEIRS: 9_000, 54: 67}),
    'the spouse alone': (THEIR_BASIS, {**h5b.PAIR, AMOUNT: 0, BASIS: None, THEIRS: 9_000})}
AMOUNTS = {BASIS: AMOUNT, THEIR_BASIS: THEIRS}


def entry_cases() -> list[tuple[dict[int, Any], str]]:
    """Return entries of the two rows and what is said of each: nothing for one that is accepted."""
    found: list[tuple[dict[int, Any], str]] = []
    for row, state in STATES.values():
        found += [({**state, row: value}, f'{CELL[row]}: {STATUS[row]}') for value in (*BLANK, *WRONG)]
        found += [({**state, row: value}, '') for value in (AT_CLAIM, AT_FULL)]
        none = {**state, AMOUNTS[row]: 0}
        found += [({**none, row: value}, f'{CELL[row]}: {STATUS[row]}') for value in WRONG]
        found += [({**none, row: value}, '') for value in (*BLANK, AT_CLAIM, AT_FULL)]
        # Both people of these plans are born in 1960, so they are 66 in 2026. A claim at 66 is reached, paid yet or not. One at 67 is not.
        claim = {BASIS: CLAIM, THEIR_BASIS: THEIR_CLAIM}[row]
        found += [({**state, claim: age, row: AT_FULL}, f'{CELL[row]}: {STARTED[row]}') for age in (62, 66)]
        found += [({**state, claim: 62, row: AT_CLAIM}, ''), ({**none, claim: 62, row: AT_FULL}, '')]
    # Born in 1953 and not claimed yet: the claim age row asks for 70.
    found += [({**h5b.PERSON, 8: 1953, CLAIM: 70, BASIS: AT_FULL}, f'{CELL[BASIS]}: {STARTED[BASIS]}'),
              ({**h5b.PAIR, THEIRS: 9_000, 9: 1953, THEIR_CLAIM: 70, THEIR_BASIS: AT_FULL}, f'{CELL[THEIR_BASIS]}: {STARTED[THEIR_BASIS]}')]
    # A Single plan looks at no spouse row, whatever it holds.
    found += [({**h5b.PERSON, THEIRS: 9_000, THEIR_CLAIM: 62, THEIR_BASIS: value}, '') for value in (*BLANK, *WRONG, AT_FULL)]
    # The rows are looked at in their order: the primary's first, and the amount and claim age of the spouse before their basis.
    found.append(({**h5b.PAIR, THEIRS: 9_000, BASIS: None, THEIR_BASIS: None}, f'{CELL[BASIS]}: {STATUS[BASIS]}'))
    return found


class Entries(unittest.TestCase):
    """What is said of the two rows on Plan Inputs."""

    def test_each_entry_is_refused_by_its_cell(self) -> None:
        """In every state in which a row moves money, a blank, a text, TRUE and a wrong number are refused by the cell a person sees."""
        self.assertEqual([input_order.ROWS[row] for row in (AMOUNT, THEIRS, BASIS, THEIR_BASIS)], [21, 23, 25, 26])
        for number, (case, reason) in enumerate(entry_cases()):
            with self.subTest(case=number, entries=case):
                self.assertEqual(h5b.said(case), reason)

    def test_an_error_is_refused_by_its_cell(self) -> None:
        """An error in either cell stops the plan by that cell, and in a Single plan the spouse's cell is not looked at."""
        class ErrorEntry(plan_inputs._Entry):
            """An entered cell whose text #N/A is the error Excel holds, not the word."""

            def __init__(self, value: Any) -> None:
                """Give an error its own type, as the file of a workbook does."""
                super().__init__(value)
                if value == ERROR:
                    self.data_type = 'e'

        with patch.object(plan_inputs, '_Entry', ErrorEntry):
            for row, state in STATES.values():
                self.assertEqual(h5b.said({**state, row: ERROR}), f'{CELL[row]}: formula error or expected a literal value.')
            self.assertEqual(h5b.said({**h5b.PERSON, THEIR_BASIS: ERROR}), '')

    def test_the_entry_is_kept(self) -> None:
        """Each basis is read as entered, a blank stays a blank, and the two bases have two digests."""
        found = {basis: h5b.entered({**h5b.PERSON, BASIS: basis}) for basis in (1, 2)}
        self.assertEqual([held.values[BASIS] for held in found.values()], [1, 2])
        self.assertNotEqual(found[1].digest, found[2].digest)
        self.assertIsNone(h5b.entered({**h5b.PERSON, AMOUNT: 0, BASIS: None}).values[BASIS])

    def test_only_the_selected_scenario_is_checked(self) -> None:
        """A blank in another scenario stops nothing until that scenario is chosen, and is then named by its own column."""
        cell = h5b.gate.entry_cell(BASIS, 2)
        assert cell is not None
        self.assertEqual(cell, ('Plan Inputs', 'E25'))
        h5b.gate.read_example(h5b.gate.authored(), '1', {cell: None})
        with self.assertRaisesRegex(ValueError, r'^Plan Inputs!E25: Enter 1 or 2 on Plan Inputs row 25'):
            h5b.gate.read_example(h5b.gate.authored(), '2', {cell: None})

    def test_the_example_states_its_basis(self) -> None:
        """The example of the build has one benefit, at the claim age. Its spouse has none, and no basis is filled in for one."""
        literals = chain.now('literals')[input_order.SHEET]
        self.assertEqual([literals[f'{column}25'][''] for column in 'DEF'], ['1'] * 3)
        self.assertEqual({literals.get(f'{column}26', {}).get('', '') for column in 'DEF'} - {'', '""'}, set())

    def test_the_status_of_the_workbook_has_the_words(self) -> None:
        """The checks of Inputs hold both messages of each row, each short enough for Excel, and the entry rule asks the same."""
        build = chain.now('formulas')['Inputs']
        for row in (BASIS, THEIR_BASIS):
            with self.subTest(row=row):
                for text in (STATUS[row], STARTED[row]):
                    self.assertIn(f'"{text}"', build[f'I{row}'][''])
                    self.assertLessEqual(len(text), 255)
                staged = next(item for item in input_order.STAGED if item.row == row)
                self.assertEqual(input_validation.staged_rule(staged, 'D25')[5], 'Enter 1 or 2, or leave it blank if there is no benefit.')

    def test_the_rows_say_what_to_enter(self) -> None:
        """The notes ask for the amount before the next January increase and for its age, and no row says that it is not used."""
        literals = chain.now('literals')[input_order.SHEET]
        for row, none in ((21, 'No benefit: 0.'), (23, 'None: 0.')):
            for text in ('before the next January increase', 'which age it is for', none):
                self.assertIn(text, literals[f'G{row}'][''])
        for row in (25, 26):
            for text in ('1 = the amount at the claim age', '2 = the amount at full retirement age', 'If benefits have started: 1.'):
                self.assertIn(text, literals[f'G{row}'][''])
            self.assertNotIn(f'H{row}', literals)
        self.assertEqual([entry.row for entry in input_order.STAGED if not entry.used], [])

    def test_a_v170_workbook_has_no_basis(self) -> None:
        """The product reads a workbook of the older layout with a blank basis, and the engine then refuses its benefit. The test side says 1."""
        held = replace(plan_inputs.load_plan_inputs(baseline.published_workbook()), sources=saved_ledger.LAW_FIGURES)
        self.assertEqual([held.values[row] for row in (BASIS, THEIR_BASIS)], [None, None])
        self.assertEqual(h11.refusal(held), ENGINE_SAYS[BASIS])
        self.assertEqual([saved_ledger.for_this_release(held).values[row] for row in (BASIS, THEIR_BASIS)], [1, 1])


class Written(unittest.TestCase):
    """The reader of a saved workbook."""

    def test_a_saved_plan_with_a_factor_is_read(self) -> None:
        """The reader accepts each year of two amounts at full retirement age, a survivor's too, and refuses the amounts as entered."""
        held = couple((60, 60), (62, 66), alive=73, r14=0.02)
        found, rows = chain.price(c1.model(held)), facts.entry_rows(held)
        sheets = {sheet: {column for name, _, column in found.view.values if name == sheet}
                  for sheet in ('Projection', 'Cash_Flow', 'Healthcare', 'Roth_Access', 'Checks')}

        def check(year: int, changes: Mapping[str, float]) -> None:
            """Work the first cells of one saved year out again, with some cells of its projection replaced."""
            row = ledger.FIRST_ROW + year - found.opening
            cells = [{column: found.view.values[sheet, row, column] for column in columns} for sheet, columns in sheets.items()]
            cells[0] |= changes
            lookback = {column: found.view.values['Projection', row - 2, column] for column in ('AK', 'AG')} if year > found.opening + 2 else None
            scenario._validate_year(row, *cells, held.values, held.one_offs, held.conventions.real_wage_growth, lookback_projection=lookback,
                                    computed=rows[year - found.opening - 1])

        for year in c1.years(found):
            with self.subTest(year=year):
                check(year, {})
                paid = found.ledger(h12.BENEFIT, year)
                with self.assertRaisesRegex(ScenarioError, r'saved calculation differs'):
                    check(year, {'N': paid / 0.7 if paid else 1.0})

    def test_a_figure_that_cannot_be_used_is_an_error_of_the_workbook(self) -> None:
        """The reader of a saved workbook names the figure of the law block that stops its plan."""
        held = single()
        with self.assertRaisesRegex(ScenarioError, r'^Tax_Tables!B476 needs a number'):
            facts.entry_rows(replace(held, sources=MappingProxyType({**held.sources, 'B476': None})))


class Shown(unittest.TestCase):
    """What the workbook prints of an amount at full retirement age."""

    def test_the_printed_record_says_which_age(self) -> None:
        """The label of each person's amount says when it is the one at full retirement age."""
        formulas = chain.now('formulas')['Summary']
        self.assertEqual(formulas['B145'][''], 'IF(COUNTIF(Inputs!B148,2)=1,"Your full retirement benefit","Your annual Social Security")')
        self.assertIn('COUNTIF(Inputs!B149,2)=1,"Spouse’s full retirement benefit","Spouse’s Social Security")', formulas['B181'][''])
        self.assertIn('", from age "', formulas['E181'][''])


def cases() -> dict[str, PlanInputs]:
    """Return the plans both engines price: each claim age, each birth year of the table, couples on every pair of bases, and survivors."""
    recorded = {name: python_baseline_model.inputs(baseline.read(name)) for name in ('ca-single', 'texas-example')}
    return {
        **{f'h13-claim-{claim}': single(claim=claim, amount=24_000.37, r14=0.0251) for claim in CLAIMS},
        **{f'h13-born-{born}': single(2026 - born, claim, r14=0.02) for born, claim in ((1957, 70), (1958, 69), (1959, 68), (1960, 67))},
        **{f'h13-bases-{one}-{two}': couple(bases=(one, two), r14=0.0196) for one in (1, 2) for two in (1, 2)},
        'h13-survivor': couple(alive=65), 'h13-survivor-before-claim': couple(claims=(70, 62), alive=61, share=0.55, r14=0.03),
        'h13-prices-fall': couple((61, 60), (62, 63), r14=-0.03), 'h13-no-amount': couple(amounts=(0, 18_000.01), bases=(None, 2)),
        'h13-in-payment': couple((68, 60), (66, 63), bases=(1, 2), r14=0.02),
        'h13-single': h5b.changed(single(), {THEIRS: 50_000, THEIR_BASIS: 3}),
        **{f'h13-{name}': h5b.changed(held, {CLAIM: 70, BASIS: 2} if held.values[8] < 70 else {}) for name, held in recorded.items()},
    }


def probes() -> list[reader.Probe]:
    """Return the entries the workbook itself must refuse on the example, and those it must take."""
    joint = {'D137': 'Joint', 'D54': 90, f'D{THEIRS}': 9_000, f'D{THEIR_BASIS}': 1}
    found = [reader.plan(f'basis-{value}', {f'D{BASIS}': value}, f'{CELL[BASIS]}: {STATUS[BASIS]}', STATUS[BASIS])
             for value in (None, 0, 3, 1.5, 'x', '1')]
    found += [reader.plan(f'spouse-{value}', {**joint, f'D{THEIR_BASIS}': value}, f'{CELL[THEIR_BASIS]}: {STATUS[THEIR_BASIS]}', STATUS[THEIR_BASIS])
              for value in (None, 0, 3, 1.5, 'x', '1')]
    found += [reader.plan('started', {'D8': 62, f'D{CLAIM}': 62, f'D{BASIS}': 2}, f'{CELL[BASIS]}: {STARTED[BASIS]}', STARTED[BASIS]),
              reader.plan('spouse-started', {**joint, 'D9': 66, f'D{THEIR_CLAIM}': 62, f'D{THEIR_BASIS}': 2},
                          f'{CELL[THEIR_BASIS]}: {STARTED[THEIR_BASIS]}', STARTED[THEIR_BASIS]),
              reader.plan('full-retirement-age', {f'D{BASIS}': 2, f'D{CLAIM}': 62}, reader.VALID, reader.VALID),
              reader.plan('both', {**joint, f'D{BASIS}': 2, f'D{THEIR_BASIS}': 2}, reader.VALID, reader.VALID),
              reader.plan('no-benefit', {f'D{AMOUNT}': 0, f'D{BASIS}': None}, reader.VALID, reader.VALID),
              reader.plan('single', {'D137': 'Single', 'D11': 1, f'D{THEIRS}': 9_000, f'D{THEIR_BASIS}': 'x'}, reader.VALID, reader.VALID)]
    return found


class InCalc(written_rows.LedgerInCalc):
    """The rule in the VBA engine, and the checks and the printed record of the workbook, in LibreOffice."""

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every ledger value of each case is Python's by hex, with the unused rows filled in."""
        for name, held in cases().items():
            joint = {row: value for row, value in c1.JOINT_ENTRIES.items() if row not in (THEIRS, THEIR_CLAIM)} if held.values[137] == 'Joint' else {}
            with self.subTest(name=name):
                self.compare(name, h5b.changed(held, {**c1.STAGED_ENTRIES, **joint}), (None,))

    def test_the_engine_refuses_what_python_refuses(self) -> None:
        """VBA stops on a missing or wrong basis, a claim age that is reached and a figure it cannot use, in Python's words, and writes no ledger."""
        right = couple()
        base = opening.run_household('h13-refused', right)
        wrong_law = replace(right, sources=MappingProxyType({**right.sources, 'B484': 0.0}))
        told = [(h5b.changed(right, {row: value}), ENGINE_SAYS[row]) for row in (BASIS, THEIR_BASIS) for value in (None, 0.0, 3.0, 1.5)]
        told += [(h5b.changed(right, {8: 62}), ENGINE_STARTED[BASIS]), (h5b.changed(right, {9: 70}), ENGINE_STARTED[THEIR_BASIS]), (wrong_law, FACTORS)]
        for number, (held, reason) in enumerate(told):
            with self.subTest(number=number, reason=reason):
                self.assertEqual(h11.refusal(held), reason)
                opening.write_supplied(self.folder, replace(base, inputs=held), (None,))
                fixture.write_manifest(self.folder, fixture.Manifest(
                    'ledger', fields_digest(LEDGER_FIELDS), {'households': 1, 'years': len(base.opened)}))
                for answer in ('actual_ledger.txt', 'answered.txt'):
                    (self.folder / answer).unlink(missing_ok=True)
                result = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run', {parity.FOLDER_VARIABLE: str(self.folder)},
                                          done=self.folder / 'done.txt', started=self.folder / 'started.txt', limit=600)
                self.assertEqual(result.status, 'failed', result)
                self.assertIn(reason, result.detail)
                self.assertFalse((self.folder / 'actual_ledger.txt').exists())

    def test_the_sheet_reader_refuses_what_is_no_number(self) -> None:
        """The VBA reader names an error, a text or TRUE by its row in every state, keeps a blank, and passes over a spouse's row in a Single plan."""
        told = [({**state, row: value}, said.format(row)) for row, state in STATES.values() for value, said in (
            ('at 67', 'Expected a number at Inputs!B{}'), ('1', 'Expected a number at Inputs!B{}'), (True, 'Expected a number at Inputs!B{}'),
            (ERROR, 'Calculation error at Inputs!B{}'), (None, ''), (1, ''), (2, ''))]
        told += [({**h5b.PERSON, THEIR_BASIS: value}, '') for value in ('at 67', True, ERROR, None, 3)]
        plain = h5b.literal
        for scenario_number in (1, 3):
            with (self.subTest(scenario=scenario_number),
                  patch.object(h5b, 'literal', lambda value: 'CVErr(2042)' if value == ERROR else plain(value))):
                self.exercise_reader('ExerciseReturns', h5b.reader_source(), h5b.reader_probe(told, scenario_number))

    def test_the_workbook_refuses_and_keeps_the_last_result(self) -> None:
        """The checks of the workbook refuse each entry by its row, and nothing is written over the last result."""
        live.exercise(engine_candidate_workbook.candidate(), self.folder.parent / 'refused', cases=probes())

    def test_the_checks_agree_with_the_reader(self) -> None:
        """The two checks of Inputs say of every entry what the reader says of it, and an error in any cell they read gives no error."""
        assert parity.SOFFICE is not None
        # LibreOffice counts a logical value as a number and Excel does not, so TRUE says nothing here. Both readers refuse it.
        build, book, wanted = chain.now('formulas')['Inputs'], Workbook(), []
        sheet = book.create_sheet('Checks')
        # The reader stops at the first row, and each check speaks for its own, so the spouse's is asked with the primary's put right.
        told = [(row, {**dict(h5b.entered(h5b.PAIR if case[137] == 'Joint' else h5b.PERSON).values), **case,
                       **{person: 2026 - case[person] for person in (8, 9) if case.get(person, 0) > 125}},
                 h5b.said(case if row == BASIS else {**case, BASIS: AT_CLAIM}))
                for case, _ in entry_cases() if not any(isinstance(value, bool) for value in case.values()) for row in (BASIS, THEIR_BASIS)]
        broken = ({row: '=NA()'} for row in (AMOUNT, CLAIM, 8, THEIRS, THEIR_CLAIM, 9, 137))
        told += [(row, {**dict(h5b.entered(h5b.PAIR).values), THEIRS: 9_000, BASIS: 2, THEIR_BASIS: 2, **cells}, '') for cells in broken
                 for row in (BASIS, THEIR_BASIS)]
        rows = (8, 9, AMOUNT, CLAIM, 137, THEIRS, THEIR_CLAIM, BASIS, THEIR_BASIS)
        for number, (row, values, said) in enumerate(told, 1):
            formula = build[f'I{row}']['']
            for place, source in enumerate(rows, 1):
                cell = sheet.cell(number, place, '=""' if values[source] in (None, '') else values[source])
                formula = re.sub(rf'\bB{source}\b(?=(?:[^"]*"[^"]*")*[^"]*$)', cell.coordinate, formula)
            sheet.cell(number, len(rows) + 1, f'={formula}')
            wanted.append(said.split(': ', 1)[1] if said.startswith(CELL[row]) else 'OK')
        source, target = self.folder.parent / 'basis.xlsx', self.folder.parent / 'calculated-basis'
        book.save(source)
        target.mkdir()
        found = load_workbook(recalculate(source, target, self.folder.parent / 'basis-profile', parity.SOFFICE, 120), data_only=True)['Checks']
        for number, ((row, values, _), text) in enumerate(zip(told, wanted, strict=True), 1):
            with self.subTest(row=row, entries={key: values[key] for key in rows}):
                self.assertEqual(found.cell(number, len(rows) + 1).value, text)


READINGS = ('1', '2', '3', '2 on detailed healthcare')


class Movement(chain.ChainTests):
    """What the unit moves: no figure of any plan, as every recorded amount is one at the claim age."""

    TASK = 'cp5-h1-3'
    # The example says that its one benefit is at the claim age.
    INPUTS = dict.fromkeys(READINGS, ('inputs.values.148',))
    EDITS: Mapping[str, Mapping[str, tuple[str, ...]]] = {
        'formulas': {'Inputs': ('I148', 'I149'), 'Summary': ('B145', 'B181', 'E181')},
        'literals': {
            'Inputs': ('G146', 'G148', 'G149', 'G44'),
            'Plan Inputs': ('D25', 'E25', 'F25', 'G21', 'G23', 'G25', 'G26', 'H25', 'H26'),
            'Summary': ('B145',), 'Tax_Tables': ('B474',)},
        'modules': {
            'EngineFacts': ('(declarations)', '(order)', 'BenefitCells', 'Calendar', 'ClaimFactor', 'QuoteBenefit'),
            'EngineSocialSecurity': ('(declarations)',)}}
    UNUSED = tuple(name for name in h12.Movement.UNUSED
                   if name not in ('primary_benefit_basis', 'spouse_benefit_basis', 'social_security_claim_factors'))

    def test_chain_is_the_engine_now(self) -> None:
        """(a, b) The base and every unit's moves are, by hex, what this tree gives in every population."""
        self.hold_the_engine()

    def test_only_the_named_plans_move(self) -> None:
        """(c) No plan moves."""
        self.hold_the_named_plans()

    def test_unused_inputs_change_no_figure(self) -> None:
        """(f) An input or law block no rule uses yet gives the same figures blank and with a value."""
        self.hold_the_unused_inputs()

    def test_only_the_named_edits(self) -> None:
        """(g) The cells and VBA procedures that change are those typed here."""
        self.hold_the_named_edits()

    def test_the_example_keeps_every_result(self) -> None:
        """No scenario of the example moves, in its base plan or in its market trials, and no recorded plan or price path does."""
        moved = self._moved()
        for name in READINGS:
            entry = moved['readings'][name]
            with self.subTest(reading=name):
                self.assertEqual(entry['status'], 'words')
                self.assertEqual({field for field in entry['fields'] if not field.startswith('inputs.digest')}, set(self.INPUTS[name]))
        populations = ('households', 'added', 'older_plans', 'facts', 'tapes', 'price_paths', 'checks', chain.REFUSALS)
        self.assertEqual({population: list(moved.get(population, {})) for population in populations}, dict.fromkeys(populations, []))


if __name__ == '__main__':
    unittest.main()
