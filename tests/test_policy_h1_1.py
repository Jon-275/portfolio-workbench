"""Task cp5-h1-1: a Social Security claim age is a whole number from 62 to 70, or the plan stops before any year is priced.

The first age at which a retirement benefit can be claimed is 62 (42 USC 402(a)) and a claim after 70 adds nothing (20 CFR
404.313). The row does not cover a disability or survivor benefit, which can start earlier.
Row 45 is always checked, whatever the amount is, and the spouse's row 147 in a Joint plan only. The refusal names the cell a
person sees and says what to enter: the age when they claimed, 70 when they claimed later or have not claimed by then, and a
benefit of 0 when they have none. A claim age is never estimated (owner decision of 2026-12-15).

``Rule`` holds that in the Python engine against ``reference/social_security.py`` and ``reference/worked_cases.json``.
``Entries`` holds what the reader and the workbook say, ``InCalc`` the VBA engine, its sheet reader and the workbook's own
checks, and ``Movement`` what moves.
"""
from __future__ import annotations

import json
import re
import unittest
from collections.abc import Mapping
from dataclasses import replace
from fractions import Fraction
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any
from unittest.mock import patch

import cp4_gate as gate
import engine_candidate_workbook
import engine_fixture as fixture
import engine_parity as parity
import engine_year_opening as opening
import input_order
import policy_moves as chain
import python_baseline as baseline
import python_baseline_model
import reader_refusal_census_cases as reader
import reader_refusal_census_live as live
import saved_ledger
import test_ordered_inputs as ordered
import test_policy_c1 as c1
import test_policy_h4_5 as h45
import test_policy_h5b as h5b
import test_written_rows as written_rows
from parity_fields import LEDGER_FIELDS, fields_digest
from policy_reference import LAW, cash, social_security
from risk_engine import facts, plan_inputs, scenario
from risk_engine.plan_inputs import PlanInputs
from vba_modules import ENGINE

HAND = json.loads((Path(__file__).parent / 'reference' / 'worked_cases.json').read_text(encoding='utf-8'))
CLAIM, SPOUSE_CLAIM, AMOUNT, START_AGE = 45, 147, 44, 67
BENEFIT, TAXABLE, INCOME = 'projection.social_security', 'projection.taxable_social_security', 'projection.federal_agi'
# What each entry is refused with, typed by hand: the rows a person sees are 22 and 24 of Plan Inputs.
ASK = 'nter a whole Social Security claim age from 62 to 70'
YOURS = ('If you have claimed, enter your age then. If you claimed after 70, or are over 70 and have not claimed, enter 70. '
         'With no benefit, enter 0 for it and any of these ages')
THEIRS = ('If your spouse has claimed, enter the age then. If they claimed after 70, or are over 70 and have not, enter 70. '
          'With no benefit, enter 0 for it and any of these ages')
READER = f'Plan Inputs!D22: e{ASK}. {YOURS}.'
STATUS = f'E{ASK} on Plan Inputs row 22. {YOURS}.'
SPOUSE_STATUS = f'E{ASK} on Plan Inputs row 24. {THEIRS}.'
SPOUSE_READER = f'Plan Inputs!D24: {SPOUSE_STATUS}'
SPOUSE_ERROR = 'Plan Inputs!D24: formula error or expected a literal value.'
ENGINE_SAYS = 'Inputs row {} needs a whole Social Security claim age from 62 to 70.'
WRONG: tuple[Any, ...] = (61, 71, 62.5, 0, -62, None, '', '67', 'at 67', '#N/A', True)
ERROR, LITERAL = 'CVErr(2042)', h5b.literal
WRONG_AGES = (61.0, 71.0, 62.5, 0.0, float('nan'))
SINGLE: Mapping[int, Any] = h5b.PERSON
JOINT: Mapping[int, Any] = h5b.PAIR


class ErrorEntry(plan_inputs._Entry):
    """An entered cell whose text #N/A is the error Excel holds, not the word."""

    def __init__(self, value: Any) -> None:
        """Give an error its own type, as the file of a workbook does."""
        super().__init__(value)
        if value == '#N/A':
            self.data_type = 'e'


def literal(value: Any) -> str:
    """Write an entry for the VBA reader, with an error as the value VBA reads for #N/A."""
    return ERROR if value == ERROR else LITERAL(value)


def person(claim: float, **changes: Any) -> PlanInputs:
    """Return a retired Single of 61 in 2027 with a benefit of 12,000 and no prices to follow, who claims at ``claim``."""
    return h5b.changed(c1.household(1966, r31=0, r44=12_000, r53=72, **changes), {CLAIM: claim})


def couple(claim: float, theirs: Any, **changes: Any) -> PlanInputs:
    """Return the same person with a spouse of the same age, who claims at ``theirs``."""
    return h5b.changed(person(claim, r9=60, **c1.JOINT, **changes), {SPOUSE_CLAIM: theirs})


def refusal(held: PlanInputs) -> str:
    """Return what the engine says of a plan, or nothing. It must say so before it builds a year."""
    with patch.object(facts, '_Row', side_effect=AssertionError('a year was built')) as built:
        try:
            facts.plan_facts(held)
        except ValueError as refused:
            return str(refused)
        except AssertionError:
            built.assert_called()
    return ''


class Rule(unittest.TestCase):
    """The rule in the Python engine."""

    def test_ages_62_to_70(self) -> None:
        """Every whole age from 62 to 70 starts the benefit in the year of that age. The reference takes the same ages."""
        for age in range(55, 80):
            allowed = 62 <= age <= 70
            with self.subTest(age=age):
                if allowed:
                    found = chain.price(c1.model(person(age)))
                    paid = [found.ledger(BENEFIT, year) for year in c1.years(found)]
                    self.assertEqual(paid, [12_000 if year - 1966 >= age else 0 for year in c1.years(found)])
                    self.assertEqual(social_security.claim_age(LAW, age), age)
                else:
                    self.assertEqual(refusal(person(age)), ENGINE_SAYS.format(CLAIM))
                    with self.assertRaises(ValueError):
                        social_security.claim_age(LAW, age)
        for text in ('61', '62', '62.5', '70', '71'):
            with self.subTest(hand=text):
                said = refusal(person(float(Fraction(text))))
                self.assertEqual('refused' if said else 'accepted', HAND[f'h11.claim_{text}'])

    def test_refused_before_any_year(self) -> None:
        """The engine refuses a wrong age of either person with no year built, on a market path too, whatever the amount is."""
        for age in WRONG_AGES:
            with self.subTest(age=age):
                self.assertEqual(refusal(person(age)), ENGINE_SAYS.format(CLAIM))
                self.assertEqual(refusal(h5b.changed(person(age), {AMOUNT: 0})), ENGINE_SAYS.format(CLAIM))
                self.assertEqual(refusal(couple(67, age)), ENGINE_SAYS.format(SPOUSE_CLAIM))
                self.assertEqual(refusal(couple(age, age)), ENGINE_SAYS.format(CLAIM))
        for value in (None, '67', True):
            with self.subTest(value=value):
                self.assertEqual(refusal(h5b.changed(person(67), {CLAIM: value})), 'Inputs row 45 needs a number.')
                self.assertEqual(refusal(couple(67, value)), 'Inputs row 147 needs a number.')
        with self.assertRaisesRegex(ValueError, ENGINE_SAYS.format(CLAIM)):
            facts.plan_facts(person(61), (0.02,) * 11)

    def test_dormant_spouse_in_single(self) -> None:
        """A Single plan never looks at the spouse's claim age, and a Joint plan always does."""
        plain = facts.plan_facts(person(67))
        for value in (61, 71, 62.5, None, 'at 67', True):
            with self.subTest(value=value):
                self.assertEqual(facts.plan_facts(h5b.changed(person(67), {SPOUSE_CLAIM: value})), plain)
                self.assertNotEqual(refusal(couple(67, value)), '')
        self.assertEqual([refusal(couple(67, age)) for age in (62, 70)], ['', ''])

    def test_no_rule_uses_the_spouse_age_yet(self) -> None:
        """Until each person has a stream of their own (cp5-h1-2) every lawful age of the spouse gives the same plan."""
        self.assertEqual(facts.plan_facts(couple(67, 62)), facts.plan_facts(couple(67, 70)))


class Entries(unittest.TestCase):
    """What is said of a claim age on Plan Inputs."""

    def test_each_entry_is_refused_by_its_cell(self) -> None:
        """A blank, a text, a part of a year and an age outside the limits stop the plan, and the visible cell is named."""
        self.assertEqual((input_order.ROWS[CLAIM], input_order.ROWS[SPOUSE_CLAIM]), (22, 24))
        for value in WRONG:
            with self.subTest(value=value):
                self.assertEqual(h5b.said({**SINGLE, CLAIM: value}), READER)
                self.assertEqual(h5b.said({**JOINT, CLAIM: value}), READER)
                self.assertEqual(h5b.said({**SINGLE, CLAIM: value, AMOUNT: 0}), READER)
                self.assertEqual(h5b.said({**JOINT, SPOUSE_CLAIM: value}), SPOUSE_READER)
        for age in range(62, 71):
            with self.subTest(age=age):
                held = h5b.entered({**JOINT, CLAIM: age, SPOUSE_CLAIM: 132 - age})
                self.assertEqual((held.values[CLAIM], held.values[SPOUSE_CLAIM]), (age, 132 - age))

    def test_an_error_value_is_refused_by_its_cell(self) -> None:
        """An error in the cell itself stops the plan and names the cell, and the spouse's stops a Joint plan only."""
        for who, row, said in ((SINGLE, CLAIM, READER), (JOINT, CLAIM, READER), (JOINT, SPOUSE_CLAIM, SPOUSE_ERROR), (SINGLE, SPOUSE_CLAIM, '')):
            with self.subTest(row=row, said=said), patch.object(plan_inputs, '_Entry', ErrorEntry):
                self.assertEqual(h5b.said({**who, row: '#N/A'}), said)

    def test_the_claim_age_is_named_before_the_start_age(self) -> None:
        """With the claim age and the start age of withdrawals both wrong, both Python readers name the one the workbook names."""
        self.assertEqual(h5b.said({**SINGLE, CLAIM: 61, START_AGE: 71}), READER)
        status = chain.now('formulas')['Inputs']['B71']['']
        self.assertLess(status.index(STATUS), status.index('Enter a whole age from 72 to 120'))
        with TemporaryDirectory() as folder:
            book = Path(folder) / f'both{baseline.WORKBOOK.suffix}'
            ordered.with_values(baseline.WORKBOOK, book, {'Inputs': {'B4': 1, f'D{CLAIM}': 61, f'D{START_AGE}': 71}})
            with self.assertRaisesRegex(scenario.ScenarioError, '^' + re.escape(READER.replace('D22', 'D20'))):
                scenario.load_scenario(book)

    def test_a_single_plan_does_not_read_the_spouse_age(self) -> None:
        """What row 147 holds changes no input of a Single plan."""
        plain = h5b.entered(SINGLE)
        self.assertEqual(plain.values[SPOUSE_CLAIM], 67)
        for value in WRONG:
            with self.subTest(value=value):
                self.assertEqual(h5b.entered({**SINGLE, SPOUSE_CLAIM: value}), plain)

    def test_only_the_selected_scenario_is_checked(self) -> None:
        """A wrong age in another scenario stops nothing until that scenario is chosen, and is then named by its own column."""
        cell = gate.entry_cell(CLAIM, 2)
        assert cell is not None
        self.assertEqual(cell, ('Plan Inputs', 'E22'))
        gate.read_example(gate.authored(), '1', {cell: 61})
        with self.assertRaisesRegex(ValueError, r'^Plan Inputs!E22: enter a whole Social Security claim age'):
            gate.read_example(gate.authored(), '2', {cell: 61})

    def test_the_engine_repeats_the_status(self) -> None:
        """The status of Inputs, the VBA reader that repeats it and the entry rules hold one text, short enough for Excel.

        Excel takes 255 characters in a text of a formula and shows 225 of the message of an entry rule.
        """
        build = chain.now('formulas')['Inputs']
        self.assertIn(f'"{STATUS}"', build['B71'][''])
        self.assertIn(f'"{SPOUSE_STATUS}"', build[f'I{SPOUSE_CLAIM}'][''])
        source = next(item.path for item in ENGINE if item.name == 'EngineSheetRead').read_text(encoding='ascii')
        self.assertIn(STATUS, re.sub(r'" & _\n\s*"', '', source))
        self.assertLessEqual(max(len(STATUS), len(SPOUSE_STATUS)), 255)
        root, _ = ordered.editor_of(gate.authored())
        rules = {cell: rule for rule in root.iter(ordered.X + 'dataValidation') for cell in rule.get('sqref').split()}
        for row, shown, status in ((CLAIM, 22, STATUS), (SPOUSE_CLAIM, 24, SPOUSE_STATUS)):
            told = status.replace(f' on Plan Inputs row {shown}', '')
            self.assertLessEqual(len(told), 225, row)
            for cell in (f'{column}{shown}' for column in 'DEF'):
                with self.subTest(cell=cell):
                    rule = rules[cell]
                    self.assertEqual([rule.get(name) for name in ('type', 'operator', 'errorStyle', 'showErrorMessage', 'allowBlank', 'error')],
                                     ['whole', 'between', 'stop', '1', '0', told])
                    self.assertEqual([rule.findtext(ordered.X + name) for name in ('formula1', 'formula2')], ['62', '70'])

    def test_the_notes_say_what_to_enter(self) -> None:
        """The note of each row has the limits, a claim that is made, one after 70 and a person with no benefit."""
        literals = chain.now('literals')['Plan Inputs']
        for row, claimed in ((22, 'If you have claimed, your age then.'), (24, 'If your spouse has claimed, the age then.')):
            with self.subTest(row=row):
                self.assertIn(f'Enter 62 to 70. {claimed} Claimed after 70, or over 70 and not claimed: 70. '
                              'No benefit: 0 for the benefit and any of these ages.', literals[f'G{row}'][''])

    def test_an_older_workbook_names_its_own_cell(self) -> None:
        """A workbook of the v1.7.0 layout is held to the rule by the name of its own row. It has no claim age of a spouse."""
        record = baseline.read('audit-claim-claim45')
        self.assertEqual(saved_ledger.refusal(record), READER.replace('D22', 'D20'))
        self.assertEqual((saved_ledger.plan_inputs(record).values[CLAIM], saved_ledger.recorded_inputs(record).values[CLAIM]), (62, 45))
        self.assertEqual(saved_ledger.plan_inputs(baseline.read('tx-joint')).values[SPOUSE_CLAIM], 67)


def cases() -> dict[str, PlanInputs]:
    """Return the plans both engines price: each end of the limits, a benefit that has started, a couple, a survivor and prices."""
    return {
        'h11-62': person(62), 'h11-70': person(70), 'h11-between': person(66, r14=0.025),
        'h11-started': h5b.changed(c1.household(1958, r31=0, r44=12_000, r53=72, r14=0.02), {CLAIM: 62}),
        'h11-over-70': h5b.changed(c1.household(1950, r31=0, r44=12_000, r53=80, r67=73), {CLAIM: 70}),
        'h11-joint': couple(64, 70, r14=0.025), 'h11-survivor': couple(62, 62, r54=65, r55=0.6),
        'h11-twin': saved_ledger.plan_inputs(baseline.read(TWIN)),
    }


def probes() -> list[reader.Probe]:
    """Return the entries the workbook itself must refuse, and those it must take, on the example."""
    joint = {'D137': 'Joint', 'D54': 90}
    found = [reader.plan(f'claim-{value}', {f'D{CLAIM}': value}, READER, STATUS) for value in (61, 71, 62.5, None, 'at 67', '67')]
    found += [reader.plan(f'spouse-{value}', {**joint, f'D{SPOUSE_CLAIM}': value}, SPOUSE_READER, SPOUSE_STATUS)
              for value in (61, 71, 62.5, None, '67')]
    # The workbook names a cell with an error before it looks at any entry.
    found += [reader.plan(f'{name}-error', {**entered, f'D{row}': '=NA()'}, said, f'Calculation error at Inputs!B{row} fed by Plan Inputs!D{shown}')
              for name, entered, row, shown, said in (('claim', {}, CLAIM, 22, READER), ('spouse', joint, SPOUSE_CLAIM, 24, SPOUSE_ERROR))]
    found += [reader.plan('ends', {**joint, f'D{CLAIM}': 62, f'D{SPOUSE_CLAIM}': 70}, reader.VALID, reader.VALID),
              reader.plan('single', {f'D{CLAIM}': 70, f'D{SPOUSE_CLAIM}': 61}, reader.VALID, reader.VALID)]
    return found


class InCalc(written_rows.LedgerInCalc):
    """The rule in the VBA engine and its sheet reader, and the checks of the workbook, in LibreOffice."""

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every ledger value of each case is Python's by hex, with the unused rows filled in."""
        for name, held in cases().items():
            joint = {row: value for row, value in c1.JOINT_ENTRIES.items() if row != SPOUSE_CLAIM} if held.values[137] == 'Joint' else {}
            with self.subTest(name=name):
                self.compare(name, h5b.changed(held, {**c1.STAGED_ENTRIES, **joint}), (None,))
        # A Single plan is priced whatever the spouse's row holds.
        self.compare('h11-dormant', h5b.changed(person(64), {SPOUSE_CLAIM: 61}), (None,))

    def test_the_engine_refuses_a_wrong_age(self) -> None:
        """VBA stops on a wrong age of either person in Python's words, and writes no ledger."""
        for name, right, row in (('single', person(67), CLAIM), ('joint', couple(67, 67), SPOUSE_CLAIM)):
            base = opening.run_household(f'h11-refused-{name}', right)
            for age in (61.0, 71.0, 62.5):
                with self.subTest(name=name, age=age):
                    opening.write_supplied(self.folder, replace(base, inputs=h5b.changed(right, {row: age})), (None,))
                    fixture.write_manifest(self.folder, fixture.Manifest(
                        'ledger', fields_digest(LEDGER_FIELDS), {'households': 1, 'years': len(base.opened)}))
                    for answer in ('actual_ledger.txt', 'answered.txt'):
                        (self.folder / answer).unlink(missing_ok=True)
                    result = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run',
                                              {parity.FOLDER_VARIABLE: str(self.folder)}, done=self.folder / 'done.txt',
                                              started=self.folder / 'started.txt', limit=600)
                    self.assertEqual(result.status, 'failed', result)
                    self.assertIn(ENGINE_SAYS.format(row), result.detail)
                    self.assertFalse((self.folder / 'actual_ledger.txt').exists())

    def test_the_sheet_reader_says_the_same(self) -> None:
        """The reader of the VBA engine refuses each entry in the words of the Python reader, in each scenario's own column."""
        told = [({**who, CLAIM: value}, READER) for who in (SINGLE, JOINT) for value in WRONG]
        told += [({**who, CLAIM: value}, '') for who in (SINGLE, JOINT) for value in (62, 66, 70)]
        # An error in a cell is named by its row of Inputs, for the spouse in a Joint plan.
        told += [({**who, row: ERROR}, f'Calculation error at Inputs!B{row}') for who, row in ((SINGLE, CLAIM), (JOINT, CLAIM), (JOINT, SPOUSE_CLAIM))]
        for column in (1, 3):
            with self.subTest(scenario=column), patch.object(h5b, 'literal', literal):
                self.exercise_reader('ExerciseReturns', h5b.reader_source(), h5b.reader_probe(told, column))

    def test_the_workbook_refuses_and_keeps_the_last_result(self) -> None:
        """The workbook's own checks refuse each age in the selected scenario and name the row. Nothing is written over the last result."""
        live.exercise(engine_candidate_workbook.candidate(), self.folder.parent / 'refused', cases=probes())


# The one recorded plan with such a claim age. No age from 62 to 70 gives its figures, so its twin claims at 62, the earliest.
TWIN, CASE = 'audit-claim-claim45', 'claim/claim45'


class Movement(chain.ChainTests):
    """What the unit moves: one recorded plan is refused. No plan that is still accepted moves.

    The refused plan stays in the chain as its twin, which claims at 62 and not at 45. So its figures from 2036 on, its price
    paths and its audit checks are another plan's. The recorded figures are still compared, by the engine as v1.7.0 ran it.
    """

    TASK = 'cp5-h1-1'
    MOVED = {'households': {TWIN: 2036}, 'price_paths': {TWIN: None}, 'checks': {CASE: None}}
    REFUSED = {TWIN: READER.replace('D22', 'D20')}
    # Born in 1991: 45 in 2036, when v1.7.0 taxed 4,766.55 of a benefit of 51,203, and 62 in 2053. The benefit is then 77,912 and the
    # plan has no other income, so its half is 4,956 above 34,000: 85% of that and 4,500 are taxable. The record holds no benefit.
    CAUSES = (chain.Cause('households', TWIN, 'No benefit is paid at 45', 2036, {TAXABLE: 0}),
              chain.Cause('households', TWIN, 'The twin claims at 62', 2053, {TAXABLE: 8_712.60}))
    FACTS = frozenset(('cash_income', 'social_security'))
    # The twin's income of two years before. No field is new.
    FILLED = frozenset(('projection.surcharge_magi_used',))
    EDITS = {
        'formulas': {'Inputs': ('B71', 'I147')},
        'literals': {'Inputs': ('G147', 'G45'), 'Plan Inputs': ('G22', 'G24')},
        'modules': {
            'EngineFacts': ('(declarations)', '(order)', 'Calendar', 'ClaimAge'),
            'EngineSheetRead': ('(order)', 'CheckClaimAge', 'ClaimAgePlace', 'EngineSheetRead_PrepareBase', 'ReadPlanEntries')}}
    UNUSED = h45.Movement.UNUSED

    def reference(self, plan: chain.Recorded, year: int) -> Mapping[str, float]:
        """The taxable part of the year's benefit: nothing before 62, then of the entered amount at the prices of the year."""
        step = year - plan.opening
        if step + plan.inputs.values[8] < 62:
            return {TAXABLE: 0.0}
        benefit = Fraction(plan.inputs.values[AMOUNT] * (1 + plan.inputs.values[14]) ** step)
        other = Fraction(plan.ledger(INCOME, year)) - Fraction(plan.ledger(TAXABLE, year))
        return {TAXABLE: float(cash.taxable_benefits(LAW, 'single', benefit, other))}

    def test_chain_is_the_engine_now(self) -> None:
        """(a, b) The base and every unit's moves are, by hex, what this tree gives in every population."""
        self.hold_the_engine()

    def test_only_the_named_plans_move(self) -> None:
        """(c) Exactly one plan is refused, and only its twin moves."""
        self.hold_the_named_plans()

    def test_the_first_moved_year(self) -> None:
        """(d) The twin moves in the year typed here, to the figures typed here."""
        self.hold_each_cause()

    def test_every_moved_year_is_the_reference(self) -> None:
        """(e) In every year of the twin the benefit is the reference's, and the cash adds up."""
        self.hold_the_reference()

    def test_unused_inputs_change_no_figure(self) -> None:
        """(f) An input or law block no rule uses yet gives the same figures blank and with a value."""
        self.hold_the_unused_inputs()

    def test_only_the_named_edits(self) -> None:
        """(g) The cells and VBA procedures that change are those typed here."""
        self.hold_the_named_edits()

    def test_the_example_keeps_every_result(self) -> None:
        """No reading of the example changes in anything, in its base plan or in its market trials."""
        moved = self._moved()
        self.assertEqual({population: list(moved.get(population, {})) for population in ('readings', 'tapes', 'added', 'older_plans')},
                         dict.fromkeys(('readings', 'tapes', 'added', 'older_plans'), []))

    def test_the_recorded_figures_are_still_compared(self) -> None:
        """With its own claim age the refused plan gives the benefit it was recorded with in every year, and its first shortfall."""
        record = baseline.read(TWIN)
        model = python_baseline_model.model(record, own_claim=True)
        path = model.run(model.baseline_returns, audit=True)
        self.assertEqual(path.first_failure_age, record['ledger']['first_failure_age'])
        self.assertEqual([period.social_security for period in model.periods][:12],
                         [0.0] * 9 + [40_000 * 1.025 ** step for step in (10, 11, 12)])


if __name__ == '__main__':
    unittest.main()
