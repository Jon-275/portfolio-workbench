"""End state of task cp5-m1: every plan the repository records has the deduction for people of 65 or over in the years it is due, once.

``test_policy_m1`` holds the rule on made-up households. Here are the recorded plans, the added ones and the example's four readings:

- E1. In every year the ledger's deduction is the reference's, on that year's AGI, filing status and people.
- E2. A plan differs from itself under a law that has ended only if someone on its return is 65 or over in 2027 or 2028, and pays
  federal income tax that year. It differs from the first such year on.
- E3. Ten recorded plans and seven added ones do. The two others with a person of 65 owe no federal income tax. Nobody in the example is 65.
- E4. Each audit check that the record marks as fixed by this task shows its correct value, and the two audit plans short from 2028 are not.
- E5. The engine works the deduction out in one place. The two private copies of the Missouri quote are gone.
"""
from __future__ import annotations

import json
import re
import unittest
from fractions import Fraction
from functools import cache
from pathlib import Path
from typing import Any, NamedTuple

import audit_cases
import cp4_gate as gate
import policy_moves as chain
import test_policy_m1 as m1
from risk_engine import ledger
from risk_engine.plan_inputs import PlanInputs

TOOLS = Path(__file__).resolve().parents[1] / 'tools'
OLD_PERSON = 65
YEARS = (2027, 2028)
TO_THE_CENT = 0.005


class State(NamedTuple):
    """What one plan holds: the years someone counts, those in which they owe income tax, and the first year that differs."""

    due: tuple[int, ...]
    taxed: tuple[int, ...]
    first: int | None


def plans() -> dict[str, PlanInputs]:
    """Return every recorded plan, added plan and reading of the example."""
    return {**{name: chain.priced(population, name).model.plan_inputs for population in ('households', 'added') for name in chain.names(population)},
            **{f'example {name}': gate.example(name).inputs for name in gate.READINGS}}


def money(plan: chain.Priced) -> dict[tuple[int, str], Any]:
    """Return every value of a plan's ledger by year and field, but for the six fields of the deduction."""
    return {(year, name): plan.ledger(name, year) for year in range(plan.opening + 1, plan.opening + plan.view.rows + 1)
            for name in ledger.BY_NAME if name not in m1.FILLED}


@cache
def states() -> dict[str, State]:
    """Price each plan with the deduction and under a law that has ended, and say where it stands."""
    found = {}
    for name, held in plans().items():
        plan, plain = m1.view(held), m1.view(m1.without(held))
        own, other = money(plan), money(plain)
        moved = [year for (year, field), value in own.items() if value != other[year, field]]
        ages = {year: [plan.ledger('projection.primary_age', year)]
                + [plan.ledger('projection.spouse_age', year)] * (plan.ledger('projection.filing_status', year) != 'Single') for year in YEARS}
        due = tuple(year for year in YEARS if any((age or 0) >= OLD_PERSON for age in ages[year]))  # A plan may end in 2027.
        taxed = tuple(year for year in due if plain.ledger(m1.TAX, year) + plain.ledger(m1.GAINS_TAX, year) > 0)
        found[name] = State(due, taxed, min(moved, default=None))
    return found


class EndState(unittest.TestCase):
    """The recorded plans with the rule in force."""

    def test_every_year_is_the_reference(self) -> None:
        """E1: the deduction of every year of every plan is the reference's, and nothing outside 2027 and 2028."""
        years = given = 0
        for name, held in plans().items():
            plan = m1.view(held)
            for year in range(plan.opening + 1, plan.opening + plan.view.rows + 1):
                single = plan.ledger('projection.filing_status', year) == 'Single'
                ages = [plan.ledger('projection.primary_age', year)] + ([] if single else [plan.ledger('projection.spouse_age', year)])
                due = m1.CASH.senior_deduction(m1.LAW, 'single' if single else 'mfj', Fraction(plan.ledger(m1.AGI, year)),
                                               sum(age >= OLD_PERSON for age in ages), year)
                years, given = years + 1, given + (due > 0)
                if abs(plan.ledger(m1.DEDUCTION, year) - float(due)) > m1.CLOSE:
                    self.fail(f'{name} {year}: {plan.ledger(m1.DEDUCTION, year)} for {float(due)}')
        self.assertGreater(given, 30)
        print(f'\nsenior deduction: {years:,} years of {len(plans())} plans are the reference; {given} have one')

    def test_only_a_taxed_person_of_65_moves_a_plan(self) -> None:
        """E2: a plan that moves has someone of 65 on its return who pays income tax, and moves from that year on."""
        for name, state in states().items():
            with self.subTest(plan=name):
                self.assertEqual(state.first, min(state.taxed, default=None))

    def test_the_plans_that_move(self) -> None:
        """E3: the plans that move are those the movement record names, and those that do not are named with the reason."""
        found = states()
        moved = {name: state.first for name, state in found.items() if state.first}
        self.assertEqual(moved, {**m1.Movement.MOVED['households'], **m1.Movement.MOVED['added']})
        self.assertEqual({name for name, state in found.items() if state.due and not state.first}, {'ks-single', 'ks-joint'})
        self.assertEqual({state for name, state in found.items() if name.startswith('example')}, {State((), (), None)})

    def test_the_audit_checks(self) -> None:
        """E4: this task's moves file names 13 audit checks, and this release's engine shows the correct value of each."""
        named = json.loads((audit_cases.EXPECTED_MOVES / 'cp5-m1.json').read_text(encoding='utf-8'))['audit_checks']
        checks = {f'{case["id"]}:{check["cell"]}': (case, check) for case in audit_cases.load()['cases'] for check in case['checks']}
        self.assertEqual(len(named), 13)
        # The lifetime result of other/oregon also needs this deduction. audit-close.json names it: its correct value came with the closed audit.
        self.assertEqual({name for name, (_, check) in checks.items() if 'M1' in check['findings']} - set(named), {'other/oregon:Summary!B8'})
        for name in named:
            case, check = checks[name]
            plan = chain.priced('households', f'audit-{case["id"].replace("/", "-")}')
            with self.subTest(check=name):
                if check['cell'] == audit_cases.SUMMARY:
                    self.assertIsNone(plan.model.run(plan.model.baseline_returns).first_failure_age)
                    self.assertTrue(check['correct'].startswith('Base plan covers'))
                    continue
                field = {ledger.BY_NAME[name].column: name for name in (m1.DRAW, m1.SHORT, m1.ALL_TAX)}[re.sub(r'.*!|\d', '', check['cell'])]
                self.assertAlmostEqual(plan.ledger(field, 2027), check['correct'], delta=TO_THE_CENT)

    def test_the_audit_shortfalls_end(self) -> None:
        """E4: without the deduction two audit plans are short in 2028 to 2031. With it no year is."""
        for name, wanted in (('audit-other-oregon', (0, 487, 994, 1_502, 2_009)), ('audit-control-smaller', (0, 494, 1_002, 1_509, 2_016)),
                             ('audit-edge-oregon', (0,) * 5)):
            held = plans()[name]
            for plan, short in ((m1.view(m1.without(held)), wanted), (m1.view(held), (0,) * 5)):
                with self.subTest(plan=name, short=short):
                    self.assertEqual(tuple(round(plan.ledger(m1.SHORT, year)) for year in range(2027, 2032)), short)

    def test_one_place_works_it_out(self) -> None:
        """E5: no tool holds a private copy, and one method of each engine's quote has the formula."""
        python = {str(path.relative_to(TOOLS)): path.read_text(encoding='utf-8') for path in sorted(TOOLS.rglob('*.py'))}
        self.assertEqual([name for name, text in python.items() if re.search(r'enhanced_senior', text)], [])
        self.assertEqual([name for name, text in python.items() if re.search(r'\*\s*max\(0\.0, self\.amount - self\.rate', text)],
                         ['risk_engine/tax.py'])
        # The local quote of each engine has it once more, as the pieces between its two points.
        self.assertEqual([name for name, text in python.items() if "'SeniorPhaseOut'" in text],
                         ['risk_engine/quote_local.py', 'risk_engine/schedule_rules.py'])


if __name__ == '__main__':
    unittest.main()
