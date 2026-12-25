"""Task cp5-h7-a: required withdrawals start at the age the law sets, and the chain that holds what policy units change.

``Movement`` holds this unit's part of the policy movement chain (``policy_moves`` says what that is). ``Chain`` holds
the chain itself: its files, who may write them, and that a figure, a formula or a procedure out of place is seen.
"""
from __future__ import annotations

import copy
import unittest
from collections.abc import Mapping
from typing import Any
from unittest.mock import patch

import cp4_gate as gate
import policy_moves as chain
import precision_moves as moves
import precision_record
import python_baseline as baseline

BASE_SHA256 = '1269a908e9ed1a411cd6542c8d64a2e14dc58ddfad21d7b58ed7449a8bf3c0f2'
EXAMPLE = baseline.EXAMPLE


class Movement(chain.ChainTests):
    """What this unit moves: nothing yet, so the engine and the build of this tree are the base."""

    TASK = 'cp5-h7-a'
    UNUSED = ('hsa_coverage', 'hsa_share_before_medicare', 'hsa_share_with_medicare', 'spouse_benefit_amount', 'spouse_claim_age',
              'primary_benefit_basis', 'spouse_benefit_basis', 'primary_birth_month', 'spouse_birth_month',
              'primary_prior_sponsor_wages', 'spouse_prior_sponsor_wages', 'contribution_limits', 'medicare_surcharge',
              'social_security_claim_factors', 'earnings_test_exempt', 'senior_deduction', 'rmd_start_age', 'uniform_lifetime')

    def test_chain_is_the_engine_now(self) -> None:
        """(a, b) The base and every unit's moves are, by hex, what this tree gives in every population."""
        self.hold_the_engine()

    def test_only_the_named_plans_move(self) -> None:
        """(c) The plans that move, the first year of each, the facts, the new fields and the inputs are those typed here."""
        self.hold_the_named_plans()

    def test_every_moved_year_is_the_reference(self) -> None:
        """(d, e) Each reason has its first year and figures, and every year of a moved plan is the reference's and adds up."""
        self.hold_each_cause()
        self.hold_the_reference()

    def test_unused_inputs_change_no_figure(self) -> None:
        """(f) An input or law block no rule uses yet gives the same figures blank and with a value."""
        self.hold_the_unused_inputs()

    def test_only_the_named_edits(self) -> None:
        """(g) The formulas, literals, looks, names and VBA procedures that change are those typed here."""
        self.hold_the_named_edits()


class Chain(unittest.TestCase):
    """The chain: its files, who may write them, and what it sees."""

    def test_the_files_are_the_base_and_each_unit_in_order(self) -> None:
        """The base is pinned and of the last tree of L05, and each unit's file names the one before it."""
        self.assertEqual(precision_record.digest(chain.path_of(chain.BASE)), BASE_SHA256)
        base = chain.read(chain.BASE)
        self.assertEqual((base['schema'], base['task'], base['tools_tree']), (chain.SCHEMA, chain.BASE, chain.CP4_TOOLS))
        self.assertEqual(sorted(path.name for path in chain.GOLDEN.iterdir()),
                         sorted(chain.path_of(task).name for task in (chain.BASE, *chain.UNITS)))
        for task, earlier in zip(chain.UNITS, (chain.BASE, *chain.UNITS)):
            found = chain.read(task)
            self.assertEqual((found['schema'], found['task'], found['base']), (chain.SCHEMA, task, earlier))
        self.assertEqual(set(chain.base()), set(chain.POPULATIONS))
        self.assertEqual([len(chain.base()[name]) for name in ('households', 'older_plans', 'added', 'facts', 'price_paths', 'checks')],
                         [52, 3, 7, 59, 52, 23])
        # 190 checks, 11 of them on a plan with no shortfall, which is a blank.
        self.assertEqual(sum(len(case) for case in base['checks'].values()), 190 - 11)
        # L05 staged its structures and moved no result.
        self.assertEqual({entry['status'] for own in base['after_cp3'].values() for entry in own.values()}, {'words'})

    def found(self, population: str, plan: str, changed: Mapping[str, Any], *, by_hex: bool = True) -> list[str]:
        """Compare a population of the base with a copy of it in which one plan is changed."""
        held = chain.base()[population]
        return chain.findings(chain.moves_between({population: held}, {population: {**held, plan: changed}}, by_hex=by_hex))

    def test_one_figure_out_of_place_is_seen(self) -> None:
        """One double, a value gone, a blank filled, a logical for a number, a formula and a procedure are each seen, once."""
        for population, plan, field, step, new in (
                ('households', EXAMPLE, 'ledger.years.real_balance', '2030', None),
                ('households', EXAMPLE, 'ledger.years.real_balance', '2030', 'one double'),
                ('added', 'x-tx-single-cohort1953', 'field.projection.rmd_start_age_used', '2027', (73.0).hex()),
                ('facts', EXAMPLE, 'rmd_divisor', '', 'another digest'),
                ('price_paths', 'or-joint', 'end', 'drawn', 'one double'),
                ('readings', '1', 'market.fixed.end', '1', 'one double'),
                ('checks', 'cohort/default75', next(iter(chain.base()['checks']['cohort/default75'])), '', 1),
                ('formulas', 'Inputs', 'B67', '', '1+1'),
                ('literals', 'Tax_Tables', 'B535', '', '27.5'),
                ('modules', 'EngineFacts', 'Divisor', '', 'another digest')):
            with self.subTest(population=population, field=field, new=new):
                changed = copy.deepcopy(chain.base()[population][plan])
                was = changed.get(field, {}).get(step)
                if new == 'one double':
                    new = moves.from_ordinal(moves.ordinal(float.fromhex(was)) + 1).hex()
                changed.setdefault(field, {})[step] = new
                lines = self.found(population, plan, changed)
                self.assertEqual(len(lines), 1)
                self.assertIn(f'{population} {plan} {field} {step}:', lines[0])
        self.assertTrue(chain.differs(1, True))
        self.assertEqual(self.found('households', EXAMPLE, chain.base()['households'][EXAMPLE]), [])

    def test_another_machine_compares_market_figures_to_the_cent(self) -> None:
        """Away from the recording machine a double passes, a cent and an outcome do not, and a base plan stays by hex."""
        for population, plan, field, step, change, seen in (
                ('price_paths', 'or-joint', 'end', 'drawn', 1e-6, 0), ('price_paths', 'or-joint', 'end', 'drawn', 0.02, 1),
                ('readings', '1', 'market.fixed.end', '1', 1e-6, 0), ('readings', '1', 'market.fixed.end', '1', 0.02, 1),
                ('households', EXAMPLE, 'ledger.years.real_balance', '2030', 1e-6, 1)):
            with self.subTest(population=population, change=change):
                changed = copy.deepcopy(chain.base()[population][plan])
                changed[field][step] = (float.fromhex(changed[field][step]) + change).hex()
                self.assertEqual(len(self.found(population, plan, changed, by_hex=False)), seen)
        changed = copy.deepcopy(chain.base()['price_paths']['or-joint'])
        changed.setdefault('first_shortfall_age', {})['drawn'] = 90
        self.assertEqual(len(self.found('price_paths', 'or-joint', changed, by_hex=False)), 1)

    def test_a_move_that_does_not_fit_is_refused(self) -> None:
        """A unit's old value must be the value the chain holds, and an extra mover or edit fails the typed tables."""
        place = {'ledger.years.real_balance': {'2030': ['0x0.0p+0', '0x1.0p+0']}}
        planted = {'households': {EXAMPLE: {'status': 'money', 'first_cause_year': 2030, 'fields': place}},
                   'modules': {'EngineFacts': {'status': 'words', 'first_cause_year': None, 'fields': {'Divisor': {'': ['a', 'b']}}}}}
        with self.assertRaisesRegex(ValueError, f'households {EXAMPLE} ledger.years.real_balance 2030 is'):
            chain.applied(chain.base(), planted)
        unit = Movement()
        with patch.object(unit, '_moved', return_value=planted):
            for hold in (unit.hold_the_named_plans, unit.hold_the_named_edits):
                with self.assertRaises(AssertionError):
                    hold()
        # An entry that a rule does use changes the view: spending, Inputs row 37.
        cell = gate.entry_cell(37, 1)
        assert cell is not None
        self.assertNotEqual(gate.stored_view(gate.read_example(gate.authored(), '1', {cell: 1}).view),
                            gate.stored_view(gate.example('1').view))

    def test_only_the_right_checkout_may_write_a_file(self) -> None:
        """Another unit, tree or machine, a changed file and a file that exists each stop the writer, and nothing changes."""
        trees, machine = (chain.CP4_TOOLS, chain.CP4_CONTRACTS), baseline.read(EXAMPLE)['market']['machine']
        self.assertIsNone(chain.refusal(chain.BASE, trees, '', False, machine))
        for state, said in ((('cp5-none', trees, '', False, machine), 'not the newest unit'),
                            ((chain.BASE, trees[::-1], '', False, machine), 'The base is of the tools'),
                            ((chain.BASE, trees, ' M tools/facts.py', False, machine), 'uncommitted changes'),
                            ((chain.BASE, trees, '', True, machine), 'never written over'),
                            ((chain.BASE, trees, '', False, 'linux-x86_64'), 'recorded on')):
            with self.subTest(said=said):
                self.assertIn(said, chain.refusal(*state) or '')
        before = {path.name: precision_record.digest(path) for path in chain.GOLDEN.iterdir()}
        with self.assertRaises(SystemExit):
            chain.write(chain.BASE)
        self.assertEqual({path.name: precision_record.digest(path) for path in chain.GOLDEN.iterdir()}, before)


if __name__ == '__main__':
    unittest.main()
