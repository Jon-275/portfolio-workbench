"""Task cp5-h4-2: from 50 on a person may save a catch-up above the yearly 401(k) limit.

The rule, for an owner's age in a year: 8,500 more from 50 on, but 11,750 more in the years of 60 to 63, in 2027. Each amount
then follows prices as the limit itself does, in whole steps of 500 of its own, and never falls. The age is the one reached in
the year. Each person has the catch-up of their own age, and someone who has died has none. This ends the exception of task
cp5-h4-1, under which people of 50 and over had no limit.

``Rule`` holds that in the Python engine against ``reference/contributions.py`` and the hand figures of
``reference/worked_cases.json``. ``Table`` holds the figures on ``Tax_Tables`` and what is refused, ``Written`` the two ledger
fields the unit fills, ``InCalc`` the VBA engine and ``Movement`` what the unit moves.
"""
from __future__ import annotations

import itertools
import re
import unittest
from collections.abc import Mapping
from typing import Any

import engine_candidate_workbook
import law_sources
import policy_moves as chain
import python_baseline as baseline
import python_baseline_model
import reader_refusal_census_cases as reader
import reader_refusal_census_live as live
import test_policy_c1 as c1
import test_policy_h4_1 as h41
import test_policy_h5b as h5b
import test_written_rows as written_rows
from contribution_policy import published_limits
from risk_engine import facts, ledger
from risk_engine.plan_inputs import PlanInputs

CATCH_UPS = ('year_policy.catch_up_limit', 'year_policy.catch_up_60_63_limit')
FILLED = frozenset(CATCH_UPS)
FIGURES = ('C414', 'C415')
# The order in which the figures are checked, in both engines and in the sheet reader.
ORDER = (h41.FIGURE, *FIGURES, h41.STEP)
EDGES = (49, 50, 59, 60, 63, 64)


def limits_of(found: chain.Priced, year: int) -> str:
    """Write the three limits a year shows as the hand figures do."""
    return ' '.join(f'{found.ledger(field, year):g}' for field in (h41.LIMIT, *CATCH_UPS))


class Rule(unittest.TestCase):
    """The catch-up of each age, in the Python engine."""

    def test_age_edges(self) -> None:
        """The catch-up starts in the year of 50, is larger in the years of 60 to 63 and is the smaller one again at 64."""
        for age in EDGES:
            with self.subTest(age=age):
                found = h41.plan(h41.earner(age, 200_000, 50_000))
                self.assertEqual(h41.words(found), h41.HAND[f'h42.age_{age}'])
                self.assertEqual(found.ledger(h41.STATUS[0], 2027), h41.ABOVE)
        # The same person in the years they turn 50, 60 and 64.
        for age, then in ((49, ('25500 / 24500', '34000 / 16000')), (59, ('34000 / 16000', '37250 / 12750')),
                          (63, ('37250 / 12750', '34000 / 16000'))):
            with self.subTest(turns=age + 1):
                found = h41.plan(h41.earner(age, 200_000, 50_000))
                self.assertEqual(tuple(h41.words(found, year) for year in (2027, 2028)), then)
        # At the larger limit nothing is above it, and a dollar more is.
        self.assertEqual([h41.words(h41.plan(h41.earner(55, 200_000, request))) for request in (34_000, 34_001)], ['34000 / 0', '34000 / 1'])
        # Pay below the limit is all saved, and nothing is above the limit.
        self.assertEqual(h41.words(h41.plan(h41.earner(61, 30_000, 50_000))), '30000 / 0')

    def test_catch_up_by_owner(self) -> None:
        """Each person has the catch-up of their own age, on their own share of pay and request."""
        held = h41.couple(52, 45, 300_000, 60_000)
        self.assertEqual(h41.by_owner(held), h41.HAND['h42.joint_52_45'])
        self.assertEqual(h41.plan(held).ledger(h41.SAVED, 2027), 55_500)
        self.assertEqual(h41.by_owner(h41.couple(45, 52, 300_000, 60_000)), '25500 / 4500, 30000 / 0')
        self.assertEqual(h41.by_owner(h41.couple(52, 61, 300_000, 90_000)), '34000 / 11000, 37250 / 7750')
        # With one earner the other person's age gives nothing.
        self.assertEqual(h41.by_owner(h41.couple(45, 61, 300_000, 60_000, r11=1)), '25500 / 34500, 0 / 0')
        self.assertEqual(h41.by_owner(h41.couple(61, 45, 300_000, 60_000, r11=1)), '37250 / 22750, 0 / 0')

    def test_survivor_year(self) -> None:
        """After a death the survivor has all of the pay and the request, and the catch-up of their own age alone."""
        held = h41.couple(47, 61, 300_000, 90_000, r54=47)
        self.assertEqual([h41.by_owner(held, year) for year in (2027, 2028)], ['25500 / 19500, 37250 / 7750', '25500 / 64500, 0 / 0'])
        held = h41.couple(59, 45, 300_000, 90_000, r54=59)
        self.assertEqual([h41.by_owner(held, year) for year in (2027, 2028)], ['34000 / 11000, 25500 / 19500', '37250 / 52750, 0 / 0'])

    def test_index_steps(self) -> None:
        """Each catch-up rises with prices in whole steps of its own and never falls."""
        held = h41.earner(55, 200_000, 60_000)
        for growth in ('1.02', '1.0196', '1.025', '1.1'):
            with self.subTest(growth=growth):
                expected = [float(figure) for figure in h41.HAND[f'h41.limits_at_{growth}'].split()[:3]]
                years = facts.plan_facts(held, (0.0, float(growth) - 1, 0.0, 0.0)).years
                self.assertEqual([list(year.contribution_limits[:3]) for year in years], [[25_500, 8_500, 11_750], *[expected] * 3])
        fallen = facts.plan_facts(held, (0.0, 0.1, 0.9 / 1.1 - 1, 0.0)).years
        self.assertEqual(' '.join(f'{figure:g}' for figure in fallen[-1].contribution_limits[:3]),
                         ' '.join(h41.HAND['h41.no_limit_falls'].split()[:3]))

    def test_excess_is_taxed_pay(self) -> None:
        """A request above the larger limit gives the very plan of a request at the limit: the rest is pay, taxed, spent or saved."""
        for age, limit in ((55, 34_000), (61, 37_250)):
            with self.subTest(age=age):
                held = h41.earner(age, 98_325, 60_000, r53=age + 1)
                over, at = h41.plan(held), h41.plan(h5b.changed(held, {h41.REQUEST: limit}))
                self.assertEqual({place for place, value in over.view.values.items() if value != at.view.values[place]},
                                 {('Projection', year - 2021, ledger.BY_NAME[field].column) for year in c1.years(over)
                                  for field in (h41.EXCESS[0], h41.STATUS[0])})

    def test_no_cap_is_bit_for_bit(self) -> None:
        """Where no limit binds every figure is the one without a limit, by hex, at every age."""
        for age, share in itertools.product((50, 60, 64), (0.3, 0.7)):
            held = h41.couple(age, 52, 98_325, 33_333.33, 0.025, share)
            with self.subTest(age=age, share=share):
                self.assertEqual(h41.plan(held).figures, h41.plan(h41.with_sources(held, {h41.FIGURE: h41.NO_LIMIT})).figures)
                for period in facts.plan_facts(held).years:
                    self.assertEqual(period.deferral, min(max(0, period.wages), 33_333.33 * period.cpi))

    def test_every_kind_of_household(self) -> None:
        """Ages about each edge, pay, requests, shares, deaths and prices together: every year is the reference's."""
        above = 0
        for age, salary, request, inflation in itertools.product((48, 58, 61, 63), (60_000, 240_000), (40_000, 90_000), (-0.01, 0.025, 0.06)):
            for held in (h41.earner(age, salary, request, inflation, r13=0.01), h41.couple(age, 49, salary, request, inflation, 0.35),
                         h41.couple(age, 61, salary, request, inflation, 0.8, r54=age + 1),
                         h41.couple(age, 60, salary, request, inflation, r11=1)):
                with self.subTest(age=age, salary=salary, request=request, inflation=inflation, household=held.values[137]):
                    found = h41.plan(held)
                    self.assertEqual(h41.off(held, found), {})
                    above += sum(found.ledger(field, 2027) > 0 for field in h41.EXCESS)
        self.assertGreater(above, 80)


UNUSABLE: tuple[tuple[str, Any, str], ...] = tuple(
    (cell, value, said) for cell in FIGURES
    for value, said in ((None, h41.MISSING), ('8500', h41.MISSING), (0, h41.NOT_POSITIVE), (-500, h41.NOT_POSITIVE)))


class Table(unittest.TestCase):
    """The figures on ``Tax_Tables`` and what is said of an entry that cannot be used."""

    def test_the_figures_are_the_published_ones(self) -> None:
        """The block holds the figures that the contribution policy keeps in cents, and its note says which of them are used."""
        block, published = law_sources.BLOCKS['contribution_limits'], published_limits(2027)
        self.assertEqual(tuple(block.figures[cell] for cell in FIGURES),
                         (published.standard_catch_up_cents / 100, published.age_60_to_63_catch_up_cents / 100))
        self.assertIn('both catch-up limits', block.notes[0])

    def test_a_figure_that_cannot_be_used_is_refused(self) -> None:
        """A blank, a text and a figure that is not above 0 stop every plan and name the cell, whatever the age."""
        for held in (h41.earner(36, 98_325, 30_750), h41.earner(61, 98_325, 30_750), c1.household(1960)):
            for cell, figure, said in UNUSABLE:
                with self.subTest(cell=cell, figure=figure), self.assertRaisesRegex(ValueError, f'^{re.escape(f"Tax_Tables!{cell} {said}")}$'):
                    c1.model(h41.with_sources(held, {cell: figure}))

    def test_the_limits_are_checked_before_the_step(self) -> None:
        """With several figures wrong the first in the order C413, C414, C415, B421 is named."""
        held = h41.earner(61, 98_325, 30_750)
        for number, cell in enumerate(ORDER):
            with self.subTest(first=cell), self.assertRaisesRegex(ValueError, f'^Tax_Tables!{cell} needs a number above 0'):
                c1.model(h41.with_sources(held, dict.fromkeys(ORDER[number:], 0)))

    def test_the_reference_figures_change_nothing(self) -> None:
        """No year reads the 2026 column, and it may be blank."""
        held = h41.earner(61, 98_325, 60_000, 0.025)
        for figure in (None, 1.0):
            self.assertEqual(h41.plan(h41.with_sources(held, {'B414': figure, 'B415': figure})).view.values, h41.plan(held).view.values)


class Written(unittest.TestCase):
    """The two ledger fields the unit fills, in the Python view."""

    def test_the_fields_are_written(self) -> None:
        """Every plan year shows both amounts of the year, whatever the age, in work and after it."""
        self.assertFalse(FILLED & set(ledger.STAGED))
        for held in (h41.earner(36, 98_325, 30_750), h41.earner(61, 98_325, 30_750, r10=62)):
            found = h41.plan(held)
            self.assertEqual([limits_of(found, year) for year in range(2027, 2031)], ['25500 8500 11750'] * 4)
            self.assertEqual([found.ledger(field, 2026) for field in CATCH_UPS], [None, None])
        self.assertEqual(limits_of(h41.plan(h41.earner(36, 98_325, 30_750, 0.1)), 2028), ' '.join(h41.HAND['h41.limits_at_1.1'].split()[:3]))


class SavedPlan(unittest.TestCase):
    """The Python reader of a saved workbook."""

    def test_a_capped_year_with_a_catch_up_is_read(self) -> None:
        """A saved engine run of someone of 61 in 2027 who asks for more than the larger limit is read, to the end of their work."""
        found, read = h41.read_back({8: 1966, 10: 65, h41.SALARY: 150_000, h41.REQUEST: 60_000})
        self.assertEqual([year.projection[h41.SAVED_COLUMN] for year in read.years], [found.ledger(h41.SAVED, year) for year in c1.years(found)])
        # With prices of 2.5%: 25,500 + 11,750 at 61, 26,000 + 11,750, 26,500 + 12,250, and 27,000 + 9,000 at 64.
        self.assertEqual([year.projection[h41.SAVED_COLUMN] for year in read.years[:5]], [37_250, 37_750, 38_750, 36_000, 0])


def cases() -> dict[str, PlanInputs]:
    """Return the plans both engines price: each age, two earners, one earner, survivors, the index, sales and the plan that moves."""
    return {
        **{f'h42-age-{age}': h41.earner(age, 200_000, 50_000, 0.025) for age in EDGES},
        'h42-joint': h41.couple(52, 45, 300_000, 60_000), 'h42-joint-share': h41.couple(58, 62, 240_000.37, 110_000.11, 0.0196, 0.35),
        'h42-one-earner': h41.couple(45, 61, 300_000, 60_000, 0.02, r11=1),
        'h42-survivor': h41.couple(59, 45, 300_000, 90_000, 0.1, r54=59), 'h42-dead-older': h41.couple(47, 61, 300_000, 90_000, r54=47),
        'h42-prices-fall': h41.earner(59, 200_000, 60_000, -0.1), 'h42-retires': h41.earner(62, 98_325, 60_000, 0.03, r10=64),
        'h42-sells': h41.earner(55, 98_325, 60_000, 0.025, r36=95_000, r25=400_000, r51=100_000),
        **{name: python_baseline_model.inputs(baseline.read(name)) for name in ('audit-age-excess', 'texas-example')},
    }


class InCalc(written_rows.LedgerInCalc):
    """The rule in the VBA engine and the check of its sheet reader, in LibreOffice."""

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every ledger value of each case is Python's by hex, with the unused rows filled in and the two new fields written."""
        numbers = {written_rows.NAMES.index(field) + 1: field for field in FILLED}
        for name, held in cases().items():
            entries = {**c1.STAGED_ENTRIES, **(c1.JOINT_ENTRIES if held.values[137] == 'Joint' else {})}
            with self.subTest(name=name):
                found = self.compare(name, h5b.changed(held, entries), (None,))
                self.assertEqual({field for number, field in numbers.items() if number not in {key[3] for key in found}}, set())

    def test_the_sheet_reader_names_the_cell(self) -> None:
        """The workbook's reader stops on a figure that cannot be used, in Python's words, and names a text as any other cell."""
        probes = [reader.Probe(f'{cell}-{figure}', 'Tax_Tables', {cell: figure}, f'Tax_Tables!{cell} {said}', f'Tax_Tables!{cell} {said}')
                  for cell, figure, said in UNUSABLE if not isinstance(figure, str)]
        probes += [reader.Probe(f'from-{cell}', 'Tax_Tables', dict.fromkeys(ORDER[number:], 0), '', f'Tax_Tables!{cell} {h41.NOT_POSITIVE}')
                   for number, cell in enumerate(ORDER)]
        probes += [reader.Probe(f'text-{cell}', 'Tax_Tables', {cell: '8500'}, '', f'Expected a number at Tax_Tables!{cell}') for cell in FIGURES]
        live.exercise(engine_candidate_workbook.candidate(), self.folder.parent / 'refused', cases=probes)


class Movement(chain.ChainTests):
    """What the unit moves, held to the figures typed here and to the reference."""

    TASK = 'cp5-h4-2'
    MOVED = {'households': {'audit-age-excess': 2041}, 'price_paths': {'audit-age-excess': None}, 'checks': {'age/excess': None}}
    # The person is 50 in 2041 and asks for 50,000 in prices of 2026, with inflation of 2.5%. 1.025 ** 14 is 1.4130, so the
    # limit is 25,500 and 21 steps, and the catch-up 8,500 and 7 steps: 36,000 + 12,000. In 2050, the last year of work,
    # 1.025 ** 23 is 1.7646: 38 steps and 12 steps, which is 44,500 + 14,500 of the 90,436.30 asked for.
    CAUSES = (
        chain.Cause('households', 'audit-age-excess', 'The first year of the catch-up', 2041,
                    {h41.EXCESS[0]: 24_414.91, h41.LIMIT: 36_000, CATCH_UPS[0]: 12_000, CATCH_UPS[1]: 16_250}),
        chain.Cause('households', 'audit-age-excess', 'The last year of work', 2050,
                    {h41.EXCESS[0]: 31_436.30, h41.LIMIT: 44_500, CATCH_UPS[0]: 14_500}))
    FACTS = frozenset(('deferral', 'cash_income', 'deferral_by_owner', 'contribution_limits'))
    # The person was within the limits from 50 on, and is above them now. The smaller saving also moves a later year's tested income.
    FILLED = FILLED | {h41.EXCESS[0], h41.STATUS[0], h5b.TESTED}
    EDITS = {
        # The note of row 11 says who the sole earner is.
        'literals': {'Inputs': ('G11',), 'Plan Inputs': ('G19',), 'Tax_Tables': ('A426',), 'Year_Policy': ('EQ3', 'ER3')},
        'looks': {'Year_Policy': ('sheetData',)},
        'modules': {
            'EngineFactFields': ('(end)',),
            'EngineFacts': ('(declarations)', '(order)', 'ContributionLimits', 'OwnerCatchUp', 'OwnerSaving', 'OwnerSavings', 'SavingStatus',
                            'YearFacts'),
            'EngineKernel': ('EngineKernel_Policy',),
            'EngineLedger': ('DecisionRows', 'EngineLedger_PolicyRow'),
            'EngineSheetRead': ('ReadBaseArea',)},
    }
    UNUSED = h41.Movement.UNUSED

    def reference(self, plan: chain.Recorded, year: int) -> Mapping[str, float]:
        """The excess of each person and the limits of a year by the reference. The record holds no saving."""
        found, now = h41.reference(plan.inputs.values, plan, year), h41.limits(plan.inputs.values, plan.opening, year)
        return {**{field: found[field] for field in (*h41.EXCESS, h41.LIMIT)},
                **dict(zip(CATCH_UPS, (float(now.catch_up), float(now.catch_up_60_63)), strict=True))}

    def test_chain_is_the_engine_now(self) -> None:
        """(a, b) The base and every unit's moves are, by hex, what this tree gives in every population."""
        self.hold_the_engine()

    def test_only_the_named_plans_move(self) -> None:
        """(c) Exactly this plan, these facts and new fields move."""
        self.hold_the_named_plans()

    def test_the_first_moved_year(self) -> None:
        """(d) The plan moves in the year typed here, to the figures typed here."""
        self.hold_each_cause()

    def test_every_moved_year_is_the_reference(self) -> None:
        """(e) In every year of the plan the excess and the limits are the reference's, and the year's cash adds up."""
        self.hold_the_reference()

    def test_unused_inputs_change_no_figure(self) -> None:
        """(f) An input or law block no rule uses yet gives the same figures blank and with a value."""
        self.hold_the_unused_inputs()

    def test_only_the_named_edits(self) -> None:
        """(g) The cells and VBA procedures that change are those typed here."""
        self.hold_the_named_edits()

    def test_the_example_keeps_every_result(self) -> None:
        """No scenario of the example moves, in its base plan or in its market trials: only the new fields are filled."""
        for name in h41.READINGS:
            with self.subTest(reading=name):
                entry = self._moved()['readings'][name]
                self.assertEqual(entry['status'], 'words')
                self.assertEqual({field.removeprefix('view.') for field in entry['fields']} - FILLED, set())


if __name__ == '__main__':
    unittest.main()
