"""Task cp5-h7-a: required withdrawals start at the age the law sets, and the chain that holds what policy units change.

The rule: the owner of the traditional account is born in the opening year less the age they reach in it. The law blocks of
``Tax_Tables`` give the start age of that birth year, and a person may enter another in ``Inputs`` row 67. From the start
age on, a year's required withdrawal is the opening traditional balance over the Uniform Lifetime divisor of the age.

``Rule`` holds that in the Python engine against ``reference/rmd.py`` and the hand figures of ``reference/worked_cases.json``.
``Written`` holds the ledger fields the unit fills, ``Notices`` what a person is told. ``Movement`` holds this unit's part of
the policy movement chain (``policy_moves`` says what that is). ``Chain`` holds the chain itself: its files, who may write
them, and that a figure, a formula or a procedure out of place is seen.
"""
from __future__ import annotations

import copy
import json
import re
import unittest
from collections import Counter
from collections.abc import Mapping
from dataclasses import replace
from fractions import Fraction
from functools import cache
from pathlib import Path
from types import MappingProxyType
from typing import Any
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

import audit_cases
import cp4_gate as gate
import engine_parity as parity
import law_sources
import plan_notices
import policy_moves as chain
import precision_moves as moves
import precision_record
import python_baseline as baseline
import python_baseline_model
import saved_ledger
import test_written_rows as written_rows
from policy_reference import LAW, rmd
from reader_refusal_census_cases import START_AGE
from risk_engine import facts, ledger
from risk_engine.ledger import PROJECTION_RMD_REQUIRED as RMD
from risk_engine.plan_inputs import PlanInputs, ScenarioError, load_plan_inputs
from workbook_recalc import recalculate

ROOT = Path(__file__).resolve().parents[1]
HAND = json.loads((ROOT / 'tests' / 'reference' / 'worked_cases.json').read_text(encoding='utf-8'))
BASE_SHA256 = 'f772d07906e84004694f921cd422b19ac5c1febad29ea37e119cc255ffeaf9f9'
EXAMPLE = baseline.EXAMPLE


START_AGE_ROW, TRADITIONAL_ROW, OPENING_YEAR = 67, 26, 2026
REQUIRED, FORCED = 'projection.rmd_required', 'projection.forced_distributions'
WITHDRAWN = 'projection.traditional_withdrawal'
STATUTORY, USED, BASIS = ('projection.rmd_start_age_statutory', 'projection.rmd_start_age_used', 'projection.rmd_start_age_basis')
DIVISOR = 'year_policy.rmd_divisor'


@cache
def _entered(entries: tuple[tuple[int, Any], ...]) -> PlanInputs:
    """Load a household from its entries, as typed."""
    return saved_ledger.plan_inputs(chain.record_of(f'h7-a {entries}', dict(entries)))


def household(birth_year: int, entered: Any = None, **changes: Any) -> PlanInputs:
    """Return the inputs of a Texas household of the cohort cases, with a blank or an entered start age."""
    held = _entered(tuple(sorted(chain.born(birth_year, **changes).items())))
    return replace(held, values=MappingProxyType({**held.values, START_AGE_ROW: entered}))


@cache
def _plan(birth_year: int, entered: Any, changes: tuple[tuple[str, Any], ...]) -> chain.Priced:
    """Price such a household."""
    inputs = household(birth_year, entered, **dict(changes))
    return chain.price(chain.NativeAnnualModel.from_facts(inputs, facts.plan_facts(inputs)))


def plan(birth_year: int, entered: Any = None, **changes: Any) -> chain.Priced:
    """Price such a household once in a test run."""
    return _plan(birth_year, entered, tuple(sorted(changes.items())))


def years(found: chain.Priced) -> range:
    """Return the plan years after the opening year."""
    return range(found.opening + 1, found.opening + 1 + found.view.rows)


def first_due(found: chain.Priced) -> int | None:
    """Return the first year with a required withdrawal."""
    return next((year for year in years(found) if found.ledger(REQUIRED, year) > 0), None)


class Rule(unittest.TestCase):
    """The start age, the divisor and the amount, in the Python engine."""

    def start_of(self, birth_year: int, entered: Any = None) -> str:
        """Write the start age of a household as the hand figures do."""
        found = facts.rmd_start(household(birth_year, entered, r53=125))
        return f'{found.age} {found.basis}, first due {birth_year + found.age}'

    def test_start_age_by_birth_year(self) -> None:
        """Every birth year from 1940 to 1975, blank or with an entered age, starts as the reference and the hand figures say."""
        for birth in (1948, 1950, 1951, 1958, 1959, 1960):
            with self.subTest(birth=birth):
                self.assertEqual(self.start_of(birth), HAND[f'h7a.start.born_{birth}'])
        compared = 0
        for birth in range(1940, 1976):
            for entered in (None, 72, 73, 74, 75, 76, 120):
                with self.subTest(birth=birth, entered=entered):
                    self.assertEqual(tuple(facts.rmd_start(household(birth, entered, r53=125))), tuple(rmd.start(LAW, birth, entered)))
                    compared += 1
        self.assertEqual(compared, 36 * 7)

    def test_first_three_withdrawals(self) -> None:
        """Born in 1954 with $1,000,000: withdrawals begin in 2027, and with 75 entered in 2029, by the hand figures."""
        for entered, label in ((None, 'h7a.born_1954'), (75, 'h7a.born_1954_entered_75')):
            found = plan(1954, entered)
            for year in (2027, 2028, 2029):
                with self.subTest(entered=entered, year=year):
                    figure = float(HAND[f'{label}.{year}'])
                    self.assertAlmostEqual(found.ledger(REQUIRED, year), figure, delta=0.005)
                    self.assertEqual(found.ledger(FORCED, year), found.ledger(REQUIRED, year))
                    self.assertGreaterEqual(found.ledger(WITHDRAWN, year), found.ledger(FORCED, year))
        # The withdrawal of a year is on that year's opening balance, in every year of the plan.
        found = plan(1954)
        for year in years(found):
            opening = found.ledger('projection.traditional_balance', year - 1)
            self.assertAlmostEqual(found.ledger(REQUIRED, year), opening / float(rmd.divisor(LAW, year - 1954)), delta=1e-8)

    def test_provisional_1959_and_1960(self) -> None:
        """Born in 1959 the start is 73 and provisional, in 1960 it is 75 and law, each from its own first year."""
        for birth, year, age, basis, divisor in ((1959, 2032, 73, 'Provisional', 26.5), (1960, 2035, 75, 'Law', 24.6)):
            with self.subTest(birth=birth):
                found = plan(birth)
                self.assertEqual(first_due(found), year)
                self.assertEqual((found.ledger(STATUTORY, year), found.ledger(USED, year), found.ledger(BASIS, year)), (age, age, basis))
                self.assertEqual((found.ledger(DIVISOR, year - 1), found.ledger(DIVISOR, year)), (0, divisor))
        # The status is a figure of the block: a settled law moves the label and nothing else.
        held = household(1959)
        settled = replace(held, sources=MappingProxyType({**held.sources, 'B525': 0}))
        self.assertEqual(tuple(facts.rmd_start(settled)), (73, 73, 'Law'))
        self.assertEqual(facts.plan_facts(settled), facts.plan_facts(held))

    def test_spouse_owner(self) -> None:
        """The owner of the account sets the age: a spouse born in 1956 starts in 2029, the primary born in 1954 in 2027."""
        joint = {'r9': 70, 'r136': 'MO', 'r137': 'Joint'}
        for owner, label in ((2, 'spouse'), (1, 'primary')):
            with self.subTest(owner=owner):
                found = plan(1954, r97=owner, **joint)
                year = first_due(found)
                self.assertEqual(str(year), HAND[f'h7a.joint_{label}_owner.first_year'])
                assert year is not None
                self.assertEqual(found.ledger(DIVISOR, year), 26.5)
        # After the owner's death the owner's own schedule goes on.
        found = plan(1954, r97=2, r54=72, **joint)
        self.assertEqual((first_due(found), found.ledger('projection.household_profile', 2029)), (2029, 'Survivor'))

    def test_override_and_restore(self) -> None:
        """An entered age is used and named; the law's own age typed in gives every figure of a blank; a blank again restores it."""
        blank, same, later, sooner = plan(1954), plan(1954, 73), plan(1954, 75), plan(1960, 73)
        self.assertEqual((blank.figures, blank.view), (same.figures, same.view))
        self.assertEqual([found.ledger(BASIS, 2027) for found in (blank, same, later, sooner)],
                         ['Law', 'Law', 'Hypothetical', 'Hypothetical'])
        self.assertEqual([first_due(found) for found in (blank, same, later, sooner)], [2027, 2027, 2029, 2033])
        self.assertEqual((later.ledger(STATUTORY, 2027), later.ledger(USED, 2027)), (73, 75))
        # A float that is a whole number is one, and an age beyond the plan starts nothing.
        self.assertEqual(facts.rmd_start(household(1954, 75.0)), facts.rmd_start(household(1954, 75)))
        self.assertIsNone(first_due(plan(1954, 120)))
        # The entry is part of the plan's fingerprint, so the result of one is stale for the other.
        digests = {self.visible(cell).digest for cell in (None, 73, 75)}
        self.assertEqual((len(digests), self.visible(None).digest in digests), (3, True))

    def test_a_replaced_entry_is_stale_until_calculated(self) -> None:
        """Enter 75, replace it with the law's own 73, erase it and enter 75 again: each step makes the last result stale.

        The notice goes with the 75 and returns with it, and the figures of 73 are those of a blank by hex.
        """
        steps = (75, 73, None, 75)
        prints = [self.visible(value).digest for value in steps]
        self.assertTrue(all(before != after for before, after in zip(prints, prints[1:])))
        self.assertEqual(prints[0], prints[3])
        words = [notice(1, 1954, value, 2050) for value in steps]
        self.assertTrue(words[0].startswith('You entered RMD start age 75.'), words[0])
        self.assertEqual((words[1], words[2], words[3]), ('', '', words[0]))
        priced = [plan(1954, value) for value in steps]
        self.assertEqual(priced[1].figures, priced[2].figures)
        self.assertNotEqual(priced[0].figures, priced[1].figures)

    def visible(self, value: Any) -> PlanInputs:
        """Read the build of this tree with a start age in scenario 1."""
        cell = gate.entry_cell(START_AGE_ROW, 1)
        assert cell is not None
        return gate.read_example(gate.authored(), '1', {cell: value}).inputs

    def test_refused_overrides(self) -> None:
        """An age that is not whole, or outside 72 to 120, and a text are refused by the visible cell; 72 and 120 are accepted."""
        cell = gate.entry_cell(START_AGE_ROW, 1)
        assert cell is not None
        for value in (71, 72.5, 121, 0, 'at 75', True):
            with self.subTest(value=value), self.assertRaisesRegex(ScenarioError, re.escape('!'.join(cell))):
                self.visible(value)
        self.assertEqual([self.visible(value).values[START_AGE_ROW] for value in (72, 120, None, '')], [72, 120, None, None])
        # The engine repeats the status of Inputs only if it knows the text, so both must have it to the last character.
        said = f'"{START_AGE}"'
        self.assertIn(said, chain.now('formulas')['Inputs']['B71'][''])
        self.assertIn(said, (ROOT / 'tools/vba/engine/EngineSheetRead.bas').read_text('ascii'))
        # A v1.7.0 file has the entry on its own cell.
        with self.assertRaisesRegex(ScenarioError, 'D74|D67'):
            overrides = chain.record_of('refused', {START_AGE_ROW: 71})['entered']['overrides']
            load_plan_inputs(baseline.published_workbook(), overrides=overrides)

    def test_a_law_figure_that_cannot_be_used_is_refused(self) -> None:
        """A figure of the two law blocks that is missing or makes no sense stops the plan and names its cell."""
        held = household(1954)
        for cell, value in (('D522', None), ('D522', 73.5), ('D522', 71), ('D522', 121), ('C522', None),
                            ('B525', None), ('B525', 2), ('B535', None), ('B535', 0)):
            with self.subTest(cell=cell, value=value):
                birth = 1959 if cell == 'B525' else 1954
                held = household(birth, None if cell != 'B535' else 72)
                changed = replace(held, sources=MappingProxyType({**held.sources, cell: value}))
                with self.assertRaisesRegex(ValueError, f'Tax_Tables!{cell}'):
                    facts.plan_facts(changed)
        with self.assertRaisesRegex(ValueError, 'Tax_Tables!'):
            facts.plan_facts(replace(held, sources=MappingProxyType({})))

    def test_birth_years_that_overlap_or_leave_a_gap_are_refused(self) -> None:
        """Each range of birth years starts the year after the one above it ends. Any other table stops every plan, by the cell."""
        after = 'Tax_Tables!{} needs the year after Tax_Tables!{}.'
        whole = 'Tax_Tables!{} needs a whole year that is not before the first birth year of its row.'
        for cell, value, said in (
                ('C521', 1960, after.format('B522', 'C521')), ('C521', 1949, after.format('B522', 'C521')),
                ('B522', 1950, after.format('B522', 'C521')), ('B522', 1955, after.format('B522', 'C521')),
                ('C522', 1950, whole.format('C522')), ('C522', 1959, after.format('B523', 'C522')),
                ('C523', 1958, whole.format('C523')), ('C523', 1959.5, whole.format('C523')),
                ('B524', 1959, after.format('B524', 'C523')), ('B524', 1961, after.format('B524', 'C523')),
                ('C521', 1950.5, whole.format('C521')), ('B523', None, 'Tax_Tables!B523 needs a number.')):
            for birth in (1949, 1954, 1959, 1970):
                held = household(birth)
                with self.subTest(cell=cell, value=value, birth=birth), self.assertRaisesRegex(ValueError, f'^{re.escape(said)}$'):
                    facts.plan_facts(replace(held, sources=MappingProxyType({**held.sources, cell: value})))
        # A change of the law that moves a border moves both of its cells.
        held = household(1954)
        moved = replace(held, sources=MappingProxyType({**held.sources, 'C521': 1955, 'B522': 1956}))
        self.assertEqual(facts.rmd_start(moved).age, 72)

    def test_no_literal_divisor(self) -> None:
        """Every divisor comes from a cell of Tax_Tables: age 72 from the block, 73 to 120 from the table above it."""
        for path in sorted((ROOT / 'tools' / 'risk_engine').glob('*.py')) + sorted((ROOT / 'tools' / 'vba' / 'engine').glob('*.bas')):
            code = '\n'.join(line for line in path.read_text(encoding='utf-8').splitlines() if not line.lstrip().startswith(("'", '#')))
            self.assertIsNone(re.search(r'\b27\.4\b|\b274\b', code), path.name)
        held = household(1954, 72, r53=125, r8=70, r9=70, r10=70)
        divisors = {year.owner_age: year.rmd_divisor for year in facts.plan_facts(held).years}
        self.assertEqual({age: found for age, found in divisors.items() if age >= 72},
                         {age: float(rmd.divisor(LAW, age)) for age in range(72, 126)})
        for cell, age in (('B535', 72), ('B99', 73), ('B131', 105), ('H99', 106), ('H113', 125)):
            source = 'sources' if cell == 'B535' else 'law'
            table = MappingProxyType({**getattr(held, source), cell: 7.5})
            moved = {year.owner_age: year.rmd_divisor for year in facts.plan_facts(replace(held, **{source: table})).years}
            with self.subTest(cell=cell):
                self.assertEqual(moved[age], 7.5)
                self.assertEqual({old for old in divisors if old < 120 and moved[old] != divisors[old]}, {age} - {125})


class Written(unittest.TestCase):
    """The four ledger fields the unit fills, in the Python view."""

    def test_the_fields_are_written(self) -> None:
        """The two ages and the basis stand in the opening row and every year, the divisor in every year, 0 where none is due."""
        from risk_engine import ledger
        self.assertFalse({STATUTORY, USED, BASIS, DIVISOR} & set(ledger.STAGED))
        found = plan(1954, 75)
        for year in (found.opening, *years(found)):
            with self.subTest(year=year):
                self.assertEqual((found.ledger(STATUTORY, year), found.ledger(USED, year), found.ledger(BASIS, year)),
                                 (73, 75, 'Hypothetical'))
        self.assertEqual([found.ledger(DIVISOR, year) for year in years(found)],
                         [float(rmd.divisor(LAW, year - 1954)) if year - 1954 >= 75 else 0 for year in years(found)])


# A plan of the notice table: owner, birth year, entered age, last plan year; what the workbook says and whether it is an estimate.
NOTICES: tuple[tuple[int, int, int | None, int, str, int], ...] = (
    (1, 1954, None, 2050, '', 0),
    (1, 1954, 73, 2050, '', 0),
    (1, 1959, None, 2050, 'Your RMD start age is an estimate. Final IRS rules do not yet cover people born in 1959. '
                          'This plan uses 73, from 2032.', 1),
    (2, 1959, 73, 2050, "Your spouse's RMD start age is an estimate. Final IRS rules do not yet cover people born in 1959. "
                        'This plan uses 73, from 2032.', 1),
    # The plan ends before the first withdrawal, or in its year.
    (1, 1959, None, 2030, '', 0),
    (2, 1959, 73, 2031, '', 0),
    (1, 1959, None, 2032, 'Your RMD start age is an estimate. Final IRS rules do not yet cover people born in 1959. '
                          'This plan uses 73, from 2032.', 1),
    # An entered age replaces the estimate, so the plan uses none; the law's 73 is still one.
    (1, 1959, 75, 2050, 'You entered RMD start age 75. The law gives 73 for you (born 1959). '
                        'The 73 is an estimate: final IRS rules do not yet cover 1959. '
                        'This plan skips required withdrawals in 2032-2033.', 0),
    (2, 1959, 72, 2050, 'You entered RMD start age 72. The law gives 73 for your spouse (born 1959). '
                        'The 73 is an estimate: final IRS rules do not yet cover 1959. '
                        'This plan starts withdrawals 1 year early.', 0),
    (1, 1959, 75, 2030, 'You entered RMD start age 75. The law gives 73 for you (born 1959). '
                        'The 73 is an estimate: final IRS rules do not yet cover 1959.', 0),
    (1, 1954, 75, 2050, 'You entered RMD start age 75. The law gives 73 for you (born 1954). '
                        'This plan skips required withdrawals in 2027-2028.', 0),
    (2, 1953, 75, 2050, 'You entered RMD start age 75. The law gives 73 for your spouse (born 1953). '
                        'This plan skips required withdrawals in 2027.', 0),
    (1, 1954, 120, 2050, 'You entered RMD start age 120. The law gives 73 for you (born 1954). '
                         'This plan skips required withdrawals in 2027-2050.', 0),
    (1, 1949, 75, 2050, 'You entered RMD start age 75. The law gives 72 for you (born 1949).', 0),
    (1, 1960, 74, 2050, 'You entered RMD start age 74. The law gives 75 for you (born 1960). '
                        'This plan starts withdrawals 1 year early.', 0),
    (1, 1960, 72, 2050, 'You entered RMD start age 72. The law gives 75 for you (born 1960). '
                        'This plan starts withdrawals 3 years early.', 0),
    (1, 1990, 73, 2050, 'You entered RMD start age 73. The law gives 75 for you (born 1990).', 0),
)


def notice_facts(owner: int, birth: int, entered: int | None, last: int) -> plan_notices.StartAge:
    """Return the facts of the notice of such a plan, from the start-age rule of the Python engine."""
    found, law = (facts.rmd_start(household(birth, age, r53=125)) for age in (entered, None))
    return plan_notices.StartAge(owner, birth, found.law_age, found.age, found.basis, law.basis == 'Provisional', OPENING_YEAR, last)


def notice(owner: int, birth: int, entered: int | None, last: int) -> str:
    """Return the notice of such a plan from the Python side."""
    return plan_notices.text(notice_facts(owner, birth, entered, last))


class Notices(unittest.TestCase):
    """What a person is told, and where."""

    def test_the_words(self) -> None:
        """Each kind of plan has the words typed here: none for a settled law, and never a year that is not in the plan."""
        for owner, birth, entered, last, words, estimates in NOTICES:
            with self.subTest(owner=owner, birth=birth, entered=entered, last=last):
                self.assertEqual(notice(owner, birth, entered, last), words)
                self.assertEqual(plan_notices.estimates(notice_facts(owner, birth, entered, last)), estimates)

    def test_every_notice_fits(self) -> None:
        """No notice is longer than the two lines it has, and no literal of the formula is over Excel's 255 characters."""
        longest = max(len(notice(owner, birth, entered, 2099)) for owner in (1, 2) for birth in range(1940, 1980)
                      for entered in (None, *range(72, 121)))
        self.assertLessEqual(longest, 200)
        for text in plan_notices.cells().values():
            self.assertLessEqual(max(map(len, re.findall(r'"([^"]*)"', text)), default=0), 255)

    def test_where_it_is_shown(self) -> None:
        """The notice stands beside its input, on page 1 of Summary and at the head of Annual Detail and Risk Results."""
        build = chain.now('formulas')
        cell = gate.entry_cell(START_AGE_ROW, 1)
        assert cell is not None
        self.assertEqual(build['Plan Inputs'][f'H{cell[1][1:]}'][''], 'Inputs!B155')
        for sheet, place in (('Summary', 'B14'), ('Annual Detail', 'B4'), ('Risk Results', 'B5')):
            self.assertIn('Inputs!$B$160', build[sheet][place][''])
        self.assertIn('B155', build['Inputs']['F160'][''])
        self.assertIn('estimates are in use. See the notes beside the inputs.', build['Plan Inputs']['A3'][''])
        for place, text in plan_notices.cells().items():
            if text.startswith('='):
                self.assertEqual(build['Inputs'][place][''], text[1:])

    def test_a_blank_reaches_the_plan_as_a_blank(self) -> None:
        """The selector of row 67 keeps an empty entry empty: 0 is a wrong age, and a blank asks for the law's."""
        self.assertIn('""', chain.now('formulas')['Inputs']['D67'][''])
        self.assertIsNone(gate.example('1').inputs.values[START_AGE_ROW])

    def test_varying_new_inputs_are_counted(self) -> None:
        """The count of inputs that differ between scenarios on Planning Metrics takes in rows 143 to 153."""
        build = chain.now('formulas')
        self.assertIn('$H$143:$H$153,"VARIES"', build['Planning Metrics']['B50'][''])
        for row in range(143, 154):
            self.assertIn('"VARIES"', build['Inputs'][f'H{row}'][''])

    def test_every_input_of_a_scenario_is_counted_once(self) -> None:
        """State, filing status and past tax returns count too: each row after the name that reads a scenario's entry is in one range."""
        build = chain.now('formulas')
        ranges = {(int(first), int(last)) for first, last in re.findall(r'\$[A-Z]\$(\d+):\$[A-Z]\$(\d+)', build['Planning Metrics']['B50'][''])}
        entries = [row for row in range(8, 154) if "'Plan Inputs'!$D$" in build['Inputs'].get(f'D{row}', {}).get('', '')]
        self.assertTrue({136, 137, 138, 139, 140, 141} <= set(entries))
        self.assertEqual([row for row in entries if sum(first <= row <= last for first, last in ranges) != 1], [])

    def test_the_words_for_birth_years(self) -> None:
        """Two texts of a wrong age speak of the birth years a person enters."""
        texts = ' '.join(text for cells in chain.now('formulas').values() for places in cells.values() for text in places.values())
        self.assertNotIn('Check both ages,', texts)
        self.assertNotIn('must be at least your current age', texts)


# Valid entries, none of them a default, for the rows that no rule uses yet.
STAGED_ENTRIES: Mapping[int, Any] = {143: 2, 144: 0.35, 145: 0.15, 152: 91_000}
JOINT_ENTRIES: Mapping[int, Any] = {146: 21_000, 147: 64, 153: 47_000}


class InCalc(written_rows.LedgerInCalc):
    """The rule in the VBA engine, and the notice formulas, in LibreOffice."""

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every ledger value of each cohort, owner and entry is Python's by hex, with the unused rows filled in."""
        joint = {'r9': 70, 'r136': 'MO', 'r137': 'Joint'}
        cases: dict[str, PlanInputs] = {
            **{f'h7a-{birth}': household(birth) for birth in (1950, 1954, 1959, 1960)},
            **{f'h7a-1954-entered-{age}': household(1954, age) for age in (73, 75, 120)},
            'h7a-1960-entered-73': household(1960, 73),
            'h7a-spouse-owner': household(1954, r97=2, **joint),
            'h7a-owner-dies': household(1954, r97=2, r54=74, **joint),
            'h7a-primary-owner-dies': household(1954, r97=1, r54=74, **joint),
            'h7a-default75': python_baseline_model.inputs(baseline.read('audit-cohort-default75')),
        }
        blank: dict[tuple[int, ...], float] = {}
        for name, held in cases.items():
            entries = {**STAGED_ENTRIES, **(JOINT_ENTRIES if held.values[137] == 'Joint' else {})}
            with self.subTest(name=name):
                found = self.compare(name, replace(held, values=MappingProxyType({**held.values, **entries})), (None,))
                for field in (STATUTORY, USED, BASIS, DIVISOR):
                    self.assertIn(written_rows.NAMES.index(field) + 1, {key[3] for key in found}, field)
                if name == 'h7a-1954':
                    blank = found
                if name == 'h7a-1954-entered-73':
                    self.assertEqual({key: value.hex() for key, value in found.items()},
                                     {key: value.hex() for key, value in blank.items()})

    def test_the_notice_formulas_give_the_words(self) -> None:
        """The cells of Inputs give the words and the count of each plan of the table, and nothing for a wrong entry.

        The check of the entry, as the build has it, accepts each of those plans, blank or with an age, and refuses a wrong one.
        """
        assert parity.SOFFICE is not None
        refused = chain.now('formulas')['Inputs']['B71'][''].split(',"Enter a whole age from 72 to 120', 1)[0].rsplit('IF(NOT(IFERROR(', 1)[1]
        book = Workbook()
        tables = book.active
        assert tables is not None
        tables.title = 'Tax_Tables'
        for place, figure in law_sources.FIGURES.items():
            tables[place] = figure
        wrong: tuple[tuple[int, Any, Any, int, str, int], ...] = (
            (1, 1954, 71, 2050, '', 0), (1, 1954, 72.5, 2050, '', 0), (1, 1954, 121, 2050, '', 0), (1, 1954, 'x', 2050, '', 0),
            (1, 'x', 75, 2050, '', 0), (3, 1954, 75, 2050, '', 0), (1, 1954, '=1/0', 2050, '', 0))
        plans = (*NOTICES, *wrong)
        for place, (owner, birth, entered, last, _, _) in enumerate(plans):
            sheet = book.create_sheet(f'Case {place}')
            # The other person is 40, so a formula that reads the wrong age gives other words.
            ages = {owner: OPENING_YEAR - birth if isinstance(birth, int) else birth}
            sheet['B8'], sheet['B9'] = ages.get(1, 40), ages.get(2, 40)
            opening_age = sheet['B8'].value
            sheet['B53'] = last - OPENING_YEAR + opening_age if isinstance(opening_age, int) else 90
            sheet['B67'], sheet['B97'], sheet['B130'] = '=""' if entered is None else entered, owner, OPENING_YEAR
            sheet['B4'], sheet['D67'], sheet['A1'] = 1, '=B67', f'=NOT(IFERROR({refused}'
            for address, content in plan_notices.cells().items():
                sheet[address] = content
        source = self.folder.parent / 'notices.xlsx'
        book.save(source)
        target = self.folder.parent / 'calculated'
        target.mkdir()
        found = load_workbook(recalculate(source, target, self.folder.parent / 'notice-profile', parity.SOFFICE, 120), data_only=True)
        for place, plan_case in enumerate(plans):
            with self.subTest(plan=plan_case[:4]):
                sheet = found[f'Case {place}']
                self.assertEqual((sheet['B155'].value or '', sheet['C155'].value), plan_case[4:])
                self.assertEqual(sheet['A1'].value, plan_case[2] in (71, 72.5, 121, 'x', '=1/0'))


class Movement(chain.ChainTests):
    """What this unit moves: the five plans whose owner was born from 1951 to 1959 and had no start age of their own."""

    TASK = 'cp5-h7-a'
    # The recorded household had the start age 75 v1.7.0 filled in for everyone. The four added ones never had one.
    MOVED = {
        'households': {'audit-cohort-default75': 2027},
        'added': {'x-mo-joint-cohort1956-spouse-owner': 2029, 'x-tx-single-cohort1953': 2027, 'x-tx-single-cohort1958': 2031,
                  'x-tx-single-cohort1959': 2032},
        'price_paths': {'audit-cohort-default75': None},
        'checks': {'cohort/default75': None},
    }
    # Nothing is drawn before the first required withdrawal, so $1,000,000 grows at 5.87215625% a year until then:
    # 1,000,000 x 1.0587215625^n / divisor, with n = 0, 0, 2, 4 and 5 and the divisor of age 73 (26.5) or 74 (25.5).
    CAUSES = (
        chain.Cause('households', 'audit-cohort-default75', 'born 1954: 73, not 75', 2027, {
            REQUIRED: 37735.85, WITHDRAWN: 37735.85, 'projection.taxable_savings_deposited': 43806.46}),
        chain.Cause('added', 'x-tx-single-cohort1953', 'born 1953: 73, not 75; 74 in the first plan year', 2027, {
            REQUIRED: 39215.69, WITHDRAWN: 39215.69}),
        chain.Cause('added', 'x-tx-single-cohort1958', 'born 1958: 73, not 75', 2031, {REQUIRED: 47411.22, WITHDRAWN: 47411.22}),
        chain.Cause('added', 'x-tx-single-cohort1959', 'born 1959: 73 for now, not 75', 2032, {
            REQUIRED: 50195.28, WITHDRAWN: 50195.28}),
        chain.Cause('added', 'x-mo-joint-cohort1956-spouse-owner', 'the spouse owns the account, born 1956: 73, not 75', 2029, {
            REQUIRED: 42297.79, WITHDRAWN: 42297.79}),
    )
    FACTS = frozenset({'rmd_divisor'})
    FILLED = frozenset({STATUTORY, USED, BASIS, DIVISOR})
    INPUTS = dict.fromkeys(('1', '2', '2 on detailed healthcare', '3'), ('inputs.values.67',))
    EDITS = {
        'formulas': {
            'Annual Detail': ('B4',), 'Risk Results': ('B5',), 'Summary': ('B14', 'E181', 'I181'), 'Plan Inputs': ('A3', 'H92'),
            'Planning Metrics': ('B50',),
            'Inputs': ('B71', *(f'H{row}' for row in range(143, 154)), *(f'{column}155' for column in 'BCDEFG'))},
        'literals': {
            'Inputs': ('A155', 'G67'), 'Plan Inputs': ('D92', 'E92', 'F92', 'G92'), 'Projection': ('DC3', 'DD3', 'DE3'),
            'Summary': ('F181',), 'Tax_Tables': ('B519', 'B533'), 'Year_Policy': ('FR3',)},
        'looks': {
            'Annual Detail': ('sheetData',), 'Projection': ('conditionalFormatting', 'sheetData'), 'Risk Results': ('sheetData',),
            'Summary': ('drawing', 'mergeCells', 'sheetData'), 'Year_Policy': ('conditionalFormatting', 'sheetData')},
        'modules': {
            'EngineFactFields': ('(end)',), 'EngineInputs': ('(declarations)',), 'EngineKernel': ('EngineKernel_Policy', 'ProjectRows'),
            'EngineFacts': ('(declarations)', '(order)', 'AccountOwner', 'Divisor', 'EngineFacts_StartAge', 'PrepareFacts', 'WholeStartAge',
                            'WithdrawalDivisors', 'WithdrawalStart', 'YearFacts'),
            'EngineLedger': ('DecisionRows', 'EngineLedger_PolicyRow', 'RowKinds', 'SharedRow'),
            'EngineLedgerFields': ('EngineLedgerFields_BlankStaged',),
            'EnginePlan': ('(declarations)', '(order)', 'EnginePlan_LoadBase', 'EnginePlan_Source', 'LoadSources', 'ReadPlanBlocks'),
            'EngineSheetRead': ('(order)', 'CheckDivisor', 'CheckFigures', 'CheckSources', 'CheckStartAge', 'CheckStartFigures',
                                'EngineSheetRead_BaseInputs', 'EngineSheetRead_PrepareBase', 'EngineSheetRead_PrepareMarket',
                                'LoadFigures', 'LoadSources', 'PlanBlank', 'ReadBaseArea', 'ReadLiterals', 'ReadPlanEntries',
                                'StartAgePlace'),
            'EngineWriter': ('ReportText',)},
    }
    UNUSED = ('hsa_coverage', 'hsa_share_before_medicare', 'hsa_share_with_medicare', 'spouse_benefit_amount', 'spouse_claim_age',
              'primary_benefit_basis', 'spouse_benefit_basis', 'primary_birth_month', 'spouse_birth_month',
              'primary_prior_sponsor_wages', 'spouse_prior_sponsor_wages', 'contribution_limits', 'medicare_surcharge',
              'social_security_claim_factors', 'earnings_test_exempt', 'senior_deduction')

    def reference(self, plan: chain.Recorded, year: int) -> Mapping[str, float]:
        """The start age and the withdrawal of a year, by the reference, on the balance the year before closed with."""
        held = plan.inputs.values
        birth = plan.opening - int(held[8] if held[97] == 1 else held[9])
        start = rmd.start(LAW, birth, held[START_AGE_ROW])
        opening = Fraction(held[TRADITIONAL_ROW] if year == plan.years[0] else plan.ledger('projection.traditional_balance', year - 1))
        due = float(rmd.required(LAW, year - birth, start.age, opening))
        # No moved plan has a series of equal payments, so the forced draw is the required one.
        return {STATUTORY: start.law_age, USED: start.age, REQUIRED: due, FORCED: due,
                DIVISOR: float(rmd.divisor(LAW, year - birth)) if year - birth >= start.age else 0.0}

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

    def test_only_a_stored_75_became_blank(self) -> None:
        """The one input read differently: 48 recorded households held 75 and are blank now, and the 4 that hold 73 keep it.

        Read as v1.7.0 recorded it, with its 75 and every HSA share at 100%, each household gives every figure of the base by hex.
        """
        entered = {name: (saved_ledger.plan_inputs(baseline.read(name)), chain.household_inputs(name))
                   for name in moves.names('households')}
        for name, (stored, now) in entered.items():
            with self.subTest(name=name):
                kept = {row: value for row, value in stored.values.items() if row != START_AGE_ROW}
                self.assertEqual({row: value for row, value in now.values.items() if row != START_AGE_ROW}, kept)
                self.assertEqual(replace(now, values=stored.values), stored)
        self.assertEqual(Counter((stored.values[START_AGE_ROW], now.values[START_AGE_ROW]) for stored, now in entered.values()),
                         {(75, None): 48, (73, 73): 4})
        for name in entered:
            with self.subTest(typed=name):
                with saved_ledger.any_claim_age():  # One plan was recorded with a claim age this release refuses.
                    found = chain.price(python_baseline_model.model(baseline.read(name), as_recorded=True))
                self.assertEqual(chain.plan_cells(found.figures), {field: steps for field, steps in chain.base()['households'][name].items()
                                                                  if not field.startswith('field.')})

    def test_the_audit_checks(self) -> None:
        """A corrected audit check has its right value now, any other what the chain holds, and the July 2026 record stays."""
        fixed = {(case['id'], check['cell']): check for case in audit_cases.load(audit_cases.RECORD)['cases']
                 for check in case['checks'] if check['status'] == 'fixed' and 'H7' in check['findings'] and check['cell'].startswith(f'{RMD.sheet}!{RMD.column}')}
        self.assertEqual(sorted(fixed), [('cohort/default75', f'{RMD.sheet}!{RMD.column}{row}') for row in (6, 7, 8)])
        found, held = chain.now('checks'), chain.chain()['checks']
        for (case, cell), check in fixed.items():
            with self.subTest(case=case, cell=cell):
                self.assertAlmostEqual(float.fromhex(found[case][cell]['']), check['correct'], delta=1e-8)
                self.assertNotEqual(chain.base()['checks'][case].get(cell), found[case][cell])
        self.assertEqual(found, held)
        # The tax of that case is another task's: the deduction for people of 65 or over (cp5-m1).
        tax = f"{RMD.sheet}!{ledger.BY_NAME['projection.current_year_tax'].column}6"
        now, base = ({cell: shown for cell, shown in cells['cohort/cohort73'].items() if cell != tax} for cells in (found, chain.base()['checks']))
        self.assertEqual(now, base)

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

    def test_a_later_unit_does_not_silence_an_older_one(self) -> None:
        """A wrong typed figure and a wrong reference of a unit that is not the newest still fail, on what its own file holds."""
        unit = Movement()
        self.assertNotEqual(chain.UNITS[-1], unit.TASK)
        unit.hold_each_cause()
        unit.hold_the_reference()
        cause = unit.CAUSES[0]
        self.assertEqual(cause.figures[REQUIRED], 37735.85)
        wrong = replace(cause, figures={**cause.figures, REQUIRED: 99999.99})
        with patch.object(unit, 'CAUSES', (wrong, *unit.CAUSES[1:])), self.assertRaises(AssertionError):
            unit.hold_each_cause()
        right = unit.reference
        with patch.object(unit, 'reference', lambda plan, year: {**right(plan, year), REQUIRED: 2 * right(plan, year)[REQUIRED]}), \
                self.assertRaises(AssertionError):
            unit.hold_the_reference()
        # A later unit may move the same figure of the engine. The typed figures of this one meet its own file, not the engine.
        with patch.object(chain, 'priced', side_effect=ValueError('The engine of this tree was asked.')):
            unit.hold_each_cause()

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
