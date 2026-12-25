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
from collections.abc import Mapping
from dataclasses import replace
from functools import cache
from pathlib import Path
from types import MappingProxyType
from typing import Any
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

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
from risk_engine import facts
from risk_engine.plan_inputs import PlanInputs, ScenarioError, load_plan_inputs
from workbook_recalc import recalculate

ROOT = Path(__file__).resolve().parents[1]
HAND = json.loads((ROOT / 'tests' / 'reference' / 'worked_cases.json').read_text(encoding='utf-8'))
BASE_SHA256 = '1269a908e9ed1a411cd6542c8d64a2e14dc58ddfad21d7b58ed7449a8bf3c0f2'
EXAMPLE = baseline.EXAMPLE


START_AGE_ROW, OPENING_YEAR = 67, 2026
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
        found = facts.rmd_start(household(birth_year, entered))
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
                    self.assertEqual(tuple(facts.rmd_start(household(birth, entered))), tuple(rmd.start(LAW, birth, entered)))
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
        # A v1.7.0 file has the entry on its own cell.
        with self.assertRaisesRegex(ScenarioError, 'D74|D67'):
            load_plan_inputs(baseline.WORKBOOK, overrides=chain.record_of('refused', {START_AGE_ROW: 71})['entered']['overrides'])

    def test_a_law_figure_that_cannot_be_used_is_refused(self) -> None:
        """A figure of the two law blocks that is missing or makes no sense stops the plan and names its cell."""
        held = household(1954)
        for cell, value in (('D522', None), ('D522', 73.5), ('D522', 71), ('D522', 121), ('C522', None), ('B522', 1955),
                            ('B525', None), ('B525', 2), ('B535', None), ('B535', 0)):
            with self.subTest(cell=cell, value=value):
                birth = 1959 if cell == 'B525' else 1954
                held = household(birth, None if cell != 'B535' else 72)
                changed = replace(held, sources=MappingProxyType({**held.sources, cell: value}))
                with self.assertRaisesRegex(ValueError, f'Tax_Tables!{cell}' if cell != 'B522' else r'Tax_Tables!B521:D524'):
                    facts.plan_facts(changed)
        with self.assertRaisesRegex(ValueError, 'Tax_Tables!'):
            facts.plan_facts(replace(held, sources=MappingProxyType({})))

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


def notice(owner: int, birth: int, entered: int | None, last: int) -> str:
    """Return the notice of such a plan from the Python side."""
    found = facts.rmd_start(household(birth, entered))
    return plan_notices.text(plan_notices.StartAge(owner, birth, found.law_age, found.age, found.basis, OPENING_YEAR, last))


class Notices(unittest.TestCase):
    """What a person is told, and where."""

    def test_the_words(self) -> None:
        """Each kind of plan has the words typed here: none for a settled law, and never a year that is not in the plan."""
        for owner, birth, entered, last, words, _ in NOTICES:
            with self.subTest(owner=owner, birth=birth, entered=entered):
                self.assertEqual(notice(owner, birth, entered, last), words)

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
        self.assertEqual(build['Summary']['B14'][''], 'Inputs!$B$155')
        for sheet, place in (('Annual Detail', 'B4'), ('Risk Results', 'B5')):
            self.assertIn('Inputs!$B$155', build[sheet][place][''])
        self.assertIn('estimates are in use. See the notes beside the inputs.', build['Plan Inputs']['A3'][''])
        for place, text in plan_notices.cells().items():
            if text.startswith('='):
                self.assertEqual(build['Inputs'][place][''], text[1:])

    def test_a_blank_reaches_the_plan_as_a_blank(self) -> None:
        """The selector of row 67 keeps an empty entry empty: 0 is a wrong age, and a blank asks for the law's."""
        for address in ('B67', 'D67'):
            self.assertIn('""', chain.now('formulas')['Inputs'][address][''])
        self.assertIsNone(gate.example('1').inputs.values[START_AGE_ROW])

    def test_varying_new_inputs_are_counted(self) -> None:
        """The count of inputs that differ between scenarios takes in rows 143 to 153, on Planning Metrics and on Summary."""
        build = chain.now('formulas')
        for sheet, place in (('Planning Metrics', 'B50'), ('Summary', 'B5')):
            with self.subTest(sheet=sheet):
                text = build[sheet][place]['']
                self.assertIn('$H$143:$H$153,"VARIES"', text)
        for row in range(143, 154):
            self.assertIn('"VARIES"', build['Inputs'][f'H{row}'][''])

    def test_the_words_for_birth_years(self) -> None:
        """Two texts of a wrong age speak of the birth years a person enters."""
        texts = ' '.join(text for cells in chain.now('formulas').values() for places in cells.values() for text in places.values())
        self.assertNotIn('Check both ages,', texts)
        self.assertNotIn('must be at least your current age', texts)


# Valid entries, none of them a default, for the rows that no rule uses yet.
STAGED_ENTRIES: Mapping[int, Any] = {143: 2, 144: 0.35, 145: 0.15, 148: 2, 150: 11, 152: 91_000}
JOINT_ENTRIES: Mapping[int, Any] = {146: 21_000, 147: 64, 149: 1, 151: 4, 153: 47_000}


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
        """The cells of Inputs give the words and the count of each plan of the table, and nothing for a wrong entry."""
        assert parity.SOFFICE is not None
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
