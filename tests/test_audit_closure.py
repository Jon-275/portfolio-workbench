"""Close the July 2026 audit of v1.7.0: nothing is open, and every expected figure has a basis that is not the engine.

Six statements, one class each:

- ``Record``: the 190 checks are fixed, unchanged controls or refused, and each of the 23 cases has a result and a reason.
- ``Values``: each check's figure is the one ``reference/annual.py`` works out from the plan's entries, and the engine shows it.
- ``Years``: engine and reference agree in every year of every case, to the plan's end and to age 125. They are compared on
  25 amounts a year of the 478 registered fields (``FIELDS``).
- ``FirstGaps``: the first age with something unpaid, in v1.7.0 and now.
- ``Mutants``: no policy mutant waits for its unit, and the text each one replaces is in its file once.
- ``FinalRecord``: ``golden/policy_final`` is the last v1.7.0 record with every unit's moves, and what the engine gives.

The release refuses claim/claim45. Its 60 years are priced with the claim-age check off and are counted apart.

    PYTHONPATH=tools:tests python tests/test_audit_closure.py --write      writes golden/policy_final from the engine
"""
from __future__ import annotations

import gzip
import sys
from collections import Counter
from collections.abc import Mapping
from contextlib import nullcontext
from dataclasses import replace
from fractions import Fraction as F
from functools import cache
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
from types import MappingProxyType
from typing import Any
from unittest import TestCase, main

import audit_cases
import cp4_gate as gate
import mutation_cp5
import policy_moves as chain
import python_baseline as baseline
import python_baseline_model
import saved_ledger
from fresh_risk_fixture import FORMULA_SHA256
from policy_reference import LAW, annual
from release_workbook import WORKBOOK
from risk_engine import ledger
from risk_engine.facts import plan_facts
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.plan_inputs import PlanInputs

ROOT = Path(__file__).resolve().parents[1]
FINAL = ROOT / 'tests' / 'golden' / 'policy_final' / 'record.json.gz'
RECORD = audit_cases.load()
CASES = {case['id']: case for case in RECORD['cases']}
REFUSED = 'claim/claim45'
CENT = 0.005
LAST_AGE = 125
OPENING = 2026
CORRECTED, CONTROL, TURNED_AWAY = 'corrected', 'unchanged control', 'refused'

# The first age with something unpaid: in v1.7.0, and now. None: the plan pays every year.
FIRST_GAPS: dict[str, tuple[int | None, int | None]] = {
    'age/base': (None, None), 'age/45': (48, 48), 'age/65': (None, None), 'age/67': (None, None), 'age/all': (36, 36),
    'age/excess': (36, None), 'age/rmd': (None, None), 'age/early': (49, 49), 'age/cpi': (66, 66), 'edge/oregon': (66, None),
    'edge/pay': (41, None), 'edge/senior': (None, None), 'edge/liquidate': (36, 36), 'other/oregon': (66, None),
    'other/large': (36, 37), 'other/health': (None, None), 'claim/employed62': (None, None), 'cohort/default75': (None, None),
    'cohort/cohort73': (None, None), 'control/smaller': (67, None), 'control/nonqualified': (65, 36), 'control/medicare': (None, None)}

SALES = 'A sale leaves less invested, so the brokerage account pays less interest and dividends (H2).'
SENIOR = 'The deduction for people of 65 or over lowers the federal tax of 2027 and 2028 (M1).'
DRAW = 'v1.7.0 drew the whole account in 2027, lost a credit and fell short. A draw now stops where Oregon still gives the credit (H3). '
SAVED = 'What the federal deduction for people of 65 or over leaves in 2027 and 2028 pays the later years (M1).'
# Each case's result, and why.
RESULTS: dict[str, tuple[str, str]] = {
    'age/base': (CORRECTED, SALES), 'age/45': (CONTROL, 'The gap at 48 and the empty accounts at 95 were right.'),
    'age/65': (CORRECTED, SALES), 'age/67': (CORRECTED, SALES),
    'age/all': (CONTROL, 'The bills of 2027 exceed what a person of 36 may draw by 36,375, as v1.7.0 said.'),
    'age/excess': (CORRECTED, '401(k) and HSA saving stop at 25,500 and 4,500; the rest is pay, and no year falls short (H4).'),
    'age/rmd': (CORRECTED, SALES), 'age/early': (CORRECTED, SALES),
    'age/cpi': (CONTROL, 'With 5% inflation the plan falls short at 66, as v1.7.0 said.'),
    'edge/oregon': (CORRECTED, DRAW + 'With the deduction for people of 65 or over 2027 and 2028 need no draw (M1).'),
    'edge/pay': (CORRECTED, '401(k) saving stops at 25,500; the rest is pay, and no year falls short (H4).'),
    'edge/senior': (CORRECTED, SENIOR), 'edge/liquidate': (CORRECTED, 'An account sold in full pays no interest or dividends (H2).'),
    'other/oregon': (CORRECTED, DRAW + SAVED),
    'other/large': (CORRECTED, 'An account sold in full pays no income or tax, so 2027 is paid and the gap comes a year later (H2).'),
    'other/health': (CORRECTED, 'HSA saving stops at 4,500 for one person; the rest is pay and is taxed (H4).'),
    REFUSED: (TURNED_AWAY, 'No retirement benefit starts at 45. The release asks for a claim age from 62 to 70 and shows no figure (H1).'),
    'claim/employed62': (CORRECTED, 'Wages of 95,000 withhold 34,720 of the benefit of 40,000 (H1).'),
    'cohort/default75': (CORRECTED, 'Born in 1954, so required withdrawals start at 73, not 75 (H7).'),
    'cohort/cohort73': (CORRECTED, SENIOR), 'control/smaller': (CORRECTED, SAVED),
    'control/nonqualified': (CORRECTED, 'An HSA does not pay care that is marked as not eligible (C1).'),
    'control/medicare': (
        CORRECTED, 'The Medicare surcharge uses the table of 2027 (H5); the deduction for people of 65 or over lowers the tax (M1).')}

# The entries a priced plan may set, by Inputs row. Every other entry must be the Example plan's, which uses none of the other rules.
READ = frozenset((8, 9, 10, 12, 13, 14, 25, 26, 27, 30, 31, 32, 33, 34, 35, 36, 37, 42, 43, 44, 45, 51, 52, 53, 58, 59, 60, 67, 101, 108,
                  122, 123, 124, 131, 132, 137, 138, 139, 140, 141, 144, 145))
# What those other entries must say: one earner, no survivor year, conversion, equal payments, fixed payment or outside interest, order 1.
UNUSED = {11: 1, 38: 0, 46: 0, 47: 0, 48: 1, 54: 999, 68: 0, 86: 1, 87: 0, 88: 125, 127: 0, 128: 0}
# A couple's survivor shares, Roth shares, spouse's Medicare age and share of pay. They act on nothing in a retired plan without Roth
# savings, on household healthcare budgets and with no first death.
COUPLE_ONLY = frozenset((55, 56, 57, 90, 91, 92, 105, 126))

# Each ledger field the reference prices, in the Projection sheet unless it names another.
FIELDS: dict[str, str] = {
    'gross_wages': 'wages', 'deferrals_401k': 'deferral', 'hsa_contribution': 'hsa_saving', 'employer_match': 'match',
    'roth_ira_savings_funded': 'roth_saved', 'social_security': 'benefit', 'hsa_reimbursement_for_eligible_healthcare': 'hsa_paid',
    'rmd_required': 'required', 'taxable_withdrawal': 'brokerage_draw', 'traditional_withdrawal': 'traditional_draw',
    'roth_withdrawal': 'roth_draw', 'essential_funding_shortfall': 'unpaid', 'taxable_account_interest': 'interest',
    'qualified_dividends': 'dividends', 'federal_agi': 'agi', 'current_year_tax': 'tax', 'irmaa_surcharge': 'surcharge',
    'taxable_savings_deposited': 'deposit', 'taxable_balance': 'brokerage', 'taxable_cost_basis': 'basis',
    'traditional_balance': 'traditional', 'roth_balance': 'roth', 'hsa_balance': 'hsa', 'portfolio_in_todays_dollars': 'real_savings',
    'healthcare.hsa_qualified_healthcare': 'qualified'}

# The parts of the movement chain that are plan or market figures. The other parts describe the build and are left out of the record.
FIGURES = ('households', 'older_plans', 'added', 'price_paths', 'tapes', 'readings', 'checks', chain.REFUSALS)
BUILD_PARTS = ('facts', *chain.BUILD)


def exact(value: object) -> F:
    """Read an entered number as the decimal a person typed; a blank is 0."""
    return F(str(value)) if value is not None else F(0)


def entered_plan(inputs: PlanInputs, example: PlanInputs) -> annual.Plan:
    """Give a plan's entries to the reference, and refuse a plan with an entry the reference does not hold."""
    row, state = inputs.values, inputs.state_policy.jurisdiction
    other = {number for number in row.keys() - READ if row[number] != example.values[number]}
    other |= {number for number, value in UNUSED.items() if row[number] != value}
    joint, detailed, mix = row[137] == 'Joint', row[101] == 1, inputs.allocation
    if joint and not detailed and row[10] <= row[8] and not row[27] and not row[35]:
        other -= COUPLE_ONLY
    if other or inputs.one_offs or state not in ('TX', 'OR') or inputs.allocation != example.allocation:
        raise ValueError(f'the reference does not hold these entries: rows {sorted(other)}, state {state}')
    returned = [(row[138], row[140]), (row[139], row[141])]
    if any(status not in (None, 'MFJ' if joint else 'Single') or year not in (None, OPENING - 1 + place)
           for place, (status, year) in enumerate(returned)):
        raise ValueError(f'the reference takes past returns only of the plan\'s own filing status: {returned}')

    def weighted(rates: tuple[float, ...]) -> tuple[F, F]:
        """Weight a rate of each asset by the mix of the working years and of retirement."""
        first, second = (sum((exact(share) * exact(rate) for share, rate in zip(shares[0], rates, strict=True)), F(0))
                         for shares in (mix.working, mix.retirement))
        return first, second

    working, retired = ((1 + gross) * (1 - exact(row[131])) - 1 for gross in weighted(mix.means))
    return annual.Plan(
        age=int(exact(row[8])), retirement_age=int(exact(row[10])), end_age=int(exact(row[53])), returns=(working, retired),
        interest=weighted(mix.ordinary_yields), dividends=weighted(mix.qualified_yields), inflation=exact(row[14]),
        medical_inflation=exact(row[132]), wage_growth=exact(row[13]), salary=exact(row[12]), working_spending=exact(row[36]),
        retired_spending=exact(row[37]), budgets=(exact(row[42]), exact(row[108] if detailed else row[43])),
        budget_shares=(exact(row[144]), F(1) if detailed else exact(row[145])),    # an HSA may pay Medicare premiums from 65
        brokerage=exact(row[25]), basis=exact(row[51]), traditional=exact(row[26]),
        roth=exact(row[27]), roth_access=exact(row[30]), hsa=exact(row[31]), deferral=exact(row[32]), match=exact(row[33]),
        hsa_saving=exact(row[34]), roth_saving=exact(row[35]), benefit=exact(row[44]), claim_age=int(exact(row[45])),
        other_income=exact(row[52]), care=(int(exact(row[58])), exact(row[59]), int(exact(row[60]))), care_share=exact(row[124]),
        past_income=(exact(row[122]), exact(row[123])), start_age=None if row[67] is None else int(exact(row[67])),
        spouse_age=int(exact(row[9])) if joint else None, oregon=state == 'OR')


@cache
def inputs_of(name: str) -> PlanInputs:
    """Read a case's entries in this release. The refused case keeps the claim age it was recorded with."""
    record = baseline.read('audit-' + name.replace('/', '-'))
    found = python_baseline_model.inputs(record)
    return saved_ledger.with_recorded_claim(found, record) if name == REFUSED else found


@cache
def reference_years(name: str, end_age: int | None = None) -> tuple[annual.Year, ...]:
    """Price a case with the reference, to its own end age or to another."""
    return tuple(annual.project(LAW, entered_plan(inputs_of(name), inputs_of('age/base')), end_age))


@cache
def engine_plan(name: str, end_age: int | None = None) -> chain.Priced:
    """Price a case with the engine, to its own end age or to another. The refused case runs with the claim-age check off."""
    inputs = inputs_of(name)
    if end_age is not None:
        inputs = replace(inputs, values=MappingProxyType({**inputs.values, 53: end_age}))
    with saved_ledger.any_claim_age() if name == REFUSED else nullcontext():
        return chain.price(NativeAnnualModel.from_facts(inputs, plan_facts(inputs)))


def amount(year: annual.Year, part: str) -> F:
    """Return an amount of a priced year, a draw by its account."""
    if part.endswith('_draw'):
        return year.draws[part.removesuffix('_draw')]
    found = getattr(year, part)
    assert isinstance(found, (int, F))
    return F(found)


def registry_name(field: str) -> str:
    """Return a field's name in the ledger registry."""
    return field if '.' in field else f'projection.{field}'


def headline(gap: int | None, years: tuple[annual.Year, ...]) -> str:
    """Say what the summary says of a plan with this first gap."""
    if gap is None:
        return f'Base plan covers spending and taxes through age {years[-1].age}.'
    return f'First shortfall at age {gap} ({years[0].year + gap - years[0].age}).'


def expected(name: str, cell: str) -> float | str:
    """Return what the reference says a check's cell shows: the first gap in words, or an amount of a year."""
    years = reference_years(name)
    if cell == audit_cases.SUMMARY:
        return headline(annual.first_gap(years), years)
    sheet, address = cell.split('!')
    column, row = address.rstrip('0123456789'), int(address.lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ'))
    field = next(field for field in ledger.BY_NAME.values() if (field.sheet, field.v170_column) == (sheet, column))
    part = FIELDS[field.name.removeprefix('projection.')]
    return float(amount(years[row - ledger.FIRST_ROW - 1], part))


def shown(name: str, cell: str) -> object:
    """Return what the engine gives for a check's cell. An empty amount is 0."""
    plan = engine_plan(name)
    if cell == audit_cases.SUMMARY:
        return headline(plan.figures['ledger']['first_failure_age'], reference_years(name))
    return chain.shown(plan, cell) or 0.0


def same(left: object, right: object) -> bool:
    """Compare two amounts to the cent, or two texts exactly."""
    if isinstance(left, (int, float)) and isinstance(right, (int, float)):
        return abs(left - right) <= CENT
    return left == right


def apart(name: str, end_age: int | None = None) -> tuple[int, list[str]]:
    """Compare every amount of every year of a case. Return how many years were compared and each amount that differs."""
    years, plan, found = reference_years(name, end_age), engine_plan(name, end_age), []
    for year in years:
        for field, part in FIELDS.items():
            wanted, given = float(amount(year, part)), plan.ledger(registry_name(field), year.year)
            if not same(wanted, given or 0.0):
                found.append(f'{name} {year.year} {field}: the engine shows {given!r}, the reference {wanted!r}')
    if len(years) != plan.view.rows:
        found.append(f'{name}: the engine has {plan.view.rows} years, the reference {len(years)}')
    return len(years), found


class Record(TestCase):
    """The record says what became of each check and each case."""

    def test_every_check_is_closed(self) -> None:
        """190 checks, counted by what became of them and by where the correct value comes from. None is open."""
        checks = [(name, check) for name, case in CASES.items() for check in case['checks']]
        self.assertEqual(Counter((check['status'], check['correct_basis']) for _, check in checks), CLASSES)
        self.assertEqual(sum(CLASSES.values()), 190)
        self.assertEqual({name for name, check in checks if check['status'] == 'refused'}, {REFUSED})

    def test_every_case_has_its_result(self) -> None:
        """A case with a fixed check is corrected, one without is an unchanged control, and one is refused."""
        for name, case in CASES.items():
            states = {check['status'] for check in case['checks']}
            result = TURNED_AWAY if states == {'refused'} else CORRECTED if 'fixed' in states else CONTROL
            with self.subTest(name):
                self.assertEqual(RESULTS[name][0], result)
                self.assertTrue(RESULTS[name][1])
        self.assertEqual(Counter(result for result, _ in RESULTS.values()), {CORRECTED: 19, CONTROL: 3, TURNED_AWAY: 1})
        self.assertEqual(set(RESULTS), set(CASES))


class Values(TestCase):
    """No expected figure comes from the engine."""

    def test_each_check_has_the_value_of_the_reference_and_the_engine_shows_it(self) -> None:
        compared = 0
        for name, case in CASES.items():
            for check in case['checks']:
                if name == REFUSED:
                    continue
                cell, stated = check['cell'], check['correct'] if check['status'] == 'fixed' else check['v170']
                with self.subTest(case=name, cell=cell):
                    self.assertTrue(same(stated, expected(name, cell)), (stated, expected(name, cell)))
                    self.assertTrue(same(stated, shown(name, cell)), (stated, shown(name, cell)))
                compared += 1
        self.assertEqual(compared, 178)

    def test_the_refused_plan_shows_no_figure(self) -> None:
        said = saved_ledger.refusal(baseline.read('audit-claim-claim45'))
        self.assertIn(CASES[REFUSED]['refused']['says'], said)


class Years(TestCase):
    """Engine and reference agree in every year, before and after the first sale that v1.7.0 priced wrongly."""

    def test_what_is_compared(self) -> None:
        """25 amounts a year of the 478 registered fields. A field dropped from the comparison shows here."""
        self.assertEqual((len(FIELDS), len(ledger.BY_NAME)), (25, 478))
        self.assertLessEqual({registry_name(field) for field in FIELDS}, set(ledger.BY_NAME))

    def test_every_year_of_the_plans(self) -> None:
        """915 years of the 22 plans the release accepts. The 60 of the plan it refuses are counted apart."""
        found = {name: apart(name) for name in CASES}
        self.assertEqual([line for _, lines in found.values() for line in lines][:12], [])
        years = {name: count for name, (count, _) in found.items()}
        self.assertEqual((sum(years.values()) - years[REFUSED], years[REFUSED]), (915, 60))
        # The parts of section 22: the years before a first sale with a yield, the years from it, and the cases with none before it.
        before = {name: audit_cases.H2_PREFIX[name][1] for name in CASES}
        self.assertEqual((sum(before.values()), sum(years.values()) - sum(before.values())), (280, 695))
        self.assertEqual({name for name, count in before.items() if not count},
                         {'age/all', 'age/excess', 'edge/pay', 'edge/liquidate', 'other/large'})

    def test_every_year_to_age_125(self) -> None:
        """The years agree past the plan's end too. Two plans that end at 70 would first fall short at 73, and no other gap moves."""
        found = {name: apart(name, LAST_AGE) for name in CASES}
        self.assertEqual([line for _, lines in found.values() for line in lines][:12], [])
        self.assertEqual({name: count for name, (count, _) in found.items()},
                         {name: LAST_AGE - reference_years(name)[0].age + 1 for name in CASES})
        gaps = {name: annual.first_gap(reference_years(name, LAST_AGE)) for name in FIRST_GAPS}
        self.assertEqual(gaps, {name: now for name, (_, now) in FIRST_GAPS.items()} | {'other/oregon': 73, 'control/smaller': 73})

    def test_a_plan_with_another_rule_is_refused(self) -> None:
        """An entry the reference does not read stops the comparison. It never passes unseen."""
        plain = inputs_of('age/base')
        for row, value in ((47, 10_000), (48, 2), (11, 2), (54, 80), (104, 70), (138, 'MFJ')):
            with self.subTest(row=row), self.assertRaisesRegex(ValueError, 'the reference'):
                entered_plan(replace(plain, values=MappingProxyType({**plain.values, row: value})), plain)


class FirstGaps(TestCase):
    """The first age with something unpaid, before and after."""

    def test_each_first_gap(self) -> None:
        found = {name: (CASES[name]['engine']['first_failure_age'], annual.first_gap(reference_years(name)))
                 for name in CASES if name != REFUSED}
        self.assertEqual(found, FIRST_GAPS)
        self.assertEqual({name: engine_plan(name).figures['ledger']['first_failure_age'] for name in FIRST_GAPS},
                         {name: now for name, (_, now) in FIRST_GAPS.items()})


class Mutants(TestCase):
    """Every registered mistake can be planted."""

    def test_none_is_pending_and_each_text_is_in_its_file_once(self) -> None:
        mutants = mutation_cp5.load()
        self.assertEqual(mutation_cp5.pending(mutants), [])
        self.assertEqual({item['id']: count for item in mutants if item['status'] == 'ready'
                          for count in ((ROOT / item['file']).read_text(encoding='utf-8').count(item['old']),) if count != 1}, {})


class MutantCopy(TestCase):
    """The throwaway copy has no history, so it needs the published workbook itself."""

    def test_the_copy_holds_the_published_workbook_after_the_release_too(self) -> None:
        """A later workbook at the release path is not what the copied tests compare with."""
        with TemporaryDirectory() as folder:
            root, tree = Path(folder) / 'root', Path(folder) / 'tree'
            (root / WORKBOOK).parent.mkdir(parents=True)
            (root / WORKBOOK).write_bytes(b'a later release')
            mutation_cp5.copy_tree(root, tree)
            copied = (tree / WORKBOOK).read_bytes()
        self.assertEqual(sha256(copied).hexdigest(), FORMULA_SHA256)


class FinalRecord(TestCase):
    """The figures of this release, stored whole."""

    def test_the_record_is_the_v170_base_with_every_units_moves(self) -> None:
        """Data against data: what the engine gave when the record was written is what the movement files add up to."""
        self.assertEqual(chain.findings(chain.moves_between(plans(chain.chain()), final())), [])

    def test_the_engine_gives_the_record(self) -> None:
        """Every figure is the record's. Two notes of ``Tax_Tables`` have a new text since (cp6-u1), held as ``test_cp6_scope`` holds them."""
        from test_cp6_scope import beside_the_notes

        moved = chain.moves_between(final(), measured(), by_hex=chain.by_hex_here())
        self.assertEqual(beside_the_notes(moved, final()['readings']), [])

    def test_what_the_record_leaves_out_is_named(self) -> None:
        self.assertEqual(sorted((*FIGURES, *BUILD_PARTS)), sorted(chain.POPULATIONS))


# How the 190 checks stand, by state and by the basis of the correct value.
CLASSES: dict[tuple[str, str], int] = {
    ('fixed', 'recorded'): 8, ('fixed', 'derived'): 28, ('fixed', 'decided'): 14, ('control', 'none'): 128, ('refused', 'decided_rule'): 12}


def plans(found: Mapping[str, Any]) -> dict[str, Any]:
    """Keep the plan and market figures of a set of populations."""
    return {population: found[population] for population in FIGURES}


def measured() -> dict[str, Any]:
    """Take the plan and market figures of this tree."""
    return {population: chain.now(population) for population in FIGURES}


@cache
def final() -> dict[str, Any]:
    """Read the final record. Callers never change it."""
    return plans(gate.read_gz(FINAL))


def write() -> None:
    """Write the final record from the engine of this tree. It is never written over."""
    if FINAL.exists():
        raise SystemExit(f'{FINAL.name} exists. A record is never written over.')
    if not chain.by_hex_here():
        raise SystemExit('The final record is written on the machine of the other records.')
    found = measured()
    FINAL.parent.mkdir(parents=True, exist_ok=True)
    with FINAL.open('xb') as raw, gzip.GzipFile(fileobj=raw, mode='wb', mtime=0, compresslevel=9) as stream:
        stream.write(gate.packed(found))


if __name__ == '__main__':
    if sys.argv[1:] == ['--write']:
        write()
    else:
        main()
