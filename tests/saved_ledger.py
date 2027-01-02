"""Read the calculated cells of a v1.7.0 workbook: the oracle for facts computed from entered inputs.

Test-only. The engine computes its facts from entered inputs; the cells a recalculated
workbook saved are what those facts are compared with. ``SavedModel`` is the v1.7.0 model:
it builds each year from the saved cells with the code the engine used until it moved to
facts, and is kept here as the oracle for that move. The cells come from the frozen
record ``tests/golden/python_v170`` (no workbook, no LibreOffice) or from a recalculated
workbook file, which is read with the scenario loader and so is still refused when its
saved cells do not fit its inputs.

Every household's entered inputs are the tracked workbook's with the record's overrides laid
over them, read from the formula view only. The tracked file's own calculated cells belong
to the Example plan, so for every other household they are another household's: a fact that
was still read from a calculated cell could not match the record.
"""

from __future__ import annotations

from collections.abc import Iterator, Mapping
from contextlib import contextmanager
from dataclasses import replace
from functools import cache
from pathlib import Path
from types import MappingProxyType
from typing import Any, TypeVar
from unittest.mock import patch

from openpyxl import load_workbook

import python_baseline as baseline
import input_order
import law_sources
import v170_surcharge
from filing_profile import PROFILE_ROW
from irmaa_history import HISTORY, projected_return_status
from payroll_policy import PayrollReturnQuote
import risk_engine.facts
import risk_engine.scenario
from risk_engine.annual import Period, State
from risk_engine.facts import EXEMPT_CELLS, EarningsExempt, SavingLimits
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.plan_inputs import PlanInputs, load_plan_inputs
from risk_engine.scenario import Cell, Scenario, ScenarioError, YearSnapshot, is_joint_plan_survivor, load_state_runtime_scenario
from roth_contributions import annual_limits
from shared_state_baseline import zero_returns
from v170_price_path import primary_saving

Record = Mapping[str, Any]
Plan = TypeVar('Plan', PlanInputs, Scenario)
# Validation results the v1.7.0 loader required to read OK; they have no value to compute.
GATE_ROWS = (71, 99, 125, 129)
# Simple-budget healthcare cells that hold the year's Medicare surcharge: a result, not a fact.
SURCHARGE_CELLS = (('Healthcare', 'L'), ('Healthcare', 'P'))
# The law figures of this release, for a plan recorded in a layout that has no place for them. Only the test side
# supplies them: the engine refuses such a layout.
LAW_FIGURES: Mapping[str, Cell] = MappingProxyType(dict(law_sources.FIGURES))
DETAILED_ROW = 101
# What a v1.7.0 workbook asked for: the benefit at the claim age. It has no row for the basis, and this release assumes none for a
# blank, so the test side says it (task cp5-h1-3).
BENEFIT_BASES: Mapping[int, Cell] = MappingProxyType({148: 1, 149: 1})
# v1.7.0 had no limit on what a person saves to a 401(k) or an HSA or an employer adds: one that no request reaches stands for that.
NO_LIMIT = 1e12
NO_LIMITS = SavingLimits(NO_LIMIT, 0, 0, NO_LIMIT, NO_LIMIT, NO_LIMIT, NO_LIMIT, 0)
# Its wages withheld no Social Security: the exempt amounts are ones no wages reach.
NO_TEST = EarningsExempt(12 * NO_LIMIT, 12 * NO_LIMIT)
# Its returns had no deduction for people aged 65 or over beyond the standard one: the last tax year is the law's first, 2025.
SENIOR_ENDED: Mapping[str, Cell] = MappingProxyType({'B512': 2025})
Plan = TypeVar('Plan', PlanInputs, Scenario)
# With household budgets v1.7.0 let the HSA pay every healthcare cost, which this release says as three shares of 100%.
V170_HSA_SHARES: Mapping[int, Cell] = MappingProxyType({124: 1, 144: 1, 145: 1})


Entries = Mapping[str, Mapping[str, Any]]
_LOADED: dict[str, tuple[PlanInputs, str, Entries]] = {}


@cache
def _tracked_entry(address: str) -> Any:
    """Return what the tracked workbook holds in a cell of its Plan Inputs."""
    book = load_workbook(baseline.published_workbook(), read_only=True)
    try:
        return book[input_order.SHEET][address].value
    finally:
        book.close()


def confirmed_zero(overrides: Entries) -> dict[str, dict[str, Any]]:
    """Return a plan's entries with an income of 0 on both past returns that the Medicare surcharge can test.

    With yearly budgets v1.7.0 asked for no past return and tested an income of 0. This release needs the returns when someone
    is on Medicare in the first two plan years, so there such a plan says the same with a confirmed 0 (task cp5-h5b). The
    status of the returns is that of the household's profile. A return that holds an entry is an error: a 0 never replaces it.
    """
    entered = dict(overrides.get(input_order.SHEET, {}))

    def held(source: str) -> Any:
        """Return an entry of the plan by its Inputs address."""
        address = input_order.V1_ENTRIES[source]
        return entered[address] if address in entered else _tracked_entry(address)

    column = 'DEF'[int(entered.get('B4', _tracked_entry('B4'))) - 1]
    returns = zero_returns(column, joint=held(f'{column}{PROFILE_ROW}') == 'Joint', opening=int(held('B130')))
    unknown = {f'{column}{entry.magi}' for entry in HISTORY}
    for address in returns:
        if held(address) not in ((None, '', -1) if address in unknown else (None, '')):
            raise ValueError(f'Inputs!{address} already holds {held(address)!r}; a confirmed 0 would replace it.')
    entered.update({input_order.V1_ENTRIES[address]: value for address, value in returns.items()})
    return {**{sheet: dict(cells) for sheet, cells in overrides.items()}, input_order.SHEET: entered}


def earliest_claim(overrides: Entries) -> dict[str, dict[str, Any]]:
    """Return a plan's entries with a Social Security claim at 62, the earliest age there is.

    v1.7.0 took any claim age. This release refuses one below 62 (task cp5-h1-1), and no lawful age gives the figures of
    an earlier one. So the figures of this twin are its own, and the household's recorded ones are compared with
    ``as_recorded`` inputs under ``any_claim_age``.
    """
    entered = dict(overrides.get(input_order.SHEET, {}))
    column = 'DEF'[int(entered.get('B4', _tracked_entry('B4'))) - 1]
    entered[input_order.V1_ENTRIES[f'{column}{input_order.CLAIM_AGE_ROW}']] = input_order.YOUNGEST_CLAIM
    return {**{sheet: dict(cells) for sheet, cells in overrides.items()}, input_order.SHEET: entered}


@contextmanager
def any_claim_age() -> Iterator[None]:
    """Let the reader and the engine take any claim age for the length of a block, as v1.7.0 did.

    Only a comparison with its figures needs it.
    """
    with patch.object(risk_engine.facts, 'claim_age_allowed', lambda age: True), \
            patch.object(risk_engine.scenario, 'claim_age_allowed', lambda age: True):
        yield


def _twin(entered: Entries, refused: str) -> Entries:
    """Return the entries of a refused household's twin, by what the reader says is wrong; another refusal has none."""
    if any(f' {entry.name} on ' in refused for entry in HISTORY):
        return confirmed_zero(entered)
    if 'Social Security claim age' in refused:
        return earliest_claim(entered)
    raise ScenarioError(refused)


def _read(record: Record) -> tuple[PlanInputs, str, Entries]:
    """Load a recorded household once in a test run: its inputs, what the reader says of its own entries, if it refuses them,
    and what to enter for it."""
    name = record['household']
    if name not in _LOADED:
        overrides, refused = record['entered']['overrides'], ''
        try:
            found = load_plan_inputs(baseline.published_workbook(), overrides=overrides)
        except ScenarioError as error:
            refused = str(error)
            overrides = _twin(overrides, refused)
            found = load_plan_inputs(baseline.published_workbook(), overrides=overrides)
        _LOADED[name] = for_this_release(found), refused, overrides
    return _LOADED[name]


def for_this_release(found: PlanInputs) -> PlanInputs:
    """Return the inputs of a v1.7.0 workbook with what this release's engine needs beside them: ``LAW_FIGURES`` and ``BENEFIT_BASES``."""
    return replace(found, sources=LAW_FIGURES, values=MappingProxyType({**found.values, **BENEFIT_BASES}))


def entries(record: Record) -> Entries:
    """Return what to enter for a recorded household in this release: its own entries, or those of its twin if it is refused."""
    return _read(record)[2]


def plan_inputs(record: Record) -> PlanInputs:
    """Load a recorded household's entered inputs from the tracked workbook, never recalculated, with ``LAW_FIGURES``.

    A household this release refuses is read as its twin. One that lacks a past return has ``confirmed_zero`` entered, so
    every figure recorded for it is still compared. One with a claim age below 62 has ``earliest_claim``, and its recorded
    figures are compared through ``recorded_inputs``. ``refusal`` says which households are refused. Each household is read
    from the file once in a test run; the inputs cannot be changed.
    """
    return _read(record)[0]


def refusal(record: Record) -> str:
    """Return what the reader says of a household it refuses, or nothing for one it accepts."""
    return _read(record)[1]


def recorded_inputs(record: Record) -> PlanInputs:
    """Return ``plan_inputs`` with the claim age the household was recorded with."""
    return with_recorded_claim(plan_inputs(record), record)


def with_recorded_claim(found: PlanInputs, record: Record) -> PlanInputs:
    """Return a plan with the claim age its household was recorded with. The engine takes one below 62 only in ``any_claim_age``."""
    row = input_order.CLAIM_AGE_ROW
    recorded = baseline.uncell(record['scenario']['inputs'][str(row)])
    return found if found.values[row] == recorded else replace(found, values=MappingProxyType({**found.values, row: recorded}))


def twin_rows(record: Record) -> dict[int, Cell]:
    """Return what the twin of a refused household enters instead, by ``Inputs`` row; none for another one."""
    row = input_order.CLAIM_AGE_ROW
    claim = plan_inputs(record).values[row]
    return confirmed_rows(record) | ({} if recorded_inputs(record).values[row] == claim else {row: claim})


def forget_inputs() -> None:
    """Forget every household's kept inputs, so the next read loads them from the workbook again."""
    _LOADED.clear()


def scenario(record: Record) -> Scenario:
    """Return the scenario the v1.7.0 loader produced, holding the saved cells the engine read, with ``LAW_FIGURES``.

    The rows such a workbook does not have are what this release reads for it (``carried_rows``): each HSA share is 0%. A
    household refused for want of a past return has the ``confirmed_zero`` of its twin. v1.7.0 held the survivor's benefit in
    dollars, and this release holds its share of the household's one benefit.
    """
    stored = record['scenario']
    one_offs = {int(year): baseline.unnumber(amount) for year, amount in stored['one_offs'].items()}
    held = baseline.scenario_from(record)
    share = input_order.SURVIVOR_SHARE_ROW
    inputs = MappingProxyType({**held.inputs, share: survivor_share(held.inputs), **carried_rows(), **confirmed_rows(record)})
    return replace(held, inputs=inputs, one_offs=MappingProxyType(one_offs), sources=LAW_FIGURES, **stored['conventions'])


def survivor_share(inputs: Mapping[int, Cell]) -> float:
    """Return the survivor's share of a stored household, which gives its stored dollars back to the last bit."""
    dollars, benefit = inputs[input_order.SURVIVOR_SHARE_ROW], inputs[input_order.BENEFIT_ROW]
    assert isinstance(dollars, int | float) and isinstance(benefit, int | float)
    share = dollars / benefit if dollars else 0.0
    if share * benefit != dollars:
        raise ValueError(f'No share of {benefit!r} is {dollars!r}.')
    return share


def as_v170(values: Mapping[int, Cell]) -> Mapping[int, Cell]:
    """Return a plan's inputs with ``V170_HSA_SHARES`` where they are v1.7.0's rule: with household budgets."""
    return values if values[DETAILED_ROW] == 1 else MappingProxyType({**values, **V170_HSA_SHARES})


def no_limits(inputs: Plan) -> Plan:
    """Return a plan, or the scenario of its workbook, whose yearly limits on 401(k) saving, an employer's money and HSA saving never bind.

    Nor do its wages withhold a benefit, and its return has no deduction for people aged 65 or over. v1.7.0 had none of these rules. Two more rules of v1.8.0 on HSA saving stay, with yearly
    budgets: none from age 65 on, and none by a survivor of the owner. No recorded plan or audit case asks for either:
    ``test_policy_h4_5.Movement`` holds that no year of one has the status of either rule, but for a year at the entered Medicare
    age, which v1.7.0 stopped too.
    """
    limits = dict.fromkeys(('C413', 'C416', 'C418', 'C419'), NO_LIMIT)
    return without_senior_deduction(without_earnings_test(replace(inputs, sources=MappingProxyType({**inputs.sources, **limits}))))


def without_earnings_test(inputs: Plan) -> Plan:
    """Return a plan, or its scenario, with exempt amounts that no wages reach, so that each benefit is received whole (task cp5-h1-4)."""
    return replace(inputs, sources=MappingProxyType({**inputs.sources, **dict.fromkeys(EXEMPT_CELLS, NO_LIMIT)}))


def without_senior_deduction(plan: Plan) -> Plan:
    """Return a plan, or the scenario of its workbook, with a deduction for people aged 65 or over that ended before the first
    plan year (task cp5-m1)."""
    return replace(plan, sources=MappingProxyType({**plan.sources, **SENIOR_ENDED}))


def with_law_figures(older: Scenario) -> Scenario:
    """Return the scenario of a workbook built before v1.8.0 with ``LAW_FIGURES``, so this release's engine can run it.

    Its cells hold v1.7.0's figures, so the HSA pays what it paid there (``as_v170``) and its benefit is the one at the claim
    age (``BENEFIT_BASES``). The file is not changed. A workbook that has the source blocks keeps its own figures and entries.
    """
    return older if older.sources else replace(older, sources=LAW_FIGURES,
                                               inputs=MappingProxyType({**as_v170(older.inputs), **BENEFIT_BASES}))


def live(workbook: Path) -> Scenario:
    """Read a recalculated workbook of either release for this release's engine (see ``with_law_figures``)."""
    return with_law_figures(load(workbook))


def load(workbook: Path) -> Scenario:
    """Read a recalculated workbook's saved cells; a file whose cells do not fit its inputs is refused."""
    return load_state_runtime_scenario(workbook)


class SavedModel(NativeAnnualModel):
    """The v1.7.0 model: every year and the opening position read from a workbook's saved cells."""

    def __init__(self, scenario: Scenario, *,
                 confirmed_payroll: Mapping[int, PayrollReturnQuote] | None = None) -> None:
        """Build the annual ledger from the saved rows of a scenario, as v1.7.0 did."""
        self.scenario = scenario
        inputs, tax = scenario.inputs, scenario.tax
        self.inputs = inputs
        self._exempt_yields = (0.0, 0.0)  # v1.7.0 taxed all interest in every state.
        opening_year = int(_number(scenario.opening_projection['B']))
        self.tables = self._tax_tables(scenario, tuple(row.year for row in scenario.years), opening_year)
        self.owner = int(inputs[97]) - 1
        self.detailed_health = inputs[101] == 1
        self.retirement_age = int(inputs[10])
        self.opening_year = opening_year
        self.opening_age = int(inputs[8])
        self.sepp_start = max(1, self.retirement_age - self.opening_age)
        self.sepp_owner_age = int(inputs[8 + self.owner]) + self.sepp_start
        # v1.7.0 held the divisor of age 72 in its code.
        self.rmd_divisors = (27.4, *(tax[f'B{row}'] for row in range(99, 132)),
                             *(tax[f'H{row}'] for row in range(99, 114)))
        wages = {row.year: (_number(row.projection['BT']), _number(row.projection['BU'])) for row in scenario.years}
        self._bind(tuple(self._period(row) for row in scenario.years), wages, confirmed_payroll)

    def _opening_state(self) -> State:
        """Start a run from the saved opening row."""
        p, r = self.scenario.opening_projection, self.scenario.opening_roth
        ownership = self.scenario.brokerage_ownership
        lookback = ((self.inputs[122], self.inputs[123]) if self.detailed_health
                    else (p['AK'] + p['AG'],) * 2)
        if ownership is not None and any((p['BE'], p['BG'], *(r[c] for c in ('AI', 'AJ', 'AK', 'AL')))):
            raise ValueError('The owned brokerage check requires zero opening retirement and HSA balances.')
        workplace_years = None
        if self.confirmed_payroll:
            first, second = (int(self.inputs[row]) for row in (93, 94))
            workplace_years = (first or (None if r['AK'] else 0), second or (None if r['AL'] else 0))
        return State(p['BC'], p['BD'], p['BE'], p['BG'],
                     tuple(r[c] for c in ('AI', 'AJ', 'AK', 'AL')),
                     (r['AC'], r['AD']), (r['AE'], r['AF']), (r['AG'], r['AH']),
                     (int(r['N']), int(r['O'])), p['BW'], p['BY'], lookback,
                     brokerage_ownership=ownership, first_workplace_roth_year=workplace_years)

    def _period(self, row: YearSnapshot) -> Period:
        """Build one year from its saved cells, with the arithmetic of the v1.7.0 engine."""
        i, p, h = self.inputs, row.projection, row.health
        age, spouse_age = int(p['C']), int(p['D'])
        owner_age = (age, spouse_age)[self.owner]
        working, filing_status = p['E'] == 'Working', p['F']
        year_tax = self.tables.for_year(row.year, i[14], p['H'], filing_status, age, spouse_age)
        single_filer = filing_status == 'Single'
        primary_only = i.get(PROFILE_ROW) == 'Single'
        survivor = not primary_only and is_joint_plan_survivor(int(p['A']), age, i[54])
        has_spouse = not (primary_only or survivor)
        baseline_returns = self.scenario.account_returns(retired=not working)
        fixed = i[38] * (1 if row.year < i[39] else i[40] / 12 if row.year == i[39] else 0)
        fixed *= i[56] if survivor else 1
        wages, deferral, hsa_contribution, match = (p[c] for c in ('I', 'J', 'K', 'L'))
        ss, other, exempt = (p[c] for c in ('N', 'O', 'AG'))
        payroll, sdi = year_tax.payroll_taxes(p['BT'], p['BU'])
        cash_income = wages - deferral - hsa_contribution + ss + other * i[86] + exempt * i[89]
        if self.detailed_health:
            medicare_count = int(h['W'] + h['X'])
            return_status = projected_return_status(i, int(p['A'])) if HISTORY[0].status in i else h['Z']
            irmaa_single = return_status == 'Single'
            medical = sum(h[c] for c in 'FGHIJK')
            owner_alive = i[121] == 1 or has_spouse
            surcharge_qualifies = not working and owner_alive and (age if i[121] == 1 else spouse_age) >= 65
            qualified = 0
            if not working and owner_alive:
                qualified = h['H'] + h['I'] + h['K'] * i[124]
                qualified += (h['F'] if h['D'] == 'COBRA' else 0)
                qualified += (h['G'] if h['E'] == 'COBRA' else 0)
                if surcharge_qualifies:
                    medical_index = (1 + i.get(132, i[14])) ** p['A']
                    qualified += (h['W'] * i[108] + h['X'] * i[109]) * medical_index
            legacy_irmaa_count = 0
        else:
            medicare_count = 0
            irmaa_single = single_filer
            legacy_irmaa_count = (1 + int(has_spouse and spouse_age >= 65)) if age >= 65 else 0
            if 130 in i:
                legacy_irmaa_count = int(not working) * (int(age >= 65) + int(has_spouse and spouse_age >= 65))
            medical = p['AY'] if working else h['P'] - h['L']
            qualified, surcharge_qualifies = (medical, True) if not working else (0, False)
        divisor = (self.rmd_divisors[min(owner_age, 120) - 72]
                   if owner_age >= max(72, i[67]) else 0)
        sepp = (i[68] == 1 and not working and self.sepp_owner_age < 60
                and owner_age < max(60, self.sepp_owner_age + 5))
        limits = annual_limits(self.scenario.tax, row.year, p['H'], i[14], single_filer)
        if limits is None:
            limit, catchup = (self.scenario.tax[c] * p['G'] for c in ('B61', 'B62'))
            roth_phaseout = None
        else:
            limit, catchup, low, high = limits
            roth_phaseout = (low, high)
        return Period(
            row, year_tax, age, spouse_age, owner_age, working, filing_status, survivor, has_spouse,
            p['G'], p['H'], baseline_returns,
            wages, deferral, hsa_contribution, match, ss, other, exempt, payroll, sdi, cash_income,
            p['AW'], max(0, p['AW'] - fixed), p['AX'], medical, qualified, medicare_count,
            surcharge_qualifies, legacy_irmaa_count, irmaa_single, (h['M'], h['N'], h['O']),
            i[35] * p['G'] if working else 0,
            (limit + (catchup if age >= 50 else 0),
             limit + (catchup if spouse_age >= 50 else 0) if has_spouse else 0), roth_phaseout,
            i[91] if has_spouse else 1, divisor, sepp, p['BT'], i[14],
            v170_surcharge.table(self.scenario.tax, row.year, p['H'], i[14], self.detailed_health),
            NO_LIMITS, NO_TEST, primary_saving(p['BT'], wages, deferral + hsa_contribution), 0.0, v170_surcharge.HALF_EACH,
        )


def _number(value: object) -> float:
    """Return a saved numeric cell."""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError('Expected a saved number.')
    return value


def model(record: Record) -> SavedModel:
    """Build the v1.7.0 model of a recorded household from its saved cells."""
    return SavedModel(scenario(record))


def entered_rows(record: Record) -> dict[int, Cell]:
    """Return the ``Inputs`` rows the v1.7.0 loader read as entered values, with the survivor's share for the dollars it made of it.

    A household with no benefit has 0 dollars at every share, so its share is the one it is entered with now.
    """
    stored = record['scenario']
    calculated = set(stored['calculated_input_rows'])
    found = {int(row): baseline.uncell(value) for row, value in stored['inputs'].items() if int(row) not in calculated}
    row = input_order.SURVIVOR_SHARE_ROW
    return found | {row: survivor_share(found) if found[input_order.BENEFIT_ROW] else plan_inputs(record).values[row]}


def carried_rows() -> dict[int, Cell]:
    """Return the ``Inputs`` rows of ``input_order.STAGED`` for a workbook without them: as the loader gives them, with ``BENEFIT_BASES``."""
    return {staged.row: None if staged.optional else staged.carry for staged in input_order.STAGED} | dict(BENEFIT_BASES)


def confirmed_rows(record: Record) -> dict[int, Cell]:
    """Return the past returns that ``confirmed_zero`` enters for a refused household, by ``Inputs`` row; none for another one."""
    if str(HISTORY[0].status) not in record['scenario']['inputs']:
        return {}  # A workbook from before the dated returns is not entered again.
    values, refused = plan_inputs(record).values, refusal(record)
    if not any(f' {entry.name} on ' in refused for entry in HISTORY):
        return {}
    return {row: values[row] for entry in HISTORY for row in (entry.magi, entry.status, entry.year)}


def law_literals(record: Record) -> dict[str, Cell]:
    """Return the tax table cells that are literals: everything the loader read but the formula cells."""
    stored = record['scenario']
    formulas = set(stored['tax_formula_cells'])
    return {place: baseline.uncell(value) for place, value in stored['tax'].items() if place not in formulas}


def calculated_inputs(record: Record) -> Iterator[tuple[int, Cell]]:
    """Yield each ``Inputs`` row the v1.7.0 loader read from a calculated cell."""
    stored = record['scenario']
    for row in stored['calculated_input_rows']:
        yield row, baseline.uncell(stored['inputs'][str(row)])


def tax_formulas(record: Record) -> Iterator[tuple[str, Cell]]:
    """Yield each tax table formula cell the v1.7.0 loader read."""
    stored = record['scenario']
    for place in stored['tax_formula_cells']:
        yield place, baseline.uncell(stored['tax'][place])


def opening_cells(record: Record) -> Iterator[tuple[str, str, Cell]]:
    """Yield each opening-row cell the v1.7.0 engine read: sheet, column and value."""
    for sheet, cells in record['facts']['opening'].items():
        for column, value in cells.items():
            yield sheet, column, baseline.uncell(value)


def year_cells(record: Record) -> Iterator[tuple[str, str, int, Cell]]:
    """Yield each annual cell the v1.7.0 engine read: sheet, column, position of the year and value."""
    for sheet, columns in record['facts']['years'].items():
        for column, values in columns.items():
            for position, value in enumerate(values):
                yield sheet, column, position, baseline.uncell(value)


def same(computed: object, saved: object) -> bool:
    """Say whether a computed value is the saved cell: numbers by hex, anything else by equality."""
    if isinstance(computed, (int, float)) and isinstance(saved, (int, float)):
        return not isinstance(computed, bool) and not isinstance(saved, bool) and float(computed).hex() == float(saved).hex()
    return not isinstance(computed, (int, float)) and not isinstance(saved, (int, float)) and computed == saved
