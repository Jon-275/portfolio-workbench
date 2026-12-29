"""Run the age-105 filing regression in a disposable Calc profile on a prebuilt product candidate.

PYTHONPATH=tools:tests python tests/market_history.py NEW_FOLDER
"""
from __future__ import annotations

import argparse
from hashlib import sha256
from pathlib import Path
from typing import Sequence

import calc_binary
from cell_numbers import CellNumbers
import engine_candidate_workbook
import engine_fixture as fixture
import engine_parity as parity
import engine_state_calc as calc
import input_order
import market_transaction as market
from package_macro import verify_engine_candidate
from risk_engine.ledger import FIRST_ROW, HEALTHCARE_HEALTHCARE_STATUS as STATUS
from risk_engine.ledger import HEALTHCARE_MEDICARE_INCOME_SURCHARGE as SURCHARGE
from risk_engine.facts import assumptions, plan_facts
from risk_engine.market import path_specs, priced_model
from risk_engine.plan_inputs import PlanInputs, load_plan_inputs
from xlsx_values import write_values


# Both displayed plans start with an opening balance, then one or two projected years.
STATUS_CELLS = tuple(f'{STATUS.column}{FIRST_ROW + year}' for year in (1, 2))
BASE = ('?Engine_State!B2', '?Report_Data!Q2', f"{STATUS.sheet}!{':'.join(STATUS_CELLS)}")
AREAS = (*BASE, '?Risk_Data!Z1', '?Engine_State!AL6', '?Path_Ledger!H3',
         'Path_Ledger!B3', '?Path_Ledger!E3', 'Path_Ledger!K3', 'Path_Ledger!A7:H131')
ACTIONS = ('CalculatePlan', 'CalculateMarket', 'ViewPath')


def edits(end: int, premium: int = 3000, version: str = input_order.NATIVE_VERSION) -> dict[str, dict[str, object]]:
    """A funded active plan with enough taxable assets for the missed charge to change the path, on a layout version."""
    entries = input_order.fixture_entries({
        'D8': 64, 'D53': end, 'D101': 1, 'D104': 65, 'D108': premium, 'D25': 1000000, 'D51': 1000000,
        'D138': 'Single', 'D122': 0, 'D140': 2025, 'D139': 'Single', 'D123': 500000, 'D141': 2026}, version)
    return {'Plan Inputs': entries, 'Risk_Settings': {'B29': 1, 'B30': 137, 'B32': 0},
            'Path_Ledger': {'B3': 2204}}


def commands() -> list[str]:
    """Read the same selected stress on either side of an edit, then clear the stress-only date."""
    result = ['call CalculatePlan', 'capture withheld ' + ' '.join(BASE), f'plan 4 {input_order.ROWS[108]} n {fixture.encode(3000.)}']
    for age in (65, 66):
        if age == 66:
            result.append(f'plan 4 {input_order.ROWS[53]} n {fixture.encode(66.)}')
        result.extend(['call CalculatePlan', f'inputs base{age}.txt', 'call CalculateMarket', f'inputs market{age}.txt',
                       'call ViewPath', f'capture age{age} ' + ' '.join(AREAS)])
    result.extend([f'plan 4 {input_order.ROWS[53]} n {fixture.encode(65.)}', f'plan 4 {input_order.ROWS[141]} b', 'call CalculatePlan', 'call CalculateMarket',
                   'capture missing ' + ' '.join(AREAS)])
    return result


def outcomes(lines: Sequence[str]) -> None:
    """Check each product outcome including the intended refusal boundary."""
    stages = ('CalculatePlan', *ACTIONS, *ACTIONS, *ACTIONS[:2])
    for index, (action, result) in enumerate(zip(stages, lines, strict=True), 1):
        expected = 'failed' if index == len(stages) else 'done'
        if (not result.startswith(f'call {action} -> {expected}|') or 'could not be restored' in result
                or 'Could not refresh' in result):
            raise ValueError(f'Unexpected product outcome: {result}.')
    if 'Check the market assumptions.' not in lines[-1]:
        raise ValueError('A missing stress-only date must block the market calculation.')


# Tier 4 of 2027, (460.60 + 88.30) a month, one year of prices later (cp5-h5a).
TIER_4_IN_2028 = (460.6 + 88.3) * 12 * (1.025 ** 2 / 1.025)


def reference(plan: PlanInputs) -> market.Cells:
    """Reprice code 2204 independently and pin the observed Medicare surcharge in year two."""
    spec = next(s for s in path_specs(plan, assumptions(plan), pairs=1) if s.code == 2204)
    model = priced_model(plan, spec)
    path = model.run(spec.returns, audit=True)
    if path.years[1].audit[SURCHARGE.sheet][SURCHARGE.column] != TIER_4_IN_2028 or not model.periods[1].irmaa_single:
        raise ValueError('Reference lost the Single opening-year return.')
    result: market.Cells = {}
    prior = path.opening_balance
    numbers = CellNumbers()
    for row, year in enumerate(path.years, 7):
        values = (year.age, year.year, prior, year.real_balance, year.nominal_balance,
                  year.real_shortfall, year.real_cut, int(year.short))
        for col, value in zip('ABCDEFGH', values, strict=True):
            cell = f'{col}{row}'
            result['Path_Ledger', cell] = numbers.cell(f'Path_Ledger!{cell}', float(value))
        prior = year.nominal_balance
    return result


def compare(short: market.Cells, long: market.Cells) -> None:
    """Requiring both identical numerical paths and the full shape prevents a vacuous comparison."""
    if len(short) != 41 * 8:
        raise ValueError('Incomplete longevity path.')
    market.identical('age 65 versus age 66', short, long)


def display(inputs: PlanInputs) -> market.Cells:
    """Count the opening balance on the report and only projected years in healthcare."""
    years = len(plan_facts(inputs).years)
    cells: market.Cells = {('Report_Data', 'Q2'): float(years + 1)}
    for index in range(years):
        cells[STATUS.sheet, STATUS_CELLS[index]] = 'OK'
    return cells


def verify(candidate: Path, folder: Path) -> None:
    """Check post-action inputs, path values, stale markers, previous display and sheet protection."""
    paths: list[market.Cells] = []
    protected, withheld = market.parse((folder / 'withheld.txt').read_text('ascii').splitlines(), BASE)
    market.identical('missing premium', {('Engine_State', 'B2'): 'current', ('Report_Data', 'Q2'): 0.,
                                           (STATUS.sheet, STATUS_CELLS[0]): 'Missing Medicare cost'}, withheld)
    flags = {protected}
    for age in (65, 66):
        inputs = load_plan_inputs(candidate, overrides=edits(age))
        for tag in ('base', 'market'):
            blocks = fixture.base_blocks(inputs)
            if tag == 'market':
                blocks['Market'] = fixture.plan_blocks(inputs, [float(inputs.values[14])])['Market']
            expected = folder / f'{tag}{age}-expected.txt'
            fixture.write_blocks(expected, blocks)
            if expected.read_text('ascii').splitlines() != (folder / f'{tag}{age}.txt').read_text('ascii').splitlines():
                raise ValueError(f'Incorrect {tag} typed inputs for age {age}.')
        protected, cells = market.parse((folder / f'age{age}.txt').read_text('ascii').splitlines(), AREAS)
        flags.add(protected)
        controls: market.Cells = {
            ('Engine_State', 'B2'): 'current', **display(inputs),
            ('Risk_Data', 'Z1'): 'current', ('Engine_State', 'AL6'): 'OK', ('Path_Ledger', 'H3'): 'current',
            ('Path_Ledger', 'B3'): 2204., ('Path_Ledger', 'E3'): 2204., ('Path_Ledger', 'K3'): 2204.}
        if age == 65:
            short_controls = controls.copy()
        market.identical(f'age {age}', controls | reference(inputs), cells)
        paths.append({k: v for k, v in cells.items() if k not in controls})
    compare(*paths)
    protected, cells = market.parse((folder / 'missing.txt').read_text('ascii').splitlines(), AREAS)
    if flags != {protected}:
        raise ValueError('Sheet protection changed.')
    short_controls.update({('Risk_Data', 'Z1'): 'invalid', ('Path_Ledger', 'H3'): 'stale',
                     ('Engine_State', 'AL6'): 'Enter the matching tax year for the opening-year return on Plan Inputs row 51'})
    market.identical('missing date', short_controls | paths[0], cells)


def run(candidate: Path, root: Path) -> None:
    """Use the established exact output bridge without changing the product's reader or calculations."""
    pinned = sha256(candidate.read_bytes()).digest()
    verify_engine_candidate(candidate)
    root.mkdir(parents=True)
    profile, plan, folder = root / 'profile', root / 'plan.xlsm', root / 'captured'
    write_values(candidate, plan, edits(65, premium=0))
    verify_engine_candidate(plan)
    created = parity.create_profile(profile)
    if created.status != 'done':
        raise ValueError(created)
    calc_binary.install(profile, market=True)
    result = calc.run_commands(profile, plan, folder, commands(), limit=1800)
    if result.outcome.status != 'done' or pinned != sha256(candidate.read_bytes()).digest():
        raise ValueError(result)
    outcomes(result.results)
    verify(candidate, folder)
    print('Age-105 stress verified across missing cost, both base horizons and a missing date.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path)
    run(engine_candidate_workbook.candidate(build=False), parser.parse_args().folder)
