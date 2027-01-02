"""Check scheduled bills in the base ledger, both market policies and the saved report."""
from __future__ import annotations

import argparse
from collections.abc import Callable
from itertools import islice
from math import isclose, isfinite
from pathlib import Path
import sys
from tempfile import TemporaryDirectory

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))
from dashboard_acceptance import validate_fixed_headline
from fixtures import COMMON
from fund_overlay import with_classes
import input_order
from risk_engine import market, market_batch
from risk_engine.facts import assumptions, plan_facts
from risk_engine.generator import normal_draws
from risk_engine.market_layout import FUNDING_ANNUAL_FIRST, funding_paths, trial
from risk_engine.native_annual import NativeAnnualModel
from risk_engine.paths import Guardrail
from risk_engine.plan_inputs import PlanInputs, load_plan_inputs
from workbook_recalc import clear_formula_results, recalculate
from xlsx_read import Sheet, Workbook, col_letter
from xlsx_values import write_values


def close(actual: object, expected: float, label: str) -> None:
    """Require a finite reported number within the fixture tolerance."""
    if type(actual) not in (int, float) or not isclose(actual, expected, rel_tol=2e-14, abs_tol=1e-6):
        raise AssertionError(f'{label}: expected {expected}, found {actual}')


def fixture_settings() -> dict:
    """Four years span two joint bills, a survivor bill, an explicit zero and an out-of-range bill."""
    # Two bills share the first year, an explicit zero follows, the last entry
    # falls in a survivor year, and the age-58 base plan ends before the 2033 bill.
    inputs = {**COMMON['Inputs'], 'D137': 'Joint', 'B130': 2026,
              **{f'{col}{row}': None for row in (76, 78, 80) for col in 'BC'}, 'D53': 58, 'D54': 55, 'D14': .025, 'D15': 1, 'D16': 1,
              'D25': 90000, 'D51': 90000, 'D37': 7500, 'D56': .8, 'D101': 0,
              'B75': 2027, 'C75': 600, 'B77': 2027, 'C77': 1400, 'B79': 2029, 'C79': 0,
              'B81': 2033, 'C81': 8700, 'B82': 2028, 'C82': 3000}
    assets = {**COMMON['Asset_Allocation'], 'C6': .40,
              **{f'{col}{row}': int(row == 26) for row in range(26, 31) for col in 'BCDE'}}
    return with_classes({
        'Inputs': inputs, 'Asset_Allocation': assets,
        'Risk_Settings': {'B6': 1, 'B7': .4, 'B8': .5, 'B29': 1, 'B30': 3, 'B31': 1,
                          'B32': 1, 'B33': .03, 'B34': 0, 'B35': -.05, 'B36': .12}})


def compare_trial(sheet: Sheet, row: int, expected: tuple) -> None:
    """Compare the complete stored outcome through both annual histories and the final context."""
    if len(expected) != trial.SIGNATURE_COLUMN:
        raise AssertionError('Incomplete reference trial.')
    for column, value in enumerate(expected, 1):
        address = f'{col_letter(column)}{row}'
        actual = sheet[address].value
        if type(value) in (int, float):
            close(actual, value, f'{trial.SHEET}!{address}')
        elif actual != value and not (value is None and actual == ''):
            raise AssertionError(f'Unexpected stored value at {trial.SHEET}!{address}.')


def check_expense_values(book: Workbook, inputs: PlanInputs, first: int) -> None:
    """Independently reconstruct the bills at entered and simulated prices, including the survivor year."""
    schedule = {2027: first, 2028: 3000, 2029: 0, 2033: 8700}
    if inputs.one_offs != schedule or inputs.risk.pairs != 1 or inputs.risk.seed != 3:
        raise AssertionError('Unexpected bill schedule or market settings.')
    for key, expected in [('C79', 0), ('C76', None)]:
        sheet, cell = input_order.literal_location(key, **input_order.layout_of(book))
        value = book[sheet][cell].value
        if expected is None:
            if value not in (None, ''):
                raise AssertionError('An unused amount must stay blank.')
        else:
            close(value, expected, 'Explicit zero expense')

    prices = []
    price = 1.
    for shocks in normal_draws(3, 1, 4):
        price *= 1 + min(.12, max(-.05, .025 + .03 * shocks[-1]))
        prices.append(price)
    projection = book['Projection']
    funding = book[funding_paths.DATA_SHEET]
    if book['Engine_State']['B8'].value != 5:
        raise AssertionError('The plan must end before the 2033 expense.')
    for year, price in enumerate(prices, 1):
        row, dollars = year + 5, schedule.get(2026 + year, 0)
        close(projection[f'G{row}'].value, 1.025 ** year, f'Base price in year {year}')
        close(projection[f'AX{row}'].value, dollars * 1.025 ** year, f'Base bill in year {year}')
        if projection[f'F{row}'].value != ('MFJ' if year == 1 else 'Single'):
            raise AssertionError('Expected survivor spending after the first year.')
        # With one fixed path all three ranked funding histories come from that same path.
        start = FUNDING_ANNUAL_FIRST + year * funding_paths.FIELD_COUNT
        for history in range(funding_paths.FIRST_ROW, funding_paths.LAST_ROW + 1):
            for offset, amount in [(0, 2026 + year), (2, price), (6, dollars * price)]:
                address = f'{col_letter(start + offset)}{history}'
                close(funding[address].value, amount, f'{funding_paths.DATA_SHEET}!{address}')

    risk = book['Risk_Data']
    context, stamp = risk['Z8'].value, risk['Z7'].value
    if not context or type(stamp) not in (int, float) or not isfinite(stamp) or stamp <= 0:
        raise AssertionError('Missing market context or refresh date.')
    base = NativeAnnualModel.from_facts(inputs, plan_facts(inputs))
    plans = market_batch.planned_openings(inputs, base)
    specs = market.path_specs(inputs, assumptions(inputs), pairs=1)
    for index, (code, spec) in enumerate(zip((1, 1001), islice(specs, 2), strict=True)):
        if spec.code != code or spec.flexible != (code == 1001):
            raise AssertionError('Expected the fixed and flexible pair in order.')
        annual = market.path_model(inputs, spec)
        options = dict(guardrail=Guardrail(*inputs.risk.guardrail), planned_openings=plans) if spec.flexible else {}
        path = annual.run(spec.returns, audit=True, **options)
        for year, (period, price) in enumerate(zip(annual.periods, prices, strict=True), 1):
            close(period.cpi, price, f'Trial {code} price in year {year}')
            close(period.one_off, schedule.get(2026 + year, 0) * price, f'Trial {code} bill in year {year}')
            if period.filing_status != ('MFJ' if year == 1 else 'Single'):
                raise AssertionError(f'Trial {code} lost the survivor transition.')
        if first == 2000 and spec.flexible and not path.years[1].real_cut > 0:
            raise AssertionError('The flexible case must cut living costs in the survivor bill year.')
        expected = market_batch._trial_row(code, annual, path, context, stamp)
        compare_trial(book[trial.SHEET], trial.FIRST + index, expected)


def check_current(entered: Path, saved: Path, first: int, probability: int) -> None:
    """Compare each refreshed report with its own entered plan and independent schedule."""
    inputs = load_plan_inputs(entered)
    with Workbook(saved) as book:
        if book['Engine_State']['B2'].value != 'current' or book['Risk_Data']['Z1'].value != 'current':
            raise AssertionError('Both base and market results must be current.')
        check_expense_values(book, inputs, first)
        validate_fixed_headline(book['Summary'], probability, book['Risk_Data']['BB5'].value)
        for row in (trial.FIRST, trial.FIRST + 1):
            close(book[trial.SHEET][f'D{row}'].value, probability, 'Fixed or flexible stored success')
            if not probability:
                close(book[trial.SHEET][f'E{row}'].value, 55, 'First unfunded age in the market trial')
        if not probability and not str(book['Summary']['B8'].value).startswith('First shortfall at age 55'):
            raise AssertionError('The Summary must show the age of the first unfunded bill.')


def check_stale(book: Workbook) -> None:
    """A changed input withholds the Summary until a new calculation posts both sets of results."""
    state, summary = book['Engine_State'], book['Summary']
    if state['B2'].value != 'stale' or book['Risk_Data']['Z1'].value != 'stale':
        raise AssertionError('Changing only a bill amount must invalidate both calculations.')
    banner = state['B3'].value
    if not banner or banner not in [cell.value for cell in summary.rows.get(1, {}).values()]:
        raise AssertionError('Missing stale base banner on the Summary.')
    if any(summary[address].value not in (None, '') for address in ('F12', 'K22')):
        raise AssertionError('A stale market headline or status is still visible.')
    close(book['Projection']['AX6'].value, 2000 * 1.025, 'Last posted first-year bills')


def edited_report(saved: Path, root: Path, revision: dict, office: str) -> None:
    """Recalculate only formulas on a disposable edit with the original ledger still in place."""
    changed, clean, out = root / 'edited.xlsx', root / 'stale.xlsx', root / 'out'
    write_values(saved, changed, revision)
    clear_formula_results(changed, clean)
    out.mkdir()
    with Workbook(recalculate(clean, out, root / 'profile', office, 600)) as book:
        check_stale(book)


def verify(source: Path, root: Path, office: str, *, refresh: Callable[..., object] | None = None) -> None:
    """Refresh the base and market before and after increasing just one bill."""
    if refresh is None:
        from example_reference import refresh
    entered, saved = root / 'entered.xlsx', root / 'saved.xlsx'
    write_values(source, entered, fixture_settings())
    refresh(entered, saved, soffice=office, timeout=600)
    check_current(entered, saved, 2000, 1)
    revision = {'Inputs': {'C77': 100000}}
    edited_report(saved, root, revision, office)
    revised, refreshed = root / 'revised.xlsx', root / 'refreshed.xlsx'
    write_values(entered, revised, revision)
    refresh(revised, refreshed, soffice=office, timeout=600)
    check_current(revised, refreshed, 100600, 0)
    print('PASS scheduled bills in base, fixed and flexible years. A larger bill changes the funding result.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path)
    parser.add_argument('--soffice', default='soffice')
    options = parser.parse_args()
    with TemporaryDirectory() as directory:
        verify(options.workbook, Path(directory), options.soffice)
