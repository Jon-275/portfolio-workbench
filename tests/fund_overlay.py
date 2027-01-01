"""Enter the five asset classes of v1.8.0 and earlier in a workbook whose plan is made of funds.

The recorded plans, and every figure recorded for them, have asset classes: a return, a volatility and two yields each, a
table of correlations and three mixes. ``fund_cells`` writes those figures over five listed funds with a fund fee of 0, so a
new build reads the same assets in the same order and must give the recorded figures. Some of those cells are locked, so a
test writes them into a file and a person cannot. ``own_fund_cells`` uses a person's own funds and entry cells alone. Each
moves with no other fund, so it holds a plan whose asset classes have no correlation.
"""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import replace
from functools import lru_cache
from pathlib import Path

from openpyxl import load_workbook

import fund_layout as layout
from example_inputs import class_asset_cells, class_example_cells
from fund_risk import FUNDS
from input_order import SHEET, literal_location
from risk_engine.plan_inputs import PlanInputs

Cells = dict[str, dict[str, object]]
# Funds whose type sets no limit on the income yield, in the place of US stocks, international stocks, bonds, cash and property.
TICKERS = ('VTI', 'VEA', 'BND', 'AGG', 'VNQ')
# The early-loss tests of the older plans shock their first two assets alone.
SHOCKED = ('Y', 'Y', 'N', 'N', 'N')
CLASS_NAMES = ('US equity', 'International equity', 'Bonds (taxable)', 'Cash / money market', 'Real assets / REIT')
CLASS_ROWS, CORRELATION_ROWS, MIX_STARTS = range(6, 11), range(16, 21), (26, 35, 44)
OWN = tuple(f'CLASS{number}' for number in range(1, 6))


@lru_cache(maxsize=1)
def _template() -> Mapping[str, object]:
    """The asset classes of the example, as the build template and every release up to v1.8.0 hold them."""
    book = load_workbook(Path(__file__).resolve().parents[1] / 'workbook' / 'build-template.xlsx')
    held = {cell.coordinate: cell.value for row in book[layout.ASSET_SHEET]['A6:F20'] for cell in row if cell.value is not None}
    return {**held, **class_asset_cells()}


def classes(edits: Mapping[str, object]) -> dict[str, object]:
    """The figures of the five asset classes after some edits, by the address v1.8.0 has them at."""
    held = _template()
    figures = {f'{column}{row}' for row in CLASS_ROWS for column in 'BCDE'}
    figures |= {f'{column}{row}' for row in CORRELATION_ROWS for column in 'BCDEF'}
    figures |= {f'{column}{start + place}' for start in MIX_STARTS for place in range(5) for column in layout.ACCOUNT_COLUMNS}
    if unknown := set(edits) - figures:
        raise ValueError(f'No asset class holds {sorted(unknown)}.')
    return {address: edits.get(address, held[address]) for address in sorted(figures)}


def _mixes(held: Mapping[str, object], tickers: tuple[str, ...]) -> dict[str, object]:
    """The funds of the plan and the shares of the three mixes."""
    cells: dict[str, object] = {f'A{row}': '' for row in layout.PLAN_ROWS} | {
        f'A{row}': ticker for row, ticker in zip(layout.PLAN_ROWS, tickers)}
    for start, older in zip(layout.MIX_ROWS, MIX_STARTS, strict=True):
        for place in range(layout.PLAN_FUNDS):
            cells |= {f'{column}{start + place}': held[f'{column}{older + place}'] if place < len(tickers) else ''
                      for column in layout.ACCOUNT_COLUMNS}
    return cells


def fund_cells(edits: Mapping[str, object] | None = None) -> Cells:
    """The cells that make five listed funds hold the asset classes, with their correlations."""
    held = classes(edits or {})
    rows = {ticker: layout.FUND_ROW + FUNDS.index(ticker) for ticker in TICKERS}
    listed: dict[str, object] = {}
    for older, (ticker, row), shocked in zip(CLASS_ROWS, rows.items(), SHOCKED, strict=True):
        listed |= {f'D{row}': held[f'B{older}'], f'E{row}': 0, f'F{row}': held[f'C{older}'], f'G{row}': held[f'D{older}'],
                   f'H{row}': held[f'E{older}'], f'M{row}': shocked}
        for column, other in zip('BCDEF', rows.values(), strict=True):
            place = layout.get_column_letter(layout.CORRELATION_COLUMN + 1 + other - layout.FUND_ROW)
            listed[f'{place}{row}'] = held[f'{column}{older + 10}']
    return {layout.ASSET_SHEET: _mixes(held, TICKERS), layout.FUND_SHEET: listed}


def own_fund_cells(edits: Mapping[str, object] | None = None) -> Cells:
    """The entries that make five own funds hold asset classes with no correlation between them."""
    held = classes(edits or {})
    for i, row in enumerate(CORRELATION_ROWS):
        if any(held[f'{column}{row}'] != int(i == j) for j, column in enumerate('BCDEF')):
            raise ValueError('An own fund that moves with no other holds no correlation.')
    entries: dict[str, object] = {}
    for older, name, row, shocked in zip(CLASS_ROWS, OWN, layout.OWN_ROWS, SHOCKED):
        entries |= {f'A{row}': name, f'B{row}': f'Fictional asset class {name[-1]}', f'D{row}': held[f'B{older}'], f'E{row}': 0,
                    f'F{row}': held[f'C{older}'], f'G{row}': held[f'D{older}'], f'H{row}': held[f'E{older}'], f'M{row}': shocked,
                    f'N{row}': 'VTI', f'O{row}': 0, f'P{row}': 'N'}
    return {layout.ASSET_SHEET: _mixes(held, OWN), layout.FUND_SHEET: entries}


def with_classes(overrides: Mapping[str, Mapping[str, object]]) -> Cells:
    """The entries of a recorded plan in a new build: its asset classes as funds, and the plan-wide fee of its example."""
    result: Cells = {sheet: dict(cells) for sheet, cells in overrides.items() if sheet != layout.ASSET_SHEET}
    fee_sheet, fee = literal_location('B131', ordered=True)
    if fee_sheet != SHEET:
        raise ValueError('The plan-wide fee has moved.')
    result.setdefault(SHEET, {}).setdefault(fee, class_example_cells()['B131'])
    return {**result, **fund_cells(overrides.get(layout.ASSET_SHEET))}


def as_funds(recorded: PlanInputs) -> PlanInputs:
    """A recorded plan as a new build reads it once ``with_classes`` is entered: the same assets under the funds' names."""
    mix = replace(recorded.allocation, asset_names=TICKERS)
    return replace(recorded, allocation=mix, early_loss=tuple(flag == 'Y' for flag in SHOCKED),
                   state_exempt=(False,) * len(TICKERS))
