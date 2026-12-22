"""I7 readback of the first-open package without running any workbook application."""
from __future__ import annotations

from collections import Counter
import json
from pathlib import Path

import candidate_layout as layout
from example_values import host_key, verify_empty_comparison
from risk_engine import annual, ledger_view
from risk_engine.facts import plan_facts
from risk_engine.plan_inputs import load_plan_inputs
from xlsx_read import Cell, Workbook


def require_cell(sheet: str, cell: Cell, expected: object) -> None:
    """Require exact numbers (including sign of zero), text, Boolean values and empty tails."""
    actual = cell.value
    if type(actual) in (int, float) and type(expected) in (int, float):
        equal = float(actual).hex() == float(expected).hex()
    else:
        equal = type(actual) is type(expected) and actual == expected
    if not equal or cell.formula is not None or cell.data_type == 'e':
        raise ValueError(f'{sheet}!{cell.coordinate}: expected literal {expected!r}, got {cell}')


def inspect_example(path: Path) -> dict:
    """Read each declared position against the same-host model, including opening and unused rows."""
    inputs = load_plan_inputs(path)
    model = annual.AnnualModel.from_facts(inputs, plan_facts(inputs))
    run = model.run(model.baseline_returns, audit=True)
    view = ledger_view.written_view(model, run.years)
    if view.review or len(run.years) != len(model.periods):
        raise ValueError('Incomplete example plan')
    verify_empty_comparison(path)
    counts = Counter()
    with Workbook(path) as book:
        state = book['Engine_State']
        stamp = json.loads(state['B12'].value)
        if stamp['host_key'] != host_key():
            raise ValueError('Compare the saved example on its build host')
        market = book['Risk_Data']['Z1'].value
        if state['B2'].value != 'current' or market != 'none':
            raise ValueError('The initial base or market state changed')
        metadata = [None, None, view.rows + 1, view.cells['Projection', 5, 'C'],
                    view.cells['Projection', 5 + view.rows, 'C']]
        for row, expected in enumerate(metadata, 6):
            require_cell(state.title, state[f'B{row}'], expected)
        for sheet, headers in layout.headers().items():
            ledger = book[sheet]
            for row in range(layout.FIRST_ROW, layout.LAST_ROW + 1):
                for column, _ in headers:
                    require_cell(sheet, ledger[f'{column}{row}'], view.cells[sheet, row, column])
                    counts[sheet] += 1
        if sum(counts.values()) != 52_164 or len(view.cells) != 52_164:
            raise ValueError('Incomplete seven-ledger publication')
        return dict(sha256=book.package_sha256(), stamp=stamp, years=view.rows, sheets=dict(counts),
                    positions=sum(counts.values()), differences=0, base=state['B2'].value,
                    conversion=state['B101'].value, market=market, first_age=metadata[3], last_age=metadata[4])
