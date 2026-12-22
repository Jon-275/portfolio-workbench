"""Read and independently check each funding request in the shipped example."""
from __future__ import annotations

from math import isfinite
from pathlib import Path
from unittest.mock import patch

from risk_engine import annual, funding, funding_direct, ledger
from risk_engine.facts import plan_facts
from risk_engine.plan_inputs import load_plan_inputs
from xlsx_read import Workbook


def require_request(year: int, facts: funding.QuoteFacts, passes: tuple[funding_direct.Selection, ...],
                    draw: object, posted: object) -> float:
    """Restore a forced distribution only when the selected draw is the mandatory amount."""
    if facts.ownership is not None:
        raise ValueError(f'{year}: owned brokerage is not available for the shipped example.')
    if not passes or any(type(x) not in (int, float) or not isfinite(x) for x in (draw, posted)):
        raise ValueError(f'{year}: missing selection or invalid request.')
    selected = passes[-1]
    winner = float(selected.draw)
    expected = 0.0 if winner == facts.allocation.mandatory else winner
    if float(draw).hex() != winner.hex() or float(posted).hex() != expected.hex():
        raise ValueError(f'{year}: selected {winner}, found draw {draw} and posted request {posted}.')
    request = facts.allocation.mandatory if posted == 0 else float(posted)
    legal = funding._legal(facts, selected.points)
    if float(request).hex() != winner.hex() or funding_direct.next_legal_request(request, legal) != request:
        raise ValueError(f'{year}: {request} is outside the selected pass legal set.')
    return request


def inspect_requests(path: Path) -> dict:
    """Capture arguments in one annual run, then independently reprice each year's selection."""
    inputs = load_plan_inputs(path)
    model = annual.AnnualModel.from_facts(inputs, plan_facts(inputs))
    with patch.object(annual, 'solve_funding_recorded', wraps=funding.solve_funding_recorded) as solve:
        run = model.run(model.baseline_returns, audit=True)
    if not len(run.years) == len(model.periods) == len(solve.call_args_list):
        raise ValueError('Need one recorded funding call per posted year.')
    checked = []
    with Workbook(path) as book:
        sheet = book['Funding_Detail']
        for row, (result, call) in enumerate(zip(run.years, solve.call_args_list, strict=True), ledger.FIRST_ROW):
            year = result.year
            cells = [sheet[f'{column}{row}'] for column in ('A', 'D', 'E')]
            if cells[0].value != year or any(c.formula is not None or c.data_type == 'e' for c in cells):
                raise ValueError(f'{year}: expected saved funding values at row {row}.')
            facts = funding.quote_facts(*call.args)
            _, passes = funding.solve_funding_counted(*call.args, **call.kwargs)
            request = require_request(year, facts, passes, cells[1].value, cells[2].value)
            checked.append(dict(year=year, request=float(request).hex(), passes=len(passes),
                                mandatory=request == facts.allocation.mandatory,
                                capacity=request == facts.allocation.capacity))
    return dict(years=len(checked), checked=checked)
