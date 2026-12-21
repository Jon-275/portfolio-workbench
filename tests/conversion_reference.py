"""Price the product's conversion block from Python plan entries only."""
from __future__ import annotations

from string import ascii_uppercase

from engine_conversion_fixture import Request, STATUS, expected
from risk_engine.annual import AnnualModel
from risk_engine.facts import plan_facts
from risk_engine.plan_inputs import PlanInputs

DEFAULT: Request = (0., 0., 250000.)
DETAIL = 'Conversion Detail'
PLACES = tuple(f'{col}{row}' for row in range(5, 60) for col in ascii_uppercase[:22])
Block = dict[str, str | float]


def price(model: AnnualModel, settings: Request) -> Block:
    """Return the populated slots. Only status cells and negative zero change on publication."""
    ledger, _ = expected(1, model, settings)
    block: Block = {}
    for (_, group, row, col), value in ledger.items():
        if group != 0:
            continue
        if not (1 <= row <= 55 and 1 <= col <= 22):
            raise ValueError('Unexpected conversion detail coordinate.')
        place = f'{ascii_uppercase[col - 1]}{row + 4}'
        if row <= 53 and col == 3:
            if value not in (1, 2, 3, 4):
                raise ValueError(f'Unknown row status {value}.')
            block[place] = STATUS[int(value) - 1]
        else:
            block[place] = value or 0.
    return block


def detail_cells(inputs: PlanInputs, settings: Request = DEFAULT) -> dict[tuple[str, str], str | float | None]:
    """Return the 1,210 cells in A5:V59, including all intentionally empty positions."""
    block = price(AnnualModel.from_facts(inputs, plan_facts(inputs)), settings)
    return {(DETAIL, place): block.get(place) for place in PLACES}
