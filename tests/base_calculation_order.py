"""Static precedents of the base writer's inputs and status. This is not a host calculation."""

from collections.abc import Sequence
from graphlib import TopologicalSorter

import engine_context as ec
from workbook_formulas import FormulaError, FormulaView, references

CellKey = tuple[str, str]
Dependencies = dict[CellKey, set[CellKey]]
SHEETS = {'Inputs', 'Tax_Tables', 'Asset_Allocation', ec.STATE_SHEET}


def precedents(view: FormulaView) -> Dependencies:
    """Follow every calculated input and state formula back to its fixed and editable literals."""
    pending = set(ec.closure(view).derived)
    pending.update((ec.STATE_SHEET, a) for a, c in view.sheet(ec.STATE_SHEET).items() if c.is_formula)
    graph: Dependencies = {}
    while pending:
        node = pending.pop()
        sheet, address = node
        formula = view.cell(sheet, address).formula
        if sheet not in SHEETS or not formula:
            raise FormulaError(f'Unexpected calculated source at {sheet}!{address}.')
        graph[node] = set()
        for area in references(formula, sheet, view):
            if area.sheet not in SHEETS and area.sheet != 'Plan Inputs':
                raise FormulaError(f'{sheet}!{address} depends on {area.sheet}.')
            if area.size > 20_000:
                raise FormulaError(f'Unbounded reference at {sheet}!{address}.')
            for cell in area.cells():
                if view.cell(area.sheet, cell).is_formula:
                    graph[node].add((area.sheet, cell))
        pending.update(graph[node] - graph.keys())
    TopologicalSorter(graph).prepare()  # Refuse even a cycle wholly within one worksheet.
    return graph


def unresolved(graph: Dependencies, visits: Sequence[str]) -> set[CellKey]:
    """Each visit resolves only its own sheet, in dependency order, starting with all formulas dirty."""
    ordered = tuple(TopologicalSorter(graph).static_order())
    ready: set[CellKey] = set()
    for sheet in visits:
        for node in ordered:
            if node[0] == sheet and graph[node] <= ready:
                ready.add(node)
    return set(graph) - ready
