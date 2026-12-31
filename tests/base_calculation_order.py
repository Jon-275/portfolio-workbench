"""Static precedents of the base writer's inputs and status. This is not a host calculation."""

from collections.abc import Sequence
from graphlib import TopologicalSorter

import engine_context as ec
from workbook_formulas import Area, FormulaError, FormulaView, references

CellKey = tuple[str, str]
Dependencies = dict[CellKey, set[CellKey]]
SHEETS = {'Inputs', 'Tax_Tables', 'Asset_Allocation', 'Fund_List', ec.STATE_SHEET}
# Entry sheets a state formula may read: a formula found there is refused as a calculated source.
ENTRY_SHEETS = {'Plan Inputs', 'Risk_Settings'}
# The entered path code, which the stress end age of the market identity reads.
ENTERED = {('Risk_Trials', 'B3')}


def entered(view: FormulaView, area: Area) -> bool:
    """Whether a reference is one entered cell outside the entry sheets, and holds no formula."""
    return (area.size == 1 and (area.sheet, next(area.cells())) in ENTERED
            and not view.cell(area.sheet, next(area.cells())).is_formula)


def precedents(view: FormulaView) -> Dependencies:
    """Follow every calculated input and state formula back to its fixed and editable literals."""
    comparison = {f'{col}103': addr for col, addr in zip('BCD', ('B5', 'B21', 'B36'), strict=True)}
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
            if area.sheet == 'Income_Targeting' and sheet == ec.STATE_SHEET and address in comparison:
                target = comparison[address]
                if area.size != 1 or list(area.cells()) != [target] or view.cell(area.sheet, target).is_formula:
                    raise FormulaError(f'Unexpected comparison source at {sheet}!{address}.')
                continue
            if entered(view, area):
                continue
            if area.sheet not in SHEETS and area.sheet not in ENTRY_SHEETS:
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


def report_precedents(view: FormulaView) -> tuple[Dependencies, dict[str, set[CellKey]]]:
    """Check consumers of legacy sheet results. Their internal scheduling needs separate host checks."""
    import report_census as census

    sources = ('Risk_Data',)
    users: dict[str, set[CellKey]] = {sheet: set() for sheet in sources}
    sheets = (*census.INPUT_SHEETS, ec.STATE_SHEET, *census.RESULT_SHEETS, *census.REPORT_SHEETS)
    formulas = {(s, a): c.formula for s in sheets for a, c in view.sheet(s).items() if c.formula}
    graph: Dependencies = {(sheet, '*'): set() for sheet in sources}
    for node, formula in formulas.items():
        graph[node] = set()
        for area in references(formula, node[0], view):
            if entered(view, area):
                continue
            if area.sheet in users:
                users[area.sheet].add(node)
                graph[node].add((area.sheet, '*'))
            elif area.sheet not in sheets or area.size > 20_000:
                raise FormulaError(f'Unexpected formula source {area!r} for {node}.')
            else:
                graph[node].update((area.sheet, a) for a in area.cells() if (area.sheet, a) in formulas)
    return graph, users


def market_controls(view: FormulaView) -> Dependencies:
    """Prove the state/household check and risk context without assuming a completed market run."""
    pending = {(ec.STATE_SHEET, 'AL3'), (ec.STATE_SHEET, 'BB3')}
    allowed = SHEETS | ENTRY_SHEETS
    graph: Dependencies = {}
    while pending:
        node = pending.pop()
        sheet, address = node
        formula = view.cell(sheet, address).formula
        if not formula:
            raise FormulaError(f'Missing control formula in {sheet}!{address}.')
        graph[node] = set()
        for area in references(formula, sheet, view):
            if entered(view, area):
                continue
            if area.sheet not in allowed or area.size > 20_000:
                raise FormulaError(f'Unexpected market control source {area!r}.')
            graph[node].update((area.sheet, cell) for cell in area.cells() if view.cell(area.sheet, cell).is_formula)
        pending.update(graph[node] - graph.keys())
    return graph
