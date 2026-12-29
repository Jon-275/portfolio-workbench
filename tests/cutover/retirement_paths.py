"""Trace dependencies after they leave the ten worksheets scheduled for retirement.

Keep a separate exact list for each dependency family. A formula can read several
families. Record a shortest path from each affected report cell to the surviving
reader where it enters the retired model. The complete C0 inventory still owns
internal dependencies, non-cell formulas, VBA and manual refresh paths.
"""
from __future__ import annotations

from bisect import bisect_left, bisect_right
from collections import defaultdict, deque
from collections.abc import Iterator
from hashlib import sha256

from lxml import etree
from openpyxl.formula.translate import Translator
from openpyxl.utils import rows_from_range

from cutover.workbook_readers import market_helpers
from risk_cleanup import _linked_drawings
from workbook_formulas import FormulaView, X, address_of, references

REPORTS = frozenset(('Start Here', 'Summary', 'Planning Metrics', 'Income_Targeting', 'Appendix',
                     'Annual Detail', 'Risk Results', 'Conversion Detail', 'Report_Data'))
# Sorted reader coordinates, joined with newlines. Include workbook names and
# resolve references to them at their call sites. The C0 census precedes P2.
BOUNDARY = {
    'Market_Paths': (142, 'b6493c086bf821d45c72be91f2389bbbc9b0003b45595ae6c5ed815aebfb555f'),
    'Trial_Inputs': (5070, '9cbdd62d53d800cbe4411b5b424f3ef8f14e056e8b6ed7e3c5243a01b35b99de'),
    'Trial_Projection': (2672, '5d41f80a2a8695d19dcc6caf375424635e40d0f30858cf58d7aa0ca4aa22dd0b'),
    'Trial_Cash_Flow': (2155, 'e42187f2abd7d543bf4e8f8e104056fd32badc5fdbac0dea1f0be4f8bab94056'),
    'Trial_Healthcare': (128, '35088d3b204d69bba3d341263591f984cc6b570e4da8efaeed99d151c0fe22a4'),
    'Trial_Roth_Access': (0, ''), 'Trial_Checks': (0, ''), 'Trial_Funding_Calc': (0, ''),
    'Targeting_Calc': (0, ''), 'Random_Numbers': (0, ''),
}


def _paths(roots: list[str], readers: dict[str, set[str]]) -> dict[str, list[str]]:
    """Follow consumers, including intermediate sheets. Visit cyclic dependencies only once."""
    queue = deque(roots)
    parent = dict.fromkeys(roots, '')
    report = {}
    while queue:
        here = queue.popleft()
        if here.partition('!')[0] in REPORTS:
            chain = [here]
            while parent[chain[-1]]:
                chain.append(parent[chain[-1]])
            report[here] = chain
        for child in sorted(readers.get(here, ())):
            if child not in parent:
                parent[child] = here
                queue.append(child)
    return report


def report_formulas(view: FormulaView, sheet: str) -> Iterator[tuple[str, str]]:
    """Include the linked chart series and relative formulas on every affected report row."""
    part = view.parts[sheet]
    root = etree.fromstring(view.archive.read(part))
    number = 0
    for rule in root.iter(X + 'cfRule', X + 'dataValidation'):
        number += 1
        kind = etree.QName(rule).localname
        scope = rule.getparent() if kind == 'cfRule' else rule
        ranges = scope.get('sqref', '').split()
        if not ranges:
            raise ValueError(f'No target for {sheet} {kind} {number}.')
        origin = ranges[0].split(':')[0]
        for child in rule:
            tag = etree.QName(child).localname
            if tag not in ('formula', 'formula1', 'formula2') or not child.text:
                continue
            translate = Translator('=' + child.text.removeprefix('='), origin=origin)
            unique = {translate.translate_formula(ref)[1:] for area in ranges
                      for row in rows_from_range(area) for ref in row}
            for formula in sorted(unique):
                yield f'{sheet}!@{kind}{number}/{tag}', formula
    linked = _linked_drawings(view.archive, set(view.archive.namelist()), part)
    for path in sorted(linked):
        if path.startswith('xl/charts/') and path.endswith('.xml'):
            chart = etree.fromstring(view.archive.read(path))
            for i, node in enumerate(chart.iter('{*}f')):
                if not node.text:
                    raise ValueError(f'Empty chart reference in {path}')
                yield f'{sheet}!@{path}#{i}', node.text


def trace(view: FormulaView) -> dict:
    """Index all surviving formulas by column so large ranges never expand into empty cells."""
    columns = defaultdict(lambda: defaultdict(list))
    jobs = {}
    for sheet in view.sheetnames:
        if sheet in BOUNDARY:
            continue
        for address, cell in view.sheet(sheet).items():
            if cell.formula is None:
                continue
            label = f'{sheet}!{address}'
            jobs[label] = (sheet, cell.formula)
            col, row = address_of(address)
            columns[sheet][col].append((row, label))
    # The trial identity checks in AL4 are a second way out of Trial_Inputs,
    # through the market validation chain. Follow both market roots to their leaves.
    unresolved: dict[str, str] = {}
    for root in ('AL3', 'BB3'):
        if 'Market_Paths' not in view.parts or not view.cell('Market_Paths', root).formula:
            continue
        for key in market_helpers(view, root, unresolved):
            sheet, ref = key.split('!')
            formula = view.cell(sheet, ref).formula
            if key not in jobs and formula:
                jobs[key] = (sheet, formula)
                col, row = address_of(ref)
                columns[sheet][col].append((row, key))
    if unresolved:
        raise ValueError(f'Unresolved control references: {unresolved}')
    for by_col in columns.values():
        for rows in by_col.values():
            rows.sort()
    for key, formula in view.names.items():
        jobs[f'*!#{key.upper()}'] = ('', formula)
    for (sheet, key), formula in view.local_names.items():
        if sheet not in BOUNDARY:
            jobs[f'{sheet}!#{key.upper()}'] = (sheet, formula)

    direct = {target: set() for target in BOUNDARY}
    readers = defaultdict(set)
    internal = {target: set() for target in BOUNDARY}
    auxiliary = [(label, (sheet, formula)) for sheet in sorted(REPORTS.intersection(view.parts))
                 for label, formula in report_formulas(view, sheet)]
    for label, (owner, formula) in [*jobs.items(), *auxiliary]:
        try:
            areas = references(formula, owner, view)
        except ValueError as error:
            raise ValueError(f'{label}: {error}') from error
        for area in areas:
            if area.sheet not in view.parts:
                raise ValueError(f'{label}: unknown sheet {area.sheet}')
            if area.sheet in direct:
                bucket = internal if owner in BOUNDARY else direct
                bucket[area.sheet].add(label)
            by_col = columns[area.sheet]
            axis = range(area.min_col, area.max_col + 1)
            for col in axis if len(axis) < len(by_col) else (c for c in by_col if c in axis):
                rows = by_col.get(col, ())
                start = bisect_left(rows, (area.min_row, ''))
                end = bisect_right(rows, (area.max_row + 1, ''))
                for i in range(start, end):
                    readers[rows[i][1]].add(label)

    affected = set.union(*direct.values())
    named = {target: sorted(refs) for target, refs in direct.items()}
    return dict(direct=named, distinct=len(affected), examined=len(jobs),
                auxiliary_expressions=len(auxiliary),
                report_direct=sorted(ref for ref in affected if ref.partition('!')[0] in REPORTS),
                reports={key: _paths(sorted(direct[key] | internal[key]), readers) for key in named})


def require_boundary(result: dict) -> None:
    """Refuse a changed coordinate even when a replacement keeps the historical count."""
    if result['report_direct']:
        raise ValueError(f"Report reads a retired sheet: {result['report_direct'][:5]}")
    for sheet, (count, expected) in BOUNDARY.items():
        locations = result['direct'][sheet]
        actual = sha256('\n'.join(sorted(locations)).encode()).hexdigest() if locations else ''
        if len(locations) != count or actual != expected:
            raise ValueError(f'{sheet}: changed C0 readers ({len(locations)} locations).')

    expected_reports = 'ea0f1335397308ca17c7017aa8111ffda5153d350ea2612a1a93a01b38ef9229'
    for sheet in BOUNDARY:
        locations = result['reports'][sheet]
        if sheet in ('Market_Paths', 'Trial_Inputs'):
            if sha256('\n'.join(sorted(locations)).encode()).hexdigest() != expected_reports:
                raise ValueError(f'{sheet}: changed indirect report population ({len(locations)}).')
        elif locations:
            raise ValueError(f'{sheet}: unexpected indirect report dependency.')
