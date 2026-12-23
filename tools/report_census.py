"""The report census of the engine candidate: every shown figure that depends on a result sheet.

Design K-6, section 2.6 and B14. On the candidate the base ledgers are values the engine
writes, so a report cell that reads them shows a stale figure whenever the plan changed
since the last Calculate. The census lists each such cell, defined name and chart source so
the build can withhold it (``engine_candidate.py``), and counts what still reads a retired
calculation sheet.

- **Result sheets** (``RESULT_SHEETS``): the base ledgers and the two engine sheets. The conversion
  comparison's output shares its sheet with a report, so it is a result by its rows (``RESULT_AREAS``).
- **Calculation sheets** (``CALCULATION_SHEETS``): the saved market results and the draft's
  staging sheet for the market identity block. They are
  not shown, so they are followed by sheet (a calculation sheet that reads a result sheet, or
  a calculation sheet that does, taints every reader of it), never gated.
- **Census cells**: every formula cell on any other sheet that reads a result sheet, a
  tainted calculation sheet, a census cell or a census name, directly or through other
  formulas (followed to a fixed point). A census cell that a chart reads is a *chart source*.
- **Shape cells**: census cells, and report cells that census cells read, whose formulas
  size or place ledger rows from the live plan (``SHAPE``: the plan's row count and its first
  and last ages on ``Inputs``). The candidate re-points them to the stored copies on
  ``Engine_State``. A report cell the census does not reach keeps its live reads.
- **Retired readers**: formulas that read a retired family, counted by family with the unit
  that removes the family (``RETIRED``).

Nothing is typed by hand: the lists come from the built workbook each time.
"""

from __future__ import annotations

from collections import Counter, defaultdict
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from pathlib import Path, PurePosixPath
import ast
import re

from lxml import etree

import candidate_layout
from workbook_formulas import Area, FormulaView, references, split_reference

ROOT = Path(__file__).resolve().parents[1]
LEDGERS = candidate_layout.RELEASE_SHEETS
ENGINE_SHEETS = candidate_layout.ENGINE_SHEETS
RESULT_SHEETS = (*LEDGERS, *ENGINE_SHEETS)
STATE_SHEET = 'Engine_State'
REPORT_SHEETS = ('Start Here', 'Summary', 'Planning Metrics', 'Income_Targeting', 'Appendix', 'Annual Detail',
                 'Risk Results', 'Conversion Detail', 'Report_Data')
INPUT_SHEETS = ('Plan Inputs', 'Inputs', 'Asset_Allocation', 'Risk_Settings', 'Tax_Tables')
# The last is the draft's staging sheet for the market identity block, which the build drops (K9-4).
CALCULATION_SHEETS = ('Risk_Data', 'Funding_Paths', 'Funding_Path_Data', 'Risk_Trials', 'Market_Paths')
# Engine output on a sheet that also shows a report, by its first and last row: the comparison grid and the
# rows the build adds below it. A formula that reads it is withheld like one that reads a ledger.
RESULT_AREAS: dict[str, tuple[int, int]] = {'Conversion Detail': (5, 59)}
# Each retired family, the sheets in it and the unit that removes it. The funding search, the conversion
# search and the trial model's two families left with their sheets in cutover units K9-4 and K9-5: no
# workbook holds them, so nothing is left to count. Risk_Trials stays as the store of the saved trials; its
# count is of the formulas that read those stored rows.
RETIRED: dict[str, tuple[tuple[str, ...], str]] = {
    'Risk_Trials': (('Risk_Trials',), 'K-7'),
}
# The live plan shape a report reads, and the stored copy the candidate reads instead.
SHAPE: dict[str, str] = {'Inputs!$B$70': 'Engine_YearCount', 'Inputs!$B$8': 'Engine_FirstAge',
                         'Inputs!$B$53': 'Engine_LastAge'}
_FORMULA_TEXT = re.compile(rb'<f(?:\s[^>]*)?>([^<]*)</f>')
_SHEET_TOKEN = re.compile(r"'((?:[^']|'')+)'!|([A-Za-z_][A-Za-z0-9_.]*)!")
C = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True)


@dataclass(frozen=True)
class Census:
    """The generated census of one workbook.

    ``cells`` maps a sheet to its census cells; ``names`` the defined names that read a
    result; ``chart_sources`` the census cells a chart reads (withheld as ``NA()``);
    ``tainted`` the calculation sheets that read a result; ``shape`` each formula cell that
    reads the live plan shape, with the shape cells it reads; ``retired`` the count of
    formula cells reading each retired family; ``unresolved`` each reference to a sheet the
    workbook does not hold.
    """

    cells: Mapping[str, tuple[str, ...]]
    names: tuple[str, ...]
    chart_sources: Mapping[str, tuple[str, ...]]
    tainted: tuple[str, ...]
    shape: Mapping[str, tuple[str, ...]]
    retired: Mapping[str, int]
    unresolved: tuple[str, ...]

    @property
    def size(self) -> int:
        """The number of census cells."""
        return sum(len(cells) for cells in self.cells.values())


def sheets_in(formula: str) -> set[str]:
    """The sheet names a formula text names, read by pattern (fast, for whole calculation sheets)."""
    found = set()
    for quoted_name, plain in _SHEET_TOKEN.findall(formula):
        found.add(quoted_name.replace("''", "'") if quoted_name else plain)
    return found


def formula_sheets(view: FormulaView, sheet: str) -> set[str]:
    """Every sheet named by any formula of a sheet (shared formulas read through their masters)."""
    data = view.archive.read(view.parts[sheet])
    found: set[str] = set()
    for text in set(_FORMULA_TEXT.findall(data)):
        formula = text.decode('utf-8').replace('&amp;', '&').replace('&lt;', '<').replace('&gt;', '>').replace('&quot;', '"')
        found |= sheets_in(formula)
        for name in re.findall(r'\b([A-Za-z_][A-Za-z0-9_]*)\b', formula):
            text_of = view.name_text(name, sheet)
            if text_of is not None:
                found |= sheets_in(text_of)
    return found


def tainted_calculations(view: FormulaView) -> tuple[str, ...]:
    """The calculation sheets that read a result sheet, directly or through another calculation sheet."""
    calculation = [sheet for sheet in view.sheetnames if sheet in CALCULATION_SHEETS]
    reads = {sheet: formula_sheets(view, sheet) for sheet in calculation}
    tainted = {sheet for sheet in RESULT_SHEETS if sheet in view.sheetnames}
    changed = True
    while changed:
        changed = False
        for sheet in calculation:
            if sheet not in tainted and reads[sheet] & tainted:
                tainted.add(sheet)
                changed = True
    return tuple(sheet for sheet in calculation if sheet in tainted)


def chart_references(view: FormulaView) -> dict[str, list[str]]:
    """Each chart part's series references, as written."""
    found: dict[str, list[str]] = {}
    for part in sorted(view.archive.namelist()):
        if part.startswith('xl/charts/chart') and part.endswith('.xml'):
            root = etree.fromstring(view.archive.read(part), _PARSER)
            found[part] = [node.text or '' for node in root.iter(C + 'f')]
    return found


def census(view: FormulaView) -> Census:
    """Build the census of a workbook's formula view."""
    tainted = tainted_calculations(view)
    stop = set(RESULT_SHEETS) | set(tainted)
    shown = [sheet for sheet in view.sheetnames if sheet not in CALCULATION_SHEETS and sheet not in RESULT_SHEETS
             and sheet != STATE_SHEET]
    formulas = {(sheet, address): cell.formula for sheet in shown for address, cell in view.sheet(sheet).items()
                if cell.formula is not None}
    reads: dict[tuple[str, str], list[Area]] = {}
    names_read: dict[tuple[str, str], set[str]] = {}
    unresolved: set[str] = set()
    for key, formula in formulas.items():
        sheet = key[0]
        reads[key] = references(formula, sheet, view)
        names_read[key] = {name for name in re.findall(r'\b([A-Za-z_][A-Za-z0-9_]*)\b', _strip_text(formula))
                           if view.name_text(name, sheet) is not None}
        for item in reads[key]:
            if item.sheet not in view.sheetnames:
                unresolved.add(f'{sheet}!{key[1]} reads {item.sheet}')
    name_areas = {}
    for name, text in [*view.names.items(), *((n, t) for (_, n), t in view.local_names.items())]:
        owner = next((s for (s, n) in view.local_names if n == name), view.sheetnames[0])
        try:
            name_areas[name] = references(text, owner, view)
        except ValueError:
            name_areas[name] = []
    marked: set[tuple[str, str]] = set()
    marked_names: set[str] = set()
    by_area: dict[str, list[tuple[tuple[str, str], Area]]] = defaultdict(list)
    for key, items in reads.items():
        for item in items:
            by_area[item.sheet].append((key, item))
    for key, items in reads.items():
        if any(item.sheet in stop or _result_area(item) for item in items):
            marked.add(key)
    changed = True
    while changed:
        changed = False
        for name, items in name_areas.items():
            if name not in marked_names and any(item.sheet in stop or _result_area(item) or _hits(item, marked)
                                                for item in items):
                marked_names.add(name)
                changed = True
        for key, items in reads.items():
            if key in marked:
                continue
            if names_read[key] & marked_names or any(_hits(item, marked) for item in items):
                marked.add(key)
                changed = True
    cells: dict[str, list[str]] = defaultdict(list)
    for sheet, address in marked:
        cells[sheet].append(address)
    chart_cells: dict[str, set[str]] = defaultdict(set)
    for refs in chart_references(view).values():
        for text in refs:
            owner, address = split_reference(text, view.sheetnames[0])
            for item in references(text, owner, view) if not re.fullmatch(r'[$A-Z0-9:]+', address) else [
                    _area(owner, address)]:
                for cell in item.cells():
                    if (item.sheet, cell) in marked:
                        chart_cells[item.sheet].add(cell)
    feeders: set[tuple[str, str]] = set()
    for key in marked:
        for item in reads[key]:
            if item.sheet in REPORT_SHEETS and item.size <= 5000:
                feeders.update((item.sheet, cell) for cell in item.cells())
    for name in marked_names:
        for item in name_areas.get(name, ()):
            if item.sheet in REPORT_SHEETS and item.size <= 5000:
                feeders.update((item.sheet, cell) for cell in item.cells())
    shape: dict[str, list[str]] = defaultdict(list)
    for (sheet, address), formula in formulas.items():
        if (sheet, address) not in marked and (sheet not in REPORT_SHEETS or (sheet, address) not in feeders):
            continue
        hit = sorted(target for target in SHAPE if _reads_cell(reads[(sheet, address)], target))
        if hit:
            shape[f'{sheet}!{address}'] = hit
    retired = Counter[str]()
    for family, (sheets, _) in RETIRED.items():
        retired[family] = 0
    for sheet in view.sheetnames:
        data = view.archive.read(view.parts[sheet])
        for text in _FORMULA_TEXT.findall(data):
            named = sheets_in(text.decode('utf-8'))
            for family, (sheets, _) in RETIRED.items():
                if named & set(sheets) and sheet not in sheets:
                    retired[family] += 1
    return Census({sheet: tuple(sorted(found, key=_order)) for sheet, found in sorted(cells.items())},
                  tuple(sorted(marked_names)),
                  {sheet: tuple(sorted(found, key=_order)) for sheet, found in sorted(chart_cells.items())},
                  tainted, {key: tuple(value) for key, value in sorted(shape.items())}, dict(retired),
                  tuple(sorted(unresolved)))


def _strip_text(formula: str) -> str:
    """A formula without its quoted texts, so a word inside a text is not read as a name."""
    return re.sub(r'"(?:[^"]|"")*"', '""', formula)


def _area(sheet: str, address: str) -> Area:
    """An area from an address on a sheet."""
    from workbook_formulas import area

    return area(f"'{sheet}'!{address}", sheet)


def _result_area(item: Area) -> bool:
    """Whether a referenced area reaches engine output on a report sheet."""
    first, last = RESULT_AREAS.get(item.sheet, (0, 0))
    return item.min_row <= last and item.max_row >= first


def _hits(item: Area, marked: set[tuple[str, str]]) -> bool:
    """Whether a referenced area holds a census cell."""
    if item.size > 5000:
        return any(sheet == item.sheet and _inside(item, address) for sheet, address in marked)
    return any((item.sheet, address) in marked for address in item.cells())


def _inside(item: Area, address: str) -> bool:
    """Whether an address lies in an area."""
    from workbook_formulas import address_of

    column, row = address_of(address)
    return item.min_col <= column <= item.max_col and item.min_row <= row <= item.max_row


def _reads_cell(items: Iterable[Area], target: str) -> bool:
    """Whether a list of areas includes the one cell ``Sheet!$C$r``."""
    sheet, address = target.split('!')
    from workbook_formulas import address_of

    column, row = address_of(address)
    return any(item.sheet == sheet and item.min_col <= column <= item.max_col and item.min_row <= row <= item.max_row
               for item in items)


def _order(address: str) -> tuple[int, int]:
    """Sort addresses by row, then column."""
    from workbook_formulas import address_of

    column, row = address_of(address)
    return row, column


def python_sheet_literals(sheets: Iterable[str], root: Path = ROOT / 'tools') -> dict[str, dict[str, int]]:
    """Count, by sheet name, each Python string literal under ``tools`` that is exactly a sheet name.

    Every file is parsed; a literal counts once for each place it appears.
    """
    names = set(sheets)
    found: dict[str, Counter[str]] = defaultdict(Counter)
    for path in sorted(root.rglob('*.py')):
        if '__pycache__' in path.parts:
            continue
        tree = ast.parse(path.read_text(encoding='utf-8'))
        for node in ast.walk(tree):
            if isinstance(node, ast.Constant) and isinstance(node.value, str) and node.value in names:
                found[node.value][str(PurePosixPath(path.relative_to(root.parent)))] += 1
    return {name: dict(sorted(files.items())) for name, files in sorted(found.items())}


def text_mentions(view: FormulaView, sheets: Iterable[str]) -> list[str]:
    """Each place the workbook names one of ``sheets``: a hyperlink, a formula's sheet reference or a whole cell text."""
    wanted = set(sheets)
    found: list[str] = []
    for sheet in view.sheetnames:
        root = etree.fromstring(view.archive.read(view.parts[sheet]), _PARSER)
        for link in root.iter('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}hyperlink'):
            location = link.get('location') or ''
            if sheets_in(location) & wanted:
                found.append(f'{sheet}!{link.get("ref")} links to {location}')
        for address, cell in view.sheet(sheet).items():
            if cell.formula is not None and sheets_in(cell.formula) & wanted:
                found.append(f'{sheet}!{address} reads it in a formula')
            elif cell.formula is None and isinstance(cell.value, str) and cell.value.strip() in wanted:
                found.append(f'{sheet}!{address} names it as text')
    return found
