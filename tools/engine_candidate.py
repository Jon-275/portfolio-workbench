"""Turn a release draft into the engine candidate: value ledgers, the base context, the banner and withheld reports.

Design K-6, scope item 4 and sections 2.3 to 2.6. The input is the release draft: the workbook
``model_plan.py`` and ``package_model.py`` author, with its base ledgers as headers over blank
rows and the market identity block on a staging sheet. The candidate differs from it only here:

- the five base ledgers keep their headers (rows 1 to 4) and every registered field of rows 5
  to 130 is a blank value cell, which the engine's Writer fills. The draft already authors
  them blank, so the count of cleared cells is 0 and is reported;
- ``Engine_State`` is added (``engine_context.state_layout``): the version, the live context in
  chunks, the stored context, the status, the banner, the stored shape cells, the cap check and
  the ``Mix`` and ``Rules`` blocks; with the names ``Engine_*``, ``Engine_In_*`` and
  ``Engine_Out_*``;
- every cell of the report census (``report_census``) is withheld unless the base status is
  ``current``: it shows nothing, or ``NA()`` when a chart reads it, is greyed by one
  conditional format per sheet, and reads the stored plan shape in place of the live one;
- the conversion comparison has its own status, banner, protected output rows and chart
  ranges. Its summary reads engine values. Its charts use empty ranges until it is current;
- the other report sheets carry the base banner and the Summary chart starts without cached prices;
- two divided report fields guard their denominators in the inputs, readiness and report;
- market reports require current inputs and use the recorded trial IDs for their three selectors;
- the market identity block (the assumption record, the readiness checks and what they read) moves from
  the draft's staging sheet ``Market_Paths`` to ``Engine_State`` at the same addresses, the staging sheet is
  dropped, and every reader reads the block on ``Engine_State`` (``engine_market_layout``);
- the market input message on ``Risk_Settings`` is always shown; only its run status is withheld;
- the four product actions sit beside Summary navigation, outside its print area;
- last, every formula over ``engine_context.MAX_FORMULA`` characters gives up whole arguments to helper cells
  in a hidden column of its own sheet (``formula_split``, ``HELPER_CELLS``). Putting the helpers back gives
  the text of before, so no generator changes and ``whole_formula`` reads a cell as its generator wrote it.

Under ``current`` every gate is the identity, so each report cell computes what the release
computes from the same ledger values. ``CandidateReport`` lists every change by kind, so the
structure test (B15) can hold the candidate to the release except where listed.
"""

from __future__ import annotations

import argparse
from collections import defaultdict
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, field, replace
from pathlib import Path
import re
import sys
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.utils.cell import range_boundaries

import engine_chart_cache
import engine_context
import engine_denominators
import engine_market_ranks
import engine_market_status
import engine_market_layout
import engine_view_layout
import candidate_layout
import formula_split
import input_order
import input_record
import conversion_context
import conversion_layout
import native_package
import report_census
from risk_engine.market_layout import funding_paths, trial
import workbook_budget
from workbook_formulas import FormulaView, address_of, column_letter, quoted, references, split_reference
import workbook_protection

X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
P = 'http://schemas.openxmlformats.org/package/2006/relationships'
T = 'http://schemas.openxmlformats.org/package/2006/content-types'
V = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes'
WORKSHEET_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
# The draft sheet the build drops: the staging sheet of the market identity block.
DROPPED = (engine_market_layout.DRAFT,)
STATE = engine_context.STATE_SHEET
SHOWN_BANNERS = ('Summary', 'Annual Detail', 'Planning Metrics', 'Plan Inputs', *candidate_layout.SHEETS)
# Row 3 above a ledger column whose field no rule writes yet, and the width of the columns the build adds.
NOT_USED, ADDED_WIDTH = 'Not used yet', '19'
GATE = 'Engine_BaseStatus="current"'
# Where page 1 of Summary says what state the result is in. The draft holds the empty cell and its format.
RESULT_LINE = 'B4'
# A census cell withheld in part: its market input message is an input check and is always shown, as
# v1.7.0 showed it. Only the message of the last run is withheld with the reports.
MESSAGE = ('Risk_Settings', 'A44')
RUN_MESSAGE = 'IF(Risk_Data!Z9="","",Risk_Data!Z9)'
# The status of the last market run, and what it says of a batch that can no longer be used. The state is read from
# Risk_Data!Z1 alone, and the message of the run is shown for a current batch only.
RUN_STATUS = ('Risk_Settings', 'A43')
BATCH = 'Risk_Data!Z1'
UNUSABLE = {
    'stale': 'Out of date. Choose Run market risk.',
    'incomplete': 'The risk run is incomplete. Run it again.',
    'invalid': 'Risk results are unavailable. Review the plan and risk assumptions.',
}
# The market texts that show the banner, and not a blank, while the base result is not current. Their sheets have no banner.
# They are never grey.
BANNER_TEXTS = (('Risk Results', 'B3'), RUN_STATUS)
# The stored rows of a batch stay on two sheets. They are grey while the batch is not current.
STORED_ROWS = {trial.SHEET: f'A{trial.FIRST}:{trial.SIGNATURE}{trial.LAST}',
               funding_paths.DATA_SHEET: f'A{funding_paths.FIRST_ROW}:{funding_paths.SIGNATURE}{funding_paths.LAST_ROW}'}
OLD_ROW = 'AND($A8<>"",Engine_MarketStatus<>"current")'
GREY_DXF = (f'<dxf xmlns="{X}"><font><color rgb="FF7F7F7F"/></font>'
            '<fill><patternFill patternType="solid"><bgColor rgb="FFEDEDED"/></patternFill></fill></dxf>')
# Child order of a worksheet (ECMA-376 CT_Worksheet), to place a new element where Excel expects it.
WORKSHEET_ORDER = ('sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr',
                   'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate',
                   'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations',
                   'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks',
                   'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing',
                   'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst')
# Each row is the upper-left corner of a button in the dedicated Summary action column.
ACTIONS = (
    (5, 'Calculate plan', 'CalculatePlan', 'Update the plan and Roth conversion comparison.'),
    (8, 'Run market risk', 'CalculateMarket', 'Run the market paths and stress tests for a current plan.'),
    (10, 'Cancel', 'CancelCalculate', 'Request a stop between market paths or conversion prices.'),
    (19, 'View path', 'ViewPath', 'Show the selected path from the current market run.'),
)
ACTION_NOTES = {
    'K4': 'Calculations and paths',
    'M3': 'Plan calculations',
    'M4': 'These buttons require macros.',
    'M7': 'Update the plan and comparison.',
    'M9': 'Requires a current plan.',
    'M12': 'Stop between paths or prices.',
    'M13': 'Inspect one path',
    'M14': 'Use a current market run.',
    'M15': 'Code 1 is the first fixed path.',
    'M17': 'Enter a path code in B3',
    'M18': 'Then return to Summary.',
    'M21': 'Open path results',
    'M22': 'Check the code and status.',
}
ACTION_LINKS = {'K4': 'Summary!M3', 'M17': 'Path_Ledger!B3', 'M21': 'Path_Ledger!A1'}
# The drawing of the Summary sheet, which holds its chart and takes the four actions.
SUMMARY_DRAWING = 'xl/drawings/drawing1.xml'
D = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True)


def x(tag: str) -> str:
    """A tag in the main spreadsheet namespace."""
    return f'{{{X}}}{tag}'


@dataclass
class CandidateReport:
    """What the build changed, by kind, for the structure test and the receipt."""

    cleared: dict[str, int] = field(default_factory=dict)
    dropped: tuple[str, ...] = DROPPED
    added: tuple[str, ...] = (*candidate_layout.ENGINE_SHEETS, STATE, engine_view_layout.SHEET)
    gated: dict[str, list[str]] = field(default_factory=dict)
    in_part: list[str] = field(default_factory=list)
    market_block: int = 0
    market_readers: list[str] = field(default_factory=list)
    chart_sources: dict[str, list[str]] = field(default_factory=dict)
    repointed: dict[str, list[str]] = field(default_factory=dict)
    banners: dict[str, str] = field(default_factory=dict)
    removed_links: list[str] = field(default_factory=list)
    removed_cells: list[str] = field(default_factory=list)
    names_added: tuple[str, ...] = ()
    names_removed: list[str] = field(default_factory=list)
    buttons_added: list[str] = field(default_factory=list)
    segments: int = 0
    chunks: int = 0
    entries: int = 0
    locked: tuple[tuple[str, str, str], ...] = ()
    parts: dict[str, list[str]] = field(default_factory=dict)

    def lines(self) -> list[str]:
        """A short account of every kind of change, each with its count."""
        return [
            f'cleared ledger cells: {sum(self.cleared.values())} ({", ".join(f"{k} {v}" for k, v in self.cleared.items())})',
            f'dropped sheets: {", ".join(self.dropped)}; added sheets: {", ".join(self.added)}',
            f'withheld report cells: {sum(map(len, self.gated.values()))} on {len(self.gated)} sheets, '
            f'of which chart sources {sum(map(len, self.chart_sources.values()))}; '
            f'withheld in part: {len(self.in_part)} ({", ".join(self.in_part) or "none"})',
            f'market identity: {self.market_block} formulas moved to {STATE}; inherited readers re-pointed: '
            f'{len(self.market_readers)} ({", ".join(self.market_readers) or "none"})',
            f're-pointed to the stored plan shape: {sum(map(len, self.repointed.values()))}',
            f'banner cells: {len(self.banners)}; links removed: {len(self.removed_links)}; '
            f'cells removed: {len(self.removed_cells)}',
            f'names added: {len(self.names_added)}; names removed: {len(self.names_removed)}',
            f'buttons added: {", ".join(self.buttons_added)}',
            f'context: {self.entries} entry cells, {self.segments} segments, {self.chunks} chunks; '
            f'locked literals {len(self.locked)}: {", ".join(f"{s}!{a}" for s, a, _ in self.locked)}',
            f'long formulas split: {len(self.parts)} into {sum(map(len, self.parts.values()))} helper cells '
            f'({", ".join(f"{cell} {len(found)}" for cell, found in self.parts.items()) or "none"})',
        ]


def repoint(formula: str, sheet: str) -> tuple[str, list[str]]:
    """Read the stored plan shape in place of the live one; return the new text and what was replaced."""
    items = Tokenizer('=' + formula).items
    replaced: list[str] = []
    for token in items:
        if token.type == Token.OPERAND and token.subtype == Token.RANGE:
            owner, address = split_reference(token.value, sheet)
            key = f'{owner}!${address.replace("$", "")[0]}${address.replace("$", "")[1:]}'
            plain = address.replace('$', '')
            match = re.fullmatch(r'([A-Z]+)([0-9]+)', plain)
            if match:
                key = f'{owner}!${match[1]}${match[2]}'
            if key in report_census.SHAPE:
                token.value = report_census.SHAPE[key]
                replaced.append(key)
    return ''.join(token.value for token in items), replaced


def short_reader(sheet: str, address: str, formula: str) -> str:
    """Use the posted Short flag for the verdict and failure year. Preserve dollar readers."""
    amounts = candidate_layout.column_range('projection.shortfall_in_horizon')
    flags = candidate_layout.column_range('funding_detail.short')
    calendar = candidate_layout.column_range('projection.calendar_year')
    years = candidate_layout.column_range('funding_detail.year')
    replacements = {
        ('Planning Metrics', 'B25'): (f'MAX({amounts})<0.01', f'MAX({flags})=0'),
        ('Planning Metrics', 'B26'): (
            f'INDEX({calendar},MATCH(1,INDEX(ISNUMBER({amounts})*({amounts}>=0.01),0),0))',
            f'INDEX({years},MATCH(1,{flags},0))'),
    }
    key = sheet, address
    if key in replacements:
        original, replacement = replacements[key]
        if formula.count(original) != 1:
            raise ValueError(f'Unexpected shortfall test in {sheet}!{address}.')
        formula = formula.replace(original, replacement)
    if amounts in formula and key != ('Planning Metrics', 'B27'):
        raise ValueError(f'Unclassified shortfall reader in {sheet}!{address}.')
    return formula


def gate(formula: str, *, chart: bool = False, zero: bool = False, banner: bool = False) -> str:
    """Show a census formula only when the base result is current.

    Otherwise it shows nothing; ``NA()`` for a chart source, so the chart draws nothing; 0 for a
    cell a print area reads, so the print area stays a valid range (it then covers the headers
    only); and the banner for a text that says what state the results are in.
    """
    other = '0' if zero else 'NA()' if chart else 'Engine_Banner' if banner else '""'
    return f'IF({GATE},{formula},{other})'


def market_message(formula: str) -> str:
    """Show the market input message whatever the base status, and the message of the last run only while its batch is current."""
    ready = engine_market_layout.READY
    if engine_market_layout.repoint(formula) != f'IF({ready}<>"OK",{ready},{RUN_MESSAGE})':
        raise ValueError(f'Unexpected market message at {"!".join(MESSAGE)}.')
    return f'IF({ready}<>"OK",{ready},IF({BATCH}="current",Risk_Data!Z9&"",""))'


def run_status(formula: str) -> str:
    """Say that the batch can no longer be used, and what to do; otherwise show how the last run ended."""
    return ''.join(f'IF({BATCH}="{state}","{text}",' for state, text in UNUSABLE.items()) + formula + ')' * len(UNUSABLE)


def _rehome_market(view: FormulaView, layout: engine_context.StateLayout,
                   report: CandidateReport) -> engine_context.StateLayout:
    """Lay the market identity block out on ``Engine_State`` at the draft's own addresses.

    Each reader the draft has outside the staging sheet must be one the build re-points or
    rewrites; any other is refused, so no reader is left on the old home unnoticed.
    """
    cells = engine_market_layout.home_cells(view)
    if taken := sorted(cells.keys() & layout.cells.keys()):
        raise ValueError(f'{STATE}!{taken[0]} is laid out twice.')
    handled = {f'{sheet}!{address}' for sheet, addresses in engine_market_layout.INHERITED.items() for address in addresses}
    handled |= {f'{engine_market_layout.results.SHEET}!Z1', '!'.join(MESSAGE)}
    readers = set(engine_market_layout.old_readers(view, skip=DROPPED))
    if readers != handled:
        raise ValueError(f'Unexpected readers of the market identity: {sorted(readers ^ handled)}.')
    report.market_block = sum(isinstance(value, str) and value.startswith('=') for value in cells.values())
    return replace(layout, cells={**layout.cells, **cells})


def _repoint_market(root: etree._Element, sheet: str, report: CandidateReport) -> None:
    """Re-point a sheet's inherited readers of the market identity to its new home."""
    wanted = set(engine_market_layout.INHERITED[sheet])
    rows = {address_of(address)[1] for address in wanted}
    cells = {node.get('r'): node for row in root.find(x('sheetData')) if int(row.get('r')) in rows
             for node in row if node.get('r') in wanted}
    for address in engine_market_layout.INHERITED[sheet]:
        formula = cells[address].find(x('f')) if address in cells else None
        if formula is None or formula.get('t') is not None or not formula.text:
            raise ValueError(f'Expected a plain formula at {sheet}!{address}.')
        moved = engine_market_layout.repoint(formula.text)
        if moved == formula.text:
            raise ValueError(f'{sheet}!{address} does not read the market identity.')
        _set_formula(root, cells, address, moved)
        report.market_readers.append(f'{sheet}!{address}')


def runs(addresses: Sequence[str]) -> str:
    """A space-separated list of ranges covering the addresses, one run of rows per column."""
    by_column: dict[int, list[int]] = defaultdict(list)
    for address in addresses:
        column, row = address_of(address)
        by_column[column].append(row)
    parts: list[str] = []
    for column, rows in sorted(by_column.items()):
        rows.sort()
        start = previous = rows[0]
        for row in [*rows[1:], None]:
            if row is not None and row == previous + 1:
                previous = row
                continue
            letter = column_letter(column)
            parts.append(f'{letter}{start}' if start == previous else f'{letter}{start}:{letter}{previous}')
            if row is not None:
                start = previous = row
    return ' '.join(parts)


def _insert(root: etree._Element, element: etree._Element) -> None:
    """Insert a worksheet child at its schema position."""
    rank = WORKSHEET_ORDER.index(etree.QName(element).localname)
    for index, child in enumerate(root):
        name = etree.QName(child).localname
        if name in WORKSHEET_ORDER and WORKSHEET_ORDER.index(name) > rank:
            root.insert(index, element)
            return
    root.append(element)


def _cell_sort(address: str) -> int:
    """Sort cells of one row by column."""
    return address_of(address)[0]


def limit_formulas() -> dict[str, str]:
    """Return what Plan Inputs says beside the two savings that have a legal limit, by cell.

    The limits and their year come from the first plan year of ``Year_Policy``, which the engine writes, so they show only while
    the base result is current. A catch-up that must be Roth is not made, so the text names the wages that rule it out.
    """
    def cell(name: str) -> str:
        """Return the cell of the first plan year that holds a field."""
        return candidate_layout.column_range(f'year_policy.{name}').partition(':')[0]

    def dollars(name: str) -> str:
        """Return the expression of an amount as text."""
        return f'"&TEXT({cell(name)},"$#,##0")&"'

    year = cell('year')
    texts = (
        (('deferral_limit', 'catch_up_limit', 'catch_up_60_63_limit', 'roth_catch_up_wage_threshold'),
         f'" limit for each person: {dollars("deferral_limit")}, plus {dollars("catch_up_limit")} from age 50 or '
         f'{dollars("catch_up_60_63_limit")} at ages 60 to 63. This plan makes no catch-up for a person whose "&({year}-1)&" wages '
         f'from this employer were above {dollars("roth_catch_up_wage_threshold")}."'),
        (('hsa_self_only_limit', 'hsa_family_limit', 'hsa_catch_up_limit'),
         f'" limit: {dollars("hsa_self_only_limit")} for self-only coverage or {dollars("hsa_family_limit")} for family, plus '
         f'{dollars("hsa_catch_up_limit")} from age 55. None from the year Medicare starts."'))
    return {f'H{input_order.ROWS[source]}':
            f'IF({GATE},IF(COUNT({",".join((year, *map(cell, names)))})={len(names) + 1},{year}&{text},""),"")'
            for source, (names, text) in zip(input_order.SAVING_LIMITS, texts, strict=True)}


def _set_formula(root: etree._Element, cells: Mapping[str, etree._Element], address: str, formula: str) -> None:
    """Write a plain formula with no saved result into a cell, creating the cell and its row if needed."""
    node = cells.get(address)
    if node is None:
        node = _new_cell(root, address)
    for child in list(node):
        node.remove(child)
    node.attrib.pop('t', None)
    etree.SubElement(node, x('f')).text = formula


def _set_text(root: etree._Element, cells: Mapping[str, etree._Element], address: str, text: str) -> etree._Element:
    """Write a fixed text into an empty cell; refuse a cell that already holds something."""
    node = cells.get(address)
    if node is None:
        node = _new_cell(root, address)
    if len(node):
        raise ValueError(f'The note cell {address} is not empty in the release.')
    node.set('t', 'inlineStr')
    etree.SubElement(etree.SubElement(node, x('is')), x('t')).text = text
    return node


def _new_cell(root: etree._Element, address: str) -> etree._Element:
    """Add an empty cell at its place in the sheet data."""
    data = root.find(x('sheetData'))
    column, row = address_of(address)
    target = None
    for item in data:
        number = int(item.get('r'))
        if number == row:
            target = item
            break
        if number > row:
            target = etree.Element(x('row'), r=str(row))
            item.addprevious(target)
            break
    if target is None:
        target = etree.SubElement(data, x('row'), r=str(row))
    node = etree.Element(x('c'), r=address)
    for index, child in enumerate(target):
        if address_of(child.get('r'))[0] > column:
            target.insert(index, node)
            return node
    target.append(node)
    return node


def _expand_shared(root: etree._Element, view: FormulaView, sheet: str) -> None:
    """Write every shared formula of a sheet out in full, so one cell can change without moving its group."""
    for node in root.iter(x('c')):
        formula = node.find(x('f'))
        if formula is not None and formula.get('t') == 'shared':
            text = view.cell(sheet, node.get('r')).formula
            for attribute in ('t', 'si', 'ref'):
                formula.attrib.pop(attribute, None)
            formula.text = text


def ledger_columns() -> dict[str, list[str]]:
    """The registered columns of each base ledger, from the registry."""
    return {sheet: [column for column, _ in captions] for sheet, captions in candidate_layout.headers().items()}


def check_draft(sheets: Sequence[str], names: Sequence[tuple[str | None, str]],
                relationships: Sequence[str] = ()) -> None:
    """Check the original sheet list before deduplication and reject existing candidate parts."""
    if any(scope is not None and (not scope.isdecimal() or int(scope) >= len(sheets)) for scope, _ in names):
        raise ValueError('A defined name has an invalid sheet scope.')
    scoped = {(int(scope) if scope is not None else None, name.casefold()) for scope, name in names}
    if len(scoped) != len(names) or len(set(relationships)) != len(relationships):
        raise ValueError('Duplicate defined name or relationship ID.')
    required = {*candidate_layout.RELEASE_SHEETS, *DROPPED, conversion_layout.DETAIL, conversion_layout.VIEW}
    reserved = {name.casefold() for name in conversion_layout.chart_names()}
    if any(name.casefold() in reserved for _, name in names):
        raise ValueError('A draft name conflicts with a conversion chart.')
    keys = {name.casefold() for name in sheets}
    forbidden = {name.casefold() for name in (*candidate_layout.ENGINE_SHEETS, STATE, engine_view_layout.SHEET)}
    if (not required.issubset(sheets) or keys & forbidden or len(keys) != len(sheets)
            or any(name.casefold().startswith('engine_') for _, name in names)):
        raise ValueError('Expected a release draft with five base ledgers and no engine sheets or names.')


def result_sheet(sheet: str) -> bytes:
    """Create a protected, empty result sheet with the reviewed row-four captions and stale banner."""
    root = etree.Element(x('worksheet'), nsmap={None: X, 'r': R})
    engine_view_layout.sheet_view(root, sheet)
    headers = candidate_layout.headers()[sheet]
    columns = etree.SubElement(root, x('cols'))
    for index, (_, caption) in enumerate(headers, 1):
        etree.SubElement(columns, x('col'), min=str(index), max=str(index),
                         width=str(min(48, max(16, len(caption) + 2))), customWidth='1')
    data = etree.SubElement(root, x('sheetData'))
    banner = etree.SubElement(etree.SubElement(data, x('row'), r='1'), x('c'), r='B1')
    etree.SubElement(banner, x('f')).text = 'Engine_Banner'
    if staged := candidate_layout.staged()[sheet]:
        row = etree.SubElement(data, x('row'), r='3')
        for column in staged:
            _write_text(etree.SubElement(row, x('c'), r=column + '3'), NOT_USED)
    row = etree.SubElement(data, x('row'), r='4')
    for column, caption in headers:
        _write_text(etree.SubElement(row, x('c'), r=column + '4'), caption)
    root.append(workbook_protection.sheet_protection())
    return etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def clear_ledger(root: etree._Element, columns: Sequence[str]) -> int:
    """Make every registered field of rows 5 to 130 a blank value cell; return how many cells held something."""
    wanted = set(columns)
    cleared = 0
    masters: set[str] = set()
    for node in root.iter(x('c')):
        column, row = address_of(node.get('r'))
        if candidate_layout.FIRST_ROW <= row <= candidate_layout.LAST_ROW and column_letter(column) in wanted:
            formula = node.find(x('f'))
            if formula is not None and formula.get('t') == 'shared' and formula.get('ref'):
                masters.add(formula.get('si'))
            if len(node):
                cleared += 1
            for child in list(node):
                node.remove(child)
            node.attrib.pop('t', None)
    for node in root.iter(x('f')):
        if node.get('t') == 'shared' and node.get('si') in masters:
            raise ValueError('A shared formula outside the cleared ledger cells depends on a cleared master.')
    return cleared


def _write_text(cell: etree._Element, text: str) -> None:
    """Give an empty cell a fixed text."""
    cell.set('t', 'inlineStr')
    etree.SubElement(etree.SubElement(cell, x('is')), x('t')).text = text


def add_columns(root: etree._Element, sheet: str) -> None:
    """Author the ledger columns the release draft does not have, after its last one.

    Each has the sheet's header format, blank cells in the format of a like column, and in row 3
    "Not used yet" while no rule writes its field.
    """
    added = candidate_layout.added()[sheet]
    if not added:
        return
    first, last = (address_of(f'{column}1')[0] for column in (added[0][0], added[-1][0]))
    cells = {node.get('r'): node for node in root.iter(x('c'))}
    columns = root.find(x('cols'))
    if (max(address_of(address)[0] for address in cells) >= first
            or max(int(node.get('max')) for node in columns) >= first):
        raise ValueError(f'{sheet} of the draft already holds something from column {added[0][0]} on.')
    etree.SubElement(columns, x('col'), min=str(first), max=str(last), width=ADDED_WIDTH, customWidth='1')
    note = cells.get('A3', cells['A2']).get('s')
    for column in candidate_layout.staged()[sheet]:
        marker = _new_cell(root, f'{column}3')
        marker.set('s', note)
        _write_text(marker, NOT_USED)
    for row in root.iter(x('row')):
        number = int(row.get('r'))
        for column, caption, like in added:
            if number == candidate_layout.FIRST_ROW - 1:
                header = etree.SubElement(row, x('c'), r=f'{column}{number}', s=cells['A4'].get('s'))
                _write_text(header, caption)
            elif candidate_layout.FIRST_ROW <= number <= candidate_layout.LAST_ROW:
                etree.SubElement(row, x('c'), r=f'{column}{number}', s=cells[f'{like}{number}'].get('s'))
    dimension = root.find(x('dimension'))
    if dimension is not None:
        dimension.set('ref', f'A1:{added[-1][0]}{candidate_layout.LAST_ROW}')


def state_sheet(layout: engine_context.StateLayout) -> bytes:
    """The ``Engine_State`` worksheet part: its cells, protected without a password."""
    root = etree.Element(x('worksheet'), nsmap={None: X, 'r': R})
    engine_view_layout.sheet_view(root, STATE)
    data = etree.SubElement(root, x('sheetData'))
    rows: dict[int, list[tuple[int, str, object]]] = defaultdict(list)
    for address, value in layout.cells.items():
        column, row = address_of(address)
        rows[row].append((column, address, value))
    for number in sorted(rows):
        row = etree.SubElement(data, x('row'), r=str(number))
        for _, address, value in sorted(rows[number]):
            cell = etree.SubElement(row, x('c'), r=address)
            if isinstance(value, bool):
                cell.set('t', 'b')
                etree.SubElement(cell, x('v')).text = str(int(value))
            elif isinstance(value, str) and value.startswith('='):
                etree.SubElement(cell, x('f')).text = value[1:]
            elif isinstance(value, str):
                cell.set('t', 'inlineStr')
                etree.SubElement(etree.SubElement(cell, x('is')), x('t')).text = value
            elif value is not None:
                etree.SubElement(cell, x('v')).text = repr(value) if isinstance(value, float) else str(value)
    root.append(workbook_protection.sheet_protection())
    return etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def title_merge(view: FormulaView, sheet: str) -> str | None:
    """Name the merge that spreads the sheet's title from A1 across row 1, when nothing else is under it."""
    cells = view.sheet(sheet)
    root = etree.fromstring(view.archive.read(view.parts[sheet]), _PARSER)
    for node in root.iter(x('mergeCell')):
        left, top, right, bottom = range_boundaries(node.get('ref'))
        covered = (f'{column_letter(column)}1' for column in range(2, right + 1))
        if (left, top, bottom) == (1, 1, 1) and right > 1 and not any(
                address in cells and (cells[address].formula is not None or cells[address].value not in (None, ''))
                for address in covered):
            return node.get('ref')
    return None


def banner_cell(view: FormulaView, sheet: str) -> str:
    """The first empty cell of row 1 from column B that Excel would show, where the sheet's banner goes.

    Excel shows only the first cell of a merged range, so a banner under a merge would never be seen.
    A title merged from A1 across row 1 does not count: the build cuts that merge back to A1
    (``title_merge``), so the banner sits beside the title as on every other sheet.
    """
    cells = view.sheet(sheet)
    root = etree.fromstring(view.archive.read(view.parts[sheet]), _PARSER)
    title = title_merge(view, sheet)
    merged = [range_boundaries(node.get('ref')) for node in root.iter(x('mergeCell')) if node.get('ref') != title]
    for column in range(2, 40):
        address = f'{column_letter(column)}1'
        if any(top == 1 and left <= column <= right for left, top, right, _ in merged):
            continue
        if address not in cells or (cells[address].formula is None and cells[address].value in (None, '')):
            return address
    raise ValueError(f'{sheet} has no empty cell in row 1 for its banner.')


def _cut_merge(root: etree._Element, ref: str) -> None:
    """Remove one merged range from a sheet, keeping the count of the ranges that remain."""
    for holder in root.iter(x('mergeCells')):
        for node in list(holder):
            if node.get('ref') == ref:
                holder.remove(node)
        if len(holder):
            holder.set('count', str(len(holder)))
        else:
            holder.getparent().remove(holder)


def build(draft: Path, destination: Path, *, distinguish_unrun: bool = False) -> CandidateReport:
    """Write the engine candidate from a release draft; refuse an existing destination."""
    if destination.exists():
        raise FileExistsError(destination)
    report = CandidateReport()
    with FormulaView(draft) as view:
        root = etree.fromstring(view.archive.read('xl/workbook.xml'), _PARSER)
        check_draft([node.get('name') for node in root.find(x('sheets'))],
                    [(node.get('localSheetId'), node.get('name')) for node in root.iter(x('definedName'))],
                    [r.get('Id') for r in etree.fromstring(view.archive.read('xl/_rels/workbook.xml.rels'), _PARSER)])
        if len(set(view.parts.values())) != len(view.parts) or len(set(view.archive.namelist())) != len(view.archive.namelist()):
            raise ValueError('Duplicate workbook parts or worksheet targets.')
        for sheet in candidate_layout.RELEASE_SHEETS:
            absent = {column for column, _, _ in candidate_layout.added()[sheet]}
            for column, caption in candidate_layout.headers()[sheet]:
                if column not in absent and view.cell(sheet, column + '4').value != caption:
                    raise ValueError(f'Unexpected ledger header in {sheet}!{column}4.')
        for column, caption in candidate_layout.comparison_headers():
            if view.cell(conversion_layout.DETAIL, column + '4').value != caption:
                raise ValueError(f'Unexpected conversion header in column {column}.')
        layout = _rehome_market(view, conversion_context.extend(engine_context.state_layout(view)), report)
        found = report_census.census(view)
        if found.unresolved:
            raise ValueError(f'A formula names a sheet the workbook does not hold: {"; ".join(found.unresolved)}.')
        report.segments, report.chunks = layout.segments, layout.chunks
        report.entries, report.locked = len(layout.closure.entries), layout.closure.locked
        columns = ledger_columns()
        drop_index = {view.sheetnames.index(sheet) for sheet in DROPPED}
        kept = [sheet for sheet in view.sheetnames if sheet not in DROPPED]
        new_order = [*kept, *report.added]
        banners = {sheet: banner_cell(view, sheet) for sheet in SHOWN_BANNERS if sheet in view.sheetnames}
        report.banners = {sheet: address for sheet, address in banners.items()}
        titles = {sheet: title_merge(view, sheet) for sheet in banners}
        chart_sources = {sheet: set(cells) for sheet, cells in found.chart_sources.items()}
        print_areas = print_area_cells(view)
        shape_keys = set(found.shape)
        gated_sheets = {conversion_layout.DETAIL, conversion_layout.VIEW} | set(found.cells) | {key.split('!')[0] for key in shape_keys} | set(banners)
        if distinguish_unrun:
            gated_sheets.update(('Summary', 'Risk Results'))
        if 'docProps/core.xml' not in view.archive.namelist():
            raise ValueError('Missing workbook document properties.')
        parts_by_sheet = dict(view.parts)
        dropped_parts = {parts_by_sheet[sheet] for sheet in DROPPED}
        sheet_of_part = {part: sheet for sheet, part in parts_by_sheet.items()}
        numbers = [int(re.sub(r'[^0-9]', '', part.rsplit('/', 1)[1])) for part in parts_by_sheet.values()]
        additions = {name: f'xl/worksheets/sheet{i + max(numbers)}.xml'
                     for i, name in enumerate(report.added, 1)}
        if set(additions.values()) & set(view.archive.namelist()):
            raise ValueError('A worksheet part already occupies a candidate destination.')
        names = dict(layout.names)
        names.update(engine_market_layout.names(view, home=engine_market_layout.DRAFT))
        names.update(engine_view_layout.names())
        if distinguish_unrun:
            names.update(engine_market_status.HELPERS)
            names.update(engine_view_layout.HELPERS)
        for sheet in candidate_layout.SHEETS:
            letters = columns[sheet]
            names[f'Engine_Out_{sheet}'] = (f'{quoted(sheet)}!${letters[0]}${candidate_layout.FIRST_ROW}:'
                                            f'${letters[-1]}${candidate_layout.LAST_ROW}')
        report.names_added = (*names, *conversion_layout.chart_names())
        if not set(conversion_layout.PLOTS) <= set(view.archive.namelist()):
            raise ValueError('Missing comparison charts.')
        view_styles: dict[str, int] = {}
        with ZipFile(draft) as source, ZipFile(destination, 'x', ZIP_DEFLATED, compresslevel=6) as output:
            for info in source.infolist():
                part = info.filename
                if part in dropped_parts or part == 'xl/calcChain.xml':
                    continue
                data = source.read(part)
                sheet = sheet_of_part.get(part)
                if part == 'xl/workbook.xml':
                    data = _workbook(data, names, drop_index, additions, report)
                elif part == 'xl/_rels/workbook.xml.rels':
                    data = _workbook_rels(data, dropped_parts, additions)
                elif part == '[Content_Types].xml':
                    data = _content_types(data, dropped_parts, additions)
                elif part == 'docProps/core.xml':
                    core = etree.fromstring(data, _PARSER)
                    tag = '{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}version'
                    for old in core.findall(tag):
                        core.remove(old)
                    etree.SubElement(core, tag).text = engine_context.engine_version()
                    data = etree.tostring(core, encoding='UTF-8', xml_declaration=True, standalone=True)
                elif part == 'docProps/app.xml':
                    data = _app(data, new_order)
                elif part == 'xl/styles.xml':
                    data, view_styles = engine_view_layout.styles(conversion_layout.styles(_styles(data)))
                elif part == engine_chart_cache.SUMMARY_CHART:
                    data = engine_chart_cache.clear_summary(data)
                elif part in conversion_layout.PLOTS:
                    data = conversion_layout.bind_chart(part, data)
                elif part.startswith('xl/drawings/drawing') and part.endswith('.xml'):
                    data = _buttons(data, report, summary=part == SUMMARY_DRAWING)
                elif (sheet in candidate_layout.SHEETS or sheet in gated_sheets
                      or sheet in engine_denominators.SHEETS or sheet in ('Appendix', 'Risk_Settings', 'Risk_Data')
                      or sheet in engine_market_layout.INHERITED):
                    root = etree.fromstring(data, _PARSER)
                    if sheet in candidate_layout.SHEETS:
                        report.cleared[sheet] = clear_ledger(root, columns[sheet])
                        add_columns(root, sheet)
                    if sheet in found.cells or any(key.startswith(f'{sheet}!') for key in shape_keys):
                        _expand_shared(root, view, sheet)
                        _gate_sheet(root, view, sheet, found, chart_sources.get(sheet, set()),
                                    print_areas.get(sheet, set()), report)
                    elif sheet == 'Risk_Data':
                        _expand_shared(root, view, sheet)
                    conversion_layout.apply(root, sheet, report)
                    if sheet in engine_denominators.SHEETS:
                        engine_denominators.apply(root, sheet)
                    if sheet == 'Risk_Data':
                        _market_status(root, distinguish_unrun=distinguish_unrun)
                        engine_market_ranks.apply(root)
                        _low_record_row(root)
                    if sheet in engine_market_layout.INHERITED:
                        _repoint_market(root, sheet, report)
                    if distinguish_unrun and sheet in ('Summary', 'Risk Results'):
                        for cell in root.iter(x('c')):
                            rule = cell.findtext(x('f'))
                            if rule and (prompt := _distinguish_unrun(rule)) != rule:
                                _set_formula(root, {cell.get('r'): cell}, cell.get('r'), prompt)
                    if sheet == 'Appendix':
                        _drop_links(root, sheet, report)
                    cells = {node.get('r'): node for node in root.iter(x('c'))}
                    if sheet in banners:
                        if titles[sheet]:
                            _cut_merge(root, titles[sheet])
                        _set_formula(root, cells, banners[sheet], 'Engine_Banner')
                    if sheet == 'Summary':
                        _set_formula(root, cells, RESULT_LINE, engine_context.result_formula())
                        _action_panel(root)
                    elif sheet == input_order.SHEET:
                        for address, formula in limit_formulas().items():
                            _set_formula(root, cells, address, formula)
                    elif sheet == 'Risk_Settings':
                        _market_link(root)
                    data = etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
                output.writestr(info, data)
            for name, part in additions.items():
                if name == engine_view_layout.SHEET:
                    output.writestr(part, engine_view_layout.worksheet(view_styles, split_checks=distinguish_unrun))
                else:
                    output.writestr(part, state_sheet(layout) if name == STATE else result_sheet(name))
    if report.buttons_added != [item[1] for item in ACTIONS]:
        destination.unlink()
        raise ValueError('Expected one Summary drawing with all four engine actions.')
    if (len(report.market_readers) != sum(map(len, engine_market_layout.INHERITED.values()))
            or report.in_part != ['!'.join(MESSAGE)]):
        destination.unlink()
        raise ValueError('Expected every inherited reader of the market identity and the market message.')
    _grey(destination, report)
    try:
        _split_long(destination, report)
    except Exception:
        # A long formula could not be split: no workbook with a formula over the limit is left behind.
        destination.unlink()
        destination.with_name(destination.name + '.split').unlink(missing_ok=True)
        raise
    return report


def _distinguish_unrun(text: str) -> str:
    """Partial evidence shares the incomplete prompt. Only a clean slate gets the first-run prompt."""
    return re.sub(r"""IF[(]('?Risk_Data'?![$]?Z[$]?1)="incomplete",""",
                  r'IF(OR(\1="incomplete",\1="missing"),', text)


def _market_status(root: etree._Element, *, distinguish_unrun: bool = False) -> None:
    """Guard the inherited report and reserve its independent setting and rank checks."""
    cells = {node.get('r'): node for node in root.iter(x('c'))}
    if 'Z1' not in cells:
        raise ValueError('Missing market status at Risk_Data!Z1.')
    original = cells['Z1'].findtext(x('f'))
    trial = None
    if distinguish_unrun:
        if 'Z5' not in cells or not (trial := cells['Z5'].findtext(x('f'))):
            raise ValueError('Missing market status at Risk_Data!Z5.')
    rules = engine_market_status.formulas(original, engine_market_ranks.rank_checks(), trial_status=trial)
    occupied = (rules.keys() & cells.keys()) - {'Z1', 'Z5'}
    if occupied:
        raise ValueError(f'Occupied Risk_Data status cells: {sorted(occupied)}.')
    for address, rule in rules.items():
        _set_formula(root, cells, address, rule)


def _gate_sheet(root: etree._Element, view: FormulaView, sheet: str, found: report_census.Census,
                charts: set[str], zeros: set[str], report: CandidateReport) -> None:
    """Withhold each census cell of a sheet and re-point its plan shape."""
    cells = {node.get('r'): node for node in root.iter(x('c'))}
    census = set(found.cells.get(sheet, ()))
    shape = {key.split('!', 1)[1] for key in found.shape if key.startswith(f'{sheet}!')}
    for address in sorted(census | shape, key=lambda a: address_of(a)[::-1]):
        text = view.cell(sheet, address).formula
        if text is None:
            continue
        text, replaced = repoint(short_reader(sheet, address, text), sheet)
        if replaced:
            report.repointed.setdefault(sheet, []).append(address)
        if (sheet, address) == MESSAGE and address in census:
            text = market_message(text)
            report.in_part.append(f'{sheet}!{address}')
        elif address in census:
            text = run_status(text) if (sheet, address) == RUN_STATUS else text
            text = gate(text, chart=address in charts, zero=address in zeros, banner=(sheet, address) in BANNER_TEXTS)
            report.gated.setdefault(sheet, []).append(address)
            if address in charts:
                report.chart_sources.setdefault(sheet, []).append(address)
        _set_formula(root, cells, address, text)


def print_area_cells(view: FormulaView) -> dict[str, set[str]]:
    """The cells each print area reads, by sheet (a withheld one gives 0, not an empty text)."""
    found: dict[str, set[str]] = defaultdict(set)
    for (owner, name), text in view.local_names.items():
        if name == '_xlnm.Print_Area':
            for item in references(text, owner, view):
                if item.size <= 50:
                    found[item.sheet].update(item.cells())
    return dict(found)


def _drop_links(root: etree._Element, sheet: str, report: CandidateReport) -> None:
    """Remove each link to a dropped sheet, and the cells of its index row."""
    links = root.find(x('hyperlinks'))
    if links is None:
        return
    rows: set[int] = set()
    for link in list(links):
        location = link.get('location') or ''
        if any(re.search(rf"(^|[#']){re.escape(name)}'?!", location) for name in DROPPED):
            links.remove(link)
            report.removed_links.append(f'{sheet}!{link.get("ref")}')
            rows.add(address_of(link.get('ref'))[1])
    if not len(links):
        root.remove(links)
    for node in root.iter(x('c')):
        if address_of(node.get('r'))[1] in rows and len(node):
            for child in list(node):
                node.remove(child)
            node.attrib.pop('t', None)
            report.removed_cells.append(f'{sheet}!{node.get("r")}')


def _workbook(data: bytes, names: Mapping[str, str], dropped: set[int], additions: Mapping[str, str],
              report: CandidateReport) -> bytes:
    """Drop the retired sheet, add ``Engine_State`` hidden, renumber sheet-scoped names and add the engine's names."""
    root = etree.fromstring(data, _PARSER)
    sheets = root.find(x('sheets'))
    nodes = list(sheets)
    for index in sorted(dropped, reverse=True):
        sheets.remove(nodes[index])
    next_id = 1 + max(int(node.get('sheetId')) for node in nodes)
    for i, name in enumerate(additions):
        node = etree.SubElement(sheets, x('sheet'), name=name, sheetId=str(next_id + i),
                                attrib={f'{{{R}}}id': 'rIdEngine' + name})
        if name == STATE:
            node.set('state', 'hidden')
    new_index = {}
    position = 0
    for index in range(len(nodes)):
        if index in dropped:
            continue
        new_index[index] = position
        position += 1
    defined = root.find(x('definedNames'))
    if defined is None:
        defined = etree.Element(x('definedNames'))
        sheets.addnext(defined)
    for node in list(defined):
        text = node.text or ''
        local = node.get('localSheetId')
        if (local is not None and int(local) in dropped) or any(
                re.search(rf"(^|[^A-Za-z_]){re.escape(name)}'?!", text) for name in DROPPED):
            defined.remove(node)
            report.names_removed.append(node.get('name'))
            continue
        if local is not None:
            node.set('localSheetId', str(new_index[int(local)]))
    for name, text in names.items():
        etree.SubElement(defined, x('definedName'), name=name).text = text
    owner = next(str(i) for i, node in enumerate(sheets) if node.get('name') == conversion_layout.DETAIL)
    for name, text in conversion_layout.chart_names().items():
        etree.SubElement(defined, x('definedName'), name=name, localSheetId=owner).text = text
    view = root.find(x('bookViews'))
    for item in view if view is not None else ():
        for attribute in ('activeTab', 'firstSheet'):
            if item.get(attribute) is not None and int(item.get(attribute)) in new_index:
                item.set(attribute, str(new_index[int(item.get(attribute))]))
    return etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def _workbook_rels(data: bytes, dropped: set[str], additions: Mapping[str, str]) -> bytes:
    """Drop the retired sheet's relationship and add ``Engine_State``'s."""
    root = etree.fromstring(data, _PARSER)
    for node in list(root):
        target = node.get('Target') or ''
        part = target.lstrip('/') if target.startswith('/') else f'xl/{target}'
        if part in dropped or part == 'xl/calcChain.xml':
            root.remove(node)
    for name, part in additions.items():
        if any(node.get('Id') == 'rIdEngine' + name for node in root):
            raise ValueError(f'Existing engine relationship for {name}.')
        etree.SubElement(root, f'{{{P}}}Relationship', Id='rIdEngine' + name, Type=f'{R}/worksheet',
                         Target=part.removeprefix('xl/'))
    return etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def _content_types(data: bytes, dropped: set[str], additions: Mapping[str, str]) -> bytes:
    """Drop the retired sheet's content type and add ``Engine_State``'s."""
    root = etree.fromstring(data, _PARSER)
    for node in list(root):
        if (node.get('PartName') or '').lstrip('/') in dropped | {'xl/calcChain.xml'}:
            root.remove(node)
    for part in additions.values():
        etree.SubElement(root, f'{{{T}}}Override', PartName='/' + part, ContentType=WORKSHEET_TYPE)
    return etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def _app(data: bytes, order: Sequence[str]) -> bytes:
    """List the candidate's sheets in the document properties."""
    root = etree.fromstring(data, _PARSER)
    titles = root.find('{*}TitlesOfParts/{*}vector')
    pairs = root.find('{*}HeadingPairs/{*}vector')
    if titles is not None:
        for child in list(titles):
            titles.remove(child)
        for name in order:
            etree.SubElement(titles, f'{{{V}}}lpstr').text = name
        titles.set('size', str(len(order)))
    if pairs is not None:
        counts = pairs.findall('{*}variant/{*}i4')
        if counts:
            counts[0].text = str(len(order))
    return etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def _low_record_row(root: etree._Element) -> None:
    """Fix the height of the row that keeps the market run's record, or Excel makes it as high as the wrapped text."""
    row = next(row for row in root.iter(x('row')) if row.get('r') == '8')
    row.set('ht', '16')
    row.set('customHeight', '1')


def _action_panel(root: etree._Element) -> None:
    """Keep the existing navigation and dollar selector free and reuse their styles."""
    dimension = root.find(x('dimension'))
    cols = root.find(x('cols'))
    cells = {node.get('r'): node for node in root.iter(x('c'))}
    links = root.find(x('hyperlinks'))
    if (dimension.get('ref') != f'A1:K{input_record.LAST_ROW}' or any(int(col.get('max')) > 11 for col in cols)
            or 'K4' in cells or any(address_of(a)[0] > 11 for a in cells)
            or any(link.get('ref') in ACTION_LINKS for link in links)):
        raise ValueError('The Summary action area must be empty.')
    dimension.set('ref', f'A1:M{input_record.LAST_ROW}')
    for n, width in (('12', '3'), ('13', '34')):
        etree.SubElement(cols, x('col'), min=n, max=n, width=width, customWidth='1')
    for address, text in ACTION_NOTES.items():
        cell = _set_text(root, cells, address, text)
        source = 'K5' if address in ACTION_LINKS else 'K3' if address in ('M3', 'M13') else 'K22'
        cell.set('s', cells[source].get('s'))
    for address, destination in ACTION_LINKS.items():
        etree.SubElement(links, x('hyperlink'), ref=address, location=destination)


def _market_link(root: etree._Element) -> None:
    """Keep the direct jump from risk settings on the Run market risk button."""
    link = root.find(f"{x('hyperlinks')}/{x('hyperlink')}[@ref='E8']")
    if link is None or link.get('location') != 'Summary!K20':
        raise ValueError('Unexpected Run market risk link.')
    link.set('location', 'Summary!M8')


def _buttons(data: bytes, report: CandidateReport, *, summary: bool) -> bytes:
    """Add the four actions to the Summary drawing. A draft drawing that already runs a macro is refused."""
    root = etree.fromstring(data, _PARSER)
    if any(node.get('macro') for node in root.iter()):
        raise ValueError('Unexpected macro in the draft drawings.')
    if not summary:
        return data
    identifier = 1 + max((int(item.get('id', '0')) for item in root.iter(f'{{{D}}}cNvPr')), default=0)
    for row, label, macro, description in ACTIONS:
        fill, ink = ('E3ECEC', '173B4B') if macro == 'CancelCalculate' else ('173B4B', 'FFFFFF')
        native_package._button(root, identifier, label, macro, description, 5, 208, fill, ink)
        start = root[-1].find(f'{{{D}}}from')
        start.find(f'{{{D}}}col').text = '12'
        start.find(f'{{{D}}}row').text = str(row - 1)
        start.find(f'{{{D}}}rowOff').text = str(3 * 9525)
        report.buttons_added.append(label)
        identifier += 1
    return etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def _styles(data: bytes) -> bytes:
    """Add the grey format that withheld cells take."""
    root = etree.fromstring(data, _PARSER)
    dxfs = root.find(x('dxfs'))
    if dxfs is None:
        dxfs = etree.SubElement(root, x('dxfs'))
    dxfs.append(etree.fromstring(GREY_DXF))
    dxfs.set('count', str(len(dxfs)))
    return etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def _grey(path: Path, report: CandidateReport) -> None:
    """Grey, by one rule a sheet, the withheld cells and ledgers of a base result, and the stored rows of a batch, that are not current."""
    with ZipFile(path) as archive:
        styles = etree.fromstring(archive.read('xl/styles.xml'), _PARSER)
        dxf = len(styles.find(x('dxfs'))) - 1
        book = etree.fromstring(archive.read('xl/workbook.xml'), _PARSER)
        rels = etree.fromstring(archive.read('xl/_rels/workbook.xml.rels'), _PARSER)
        targets = {node.get('Id'): node.get('Target') for node in rels}
        parts = {node.get('name'): 'xl/' + targets[node.get(f'{{{R}}}id')].lstrip('/').removeprefix('xl/')
                 for node in book.find(x('sheets'))}
        contents = {info.filename: archive.read(info.filename) for info in archive.infolist()}
        infos = archive.infolist()
    rules = [(sheet, runs(shown), f'NOT({GATE})') for sheet, addresses in report.gated.items()
             if (shown := [address for address in addresses if (sheet, address) not in BANNER_TEXTS])]
    rules += [(sheet, area, OLD_ROW) for sheet, area in STORED_ROWS.items() if sheet in parts]
    for sheet, letters in ledger_columns().items():
        columns = [column for column in letters if column not in candidate_layout.staged()[sheet]]
        block = f'{columns[0]}{candidate_layout.FIRST_ROW}:{columns[-1]}{candidate_layout.LAST_ROW}'
        rules.append((sheet, block, 'AND(Engine_BaseStatus<>"current",Engine_BaseStatus<>"review")'))
    for sheet, area, condition in rules:
        part = parts[sheet]
        root = etree.fromstring(contents[part], _PARSER)
        rule = etree.Element(x('conditionalFormatting'), sqref=area)
        cf = etree.SubElement(rule, x('cfRule'), type='expression', dxfId=str(dxf), priority='1', stopIfTrue='1')
        etree.SubElement(cf, x('formula')).text = condition
        for existing in root.iter(x('cfRule')):
            existing.set('priority', str(int(existing.get('priority', '1')) + 1))
        _insert(root, rule)
        contents[part] = etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
    temporary = path.with_name(path.name + '.grey')
    with ZipFile(temporary, 'x', ZIP_DEFLATED, compresslevel=6) as output:
        for info in infos:
            output.writestr(info, contents[info.filename])
    temporary.replace(path)


def formula_parts(view: FormulaView, sheet: str) -> dict[str, str]:
    """The helper cells of a sheet's long formulas: each one's text by the reference that reads it."""
    if sheet not in formula_split.HELPER_CELLS:
        return {}
    column, first = address_of(formula_split.HELPER_CELLS[sheet])
    found = {}
    for address, cell in view.sheet(sheet).items():
        if cell.formula is not None and address_of(address)[0] == column and address_of(address)[1] >= first:
            found[f'${column_letter(column)}${address_of(address)[1]}'] = cell.formula
    return found


def holds_formula(view: FormulaView, sheet: str) -> Callable[[str], bool]:
    """A test for a sheet's formulas: whether a reference names one cell that holds a formula."""
    def held(reference: str) -> bool:
        """Whether the cell a reference names holds a formula."""
        owner, address = split_reference(reference, sheet)
        return owner in view.parts and view.cell(owner, address).is_formula

    return held


def whole_formula(view: FormulaView, sheet: str, address: str) -> str | None:
    """A cell's formula as its generator wrote it: the helper cells of a long formula put back.

    A helper that stands where the build puts none is refused (``formula_split.SplitError``).
    """
    text = view.cell(sheet, address).formula
    if text is None:
        return None
    return formula_split.whole(text, sheet, lambda cell: view.cell(sheet, cell).formula, is_formula=holds_formula(view, sheet))


def _split_long(path: Path, report: CandidateReport) -> None:
    """Bring every formula within the limit by moving whole arguments to the sheet's hidden column."""
    changed: dict[str, bytes] = {}
    with FormulaView(path) as view:
        for sheet in view.sheetnames:
            held = view.sheet(sheet)
            long = sorted((address for address, cell in held.items()
                           if cell.formula is not None and len(cell.formula) > engine_context.MAX_FORMULA),
                          key=lambda address: address_of(address)[::-1])
            if not long:
                continue
            root = etree.fromstring(view.archive.read(view.parts[sheet]), _PARSER)
            index, row = address_of(formula_split.HELPER_CELLS.get(sheet, 'A1'))
            if (sheet not in formula_split.HELPER_CELLS or any(address_of(address)[0] >= index for address in held)
                    or any(int(node.get('max')) >= index for node in root.iter(x('col')))):
                raise ValueError(f'{sheet} has a formula over {engine_context.MAX_FORMULA} characters and no free column for its parts.')
            column = column_letter(index)
            cells = {node.get('r'): node for node in root.iter(x('c'))}
            for address in long:
                formula = cells[address].find(x('f'))
                if formula.attrib:
                    raise ValueError(f'{sheet}!{address} shares its formula or fills a range; it cannot be split.')
                formula.text, parts = formula_split.split(held[address].formula, engine_context.MAX_FORMULA, column, row,
                                                          target=workbook_budget.LONG_FORMULA,
                                                          is_formula=holds_formula(view, sheet))
                for reference, text in parts.items():
                    _set_formula(root, cells, reference.replace('$', ''), text)
                report.parts[f'{sheet}!{address}'] = [reference.replace('$', '') for reference in parts]
                row += len(parts)
            columns = root.find(x('cols'))
            if columns is None:
                columns = etree.Element(x('cols'))
                _insert(root, columns)
            etree.SubElement(columns, x('col'), min=str(index), max=str(index), width='12', customWidth='1', hidden='1')
            dimension = root.find(x('dimension'))
            if dimension is not None:
                first_column, first_row, _, last_row = range_boundaries(dimension.get('ref'))
                dimension.set('ref', f'{column_letter(first_column)}{first_row}:{column}{max(last_row, row - 1)}')
            changed[view.parts[sheet]] = etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
    if not changed:
        return
    temporary = path.with_name(path.name + '.split')
    with ZipFile(path) as source, ZipFile(temporary, 'x', ZIP_DEFLATED, compresslevel=6) as output:
        for info in source.infolist():
            output.writestr(info, changed.get(info.filename) or source.read(info.filename))
    temporary.replace(path)


def main(arguments: Sequence[str] | None = None) -> int:
    """Build the candidate from a draft and print what changed."""
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument('draft', type=Path)
    parser.add_argument('candidate', type=Path)
    options = parser.parse_args(arguments)
    report = build(options.draft, options.candidate)
    print('\n'.join(report.lines()), flush=True)
    return 0


if __name__ == '__main__':
    sys.exit(main())
