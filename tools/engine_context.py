"""The base context of the engine candidate: which cells drive a base result, and the cells that say so.

A base result is current only for the inputs it was computed from. The reader loads six
blocks (``BASE_BLOCKS``, the registry's order in ``contracts/engine_facts.json``); this
module finds every cell those blocks depend on and writes, on the ``Engine_State`` sheet,
one context segment for each cell a person can edit, the chunks the segments are joined
into, the base status and the banner.

States, invariants and the cells that hold them (design K-6, sections 2.1, 2.3 and 2.5):

- **Entry and derived cells.** The precedent closure of the block cells is found by reading
  every formula the blocks depend on. A closure cell a person can edit (an unlocked cell,
  ``workbook_protection.entry_cells``) is an *entry cell* and has exactly one segment; its
  precedents are not followed, since the segment already holds its value. Every other
  closure cell is a *derived cell* (a formula, covered through its precedents) or a *locked
  literal*: a literal or blank on a locked cell, such as an asset label, that only a build
  changes. Locked literals are counted and named, never silently dropped.
- **No closure cell on a result, report or state sheet**, except the ``Mix`` and ``Rules``
  ranges of ``Engine_State``. Such a cell would make the context read a result, so no run
  could ever be current; the closure refuses it (``ClosureError``).
- **A segment** is the formula marker (``f`` or ``v``), then the kind branch of
  ``SEGMENT_BRANCHES`` (the K-1 markers), then ``SEGMENT_END``. A number that needs more
  than 15 significant digits makes its segment ``NA()``: the context is then an error and the
  state ``invalid``. A logical value never shares a segment with its text or number, a blank
  never shares one with an empty text, and a literal never shares one with a formula of equal
  value.
- **Chunks.** Segments are joined in the generated order into chunk cells. Each chunk formula
  is at most ``MAX_FORMULA`` characters; its text at build values is checked against
  ``MAX_CHUNK_TEXT`` by the tests. The stored context is a row of as many cells as there are
  chunks.
- **Status precedence.** ``invalid`` > ``none`` > ``stale`` > ``review`` > ``current``; the
  first test that holds wins, and an error anywhere lands in ``invalid``.
- **The input cap** has one check cell, itself a segment: ``NA()`` when a money entry or
  an expense cell is above ``MONEY_CAP``, or a year's expenses above ``EXPENSE_TOTAL_CAP``. The rows come from ``risk_engine.money_cap``.

The ``Mix`` block is a range of references to entry cells: a plain reference, or a ``CHOOSE``
that selects one of the allocation profiles by the plan's profile number. Both give the
entry's own bits; a Mix cell that does arithmetic is refused by the tests. The ``Rules``
block holds four build constants (``RULES``), pinned by test to what Python's reader gives on
the candidate.
"""

from __future__ import annotations

from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass, field
import json
from pathlib import Path
import re

from lxml import etree

import workbook_protection
from irmaa_history import HISTORY, error_message, error_row
from risk_engine.money_cap import EXPENSE_ROWS, EXPENSE_TOTAL_CAP, MONEY_CAP, MONEY_ROWS
from risk_engine.scenario import (
    ASSET_ROWS, CORRELATION_ROWS, ONE_TIME_EXPENSE_ROWS, SCENARIO_INPUT_ROWS,
    TAX_TABLE_LAST_ROW, asset_profile_start,
)
from filing_profile import PROFILE_ROW, SINGLE_DORMANT_INPUTS
import input_order
import law_sources
from workbook_formulas import Area, FormulaView, address_of, column_letter, quoted, references

ROOT = Path(__file__).resolve().parents[1]
FACTS = ROOT / 'contracts' / 'engine_facts.json'
STATE_SHEET = 'Engine_State'
CONTEXT_PREFIX = 'engine-context-v2|'
MAX_FORMULA = 800
MAX_CHUNK_TEXT = 8000
NUMBER_FORMAT = '0.00000000000000E+00'
STATES = ('invalid', 'none', 'stale', 'review', 'current')
BANNERS = {
    'invalid': 'An entry needs attention. Choose Calculate plan to see which one.',
    'none': 'Calculate the plan.',
    'stale': 'Results are out of date. Calculate.',
}
# The context segment of one cell. The sheet reader tells four kinds of cell apart (``ENGINE_CELL_*``
# in ``EngineTypes.bas``), so each kind has a branch and a marker: the worksheet test, the kind, the
# marker and what follows it. The logical test comes before the number test because LibreOffice
# holds a logical value as a number. A text carries its length, so no text can pass for the end of
# one segment and the start of the next. A cell of no kind, an error, makes the segment an error.
# ``tests/engine_fixture_workbook.py`` (K-1) reads these branches from here: one source.
SEGMENT_BRANCHES: tuple[tuple[str, str, str, str], ...] = (
    ('ISBLANK', 'ENGINE_CELL_BLANK', 'b', ''),
    ('ISLOGICAL', 'ENGINE_CELL_FLAG', 'l', '&--{cell}'),
    ('ISNUMBER', 'ENGINE_CELL_NUMBER', 'n', '&TEXT({cell},"' + NUMBER_FORMAT + '")'),
    ('ISTEXT', 'ENGINE_CELL_TEXT', 't', '&LEN({cell})&":"&{cell}'),
)
SEGMENT_ERROR, SEGMENT_END = 'NA()', '|'
FORMULA_MARK, LITERAL_MARK = 'f', 'v'

# The base blocks, by the registry's block order, and where each is read on the candidate.
BASE_BLOCKS = ('Plan', 'Law', 'Mix', 'OneOffs', 'Rules', 'Sources')
# The law source blocks, which both readers read last.
SOURCES = 'Sources'
PLAN_SHEET, LAW_SHEET, ALLOCATION_SHEET = 'Inputs', 'Tax_Tables', 'Asset_Allocation'
LAW_COLUMNS = 'ABCDEFGH'
PLAN_ROW_TOTAL = 153
ASSETS = len(ASSET_ROWS)
ACCOUNT_COLUMNS = 'BCDE'
PROFILES = 3
WORKING_PROFILE_ROW, RETIREMENT_PROFILE_ROW = 15, 16
# Python's reader takes these from a label and a header (``plan_inputs.Conventions``), and the dated
# history flag from the layout, which always has the history rows; on the candidate they are build
# constants. ``tests/test_engine_context.py`` pins them to ``read_plan_inputs(candidate)``.
RULES: tuple[tuple[str, bool], ...] = (
    ('real_wage_growth', False), ('benefit_floor', True), ('retained_basis', True), ('dated_history', True),
)

# Engine_State: column A holds labels and column B the cells, by name.
CELLS: dict[str, str] = {
    'Engine_Version': 'B1', 'Engine_BaseStatus': 'B2', 'Engine_Banner': 'B3', 'Engine_InputsReady': 'B4',
    'Engine_ChunkCount': 'B5', 'Engine_ReviewYear': 'B6', 'Engine_ReviewRule': 'B7', 'Engine_YearCount': 'B8',
    'Engine_FirstAge': 'B9', 'Engine_LastAge': 'B10', 'Engine_CapCheck': 'B11',
}
LABELS: dict[str, str] = {
    'Engine_Version': 'Engine version', 'Engine_BaseStatus': 'Base status', 'Engine_Banner': 'Banner',
    'Engine_InputsReady': 'Plan rows when the inputs are ready (0 when not)', 'Engine_ChunkCount': 'Context chunks',
    'Engine_ReviewYear': 'Stored review year', 'Engine_ReviewRule': 'Stored review rule',
    'Engine_YearCount': 'Stored plan rows', 'Engine_FirstAge': 'Stored first plan age',
    'Engine_LastAge': 'Stored last plan age', 'Engine_CapCheck': 'Input cap check',
}
STORED = ('Engine_ReviewYear', 'Engine_ReviewRule', 'Engine_YearCount', 'Engine_FirstAge', 'Engine_LastAge')
LIVE_ROW, STORED_ROW = 13, 14
RULES_FIRST_ROW = 17
MIX_FIRST_ROW = 23
CAP_FIRST_ROW = 43
SEGMENT_COLUMN, SEGMENT_SOURCE_COLUMN = 'L', 'K'
SEGMENT_FIRST_ROW = 2
CAP_OK = 'within cap'



class ClosureError(ValueError):
    """The base blocks read a cell no run could keep current, or a formula whose precedents are not fixed."""


def engine_version() -> str:
    """The version constant declared in ``EngineTypes.bas``, which the Runner stores with a result."""
    from vba_modules import ENGINE

    source = ENGINE[0].path.read_text(encoding='ascii')
    from product_version import PRODUCT_VERSION, generated_source

    if source != generated_source(source):
        raise ValueError('Run tools/product_version.py before building the candidate.')
    return PRODUCT_VERSION


def registry_blocks(path: Path = FACTS) -> tuple[str, ...]:
    """The block names in the registry's load order."""
    return tuple(block['name'] for block in json.loads(path.read_text(encoding='utf-8'))['blocks'])


def plan_rows() -> tuple[int, ...]:
    """The ``Inputs`` rows of the Plan block the reader loads: the rows ``plan_inputs._entered`` gives a value.

    The selected scenario's rows (``SCENARIO_INPUT_ROWS`` less 122 and 123, which ``_entered``
    takes from the dated history), the scenario choice in row 4, the household profile, the
    opening year, the fee and the healthcare inflation (130 to 132), the history rows
    ``_history`` reads, and the rows with their own entry check (``input_order.STAGED``). Every other row of the block loads as blank.
    """
    history = {row for entry in HISTORY for row in (entry.magi, entry.status, entry.year)}
    rows = {4, PROFILE_ROW, 130, 131, 132} | (set(SCENARIO_INPUT_ROWS) - {122, 123}) | history
    rows |= {staged.row for staged in input_order.STAGED}
    return tuple(sorted(rows))


def absolute(address: str) -> str:
    """``B12`` as ``$B$12``."""
    found = re.fullmatch(r'\$?([A-Z]+)\$?([0-9]+)', address)
    if found is None:
        raise ValueError(f'Not a cell address: {address!r}.')
    return f'${found[1]}${found[2]}'


def catalog_entries() -> tuple[tuple[str, int | str], ...]:
    """The issued workbook carries exactly the current table and California policy version."""
    import state_catalog as catalog
    from state_policy import CALIFORNIA_POLICY, WORKBOOK_CA_POLICY_VERSION_CELL

    return ((WORKBOOK_CA_POLICY_VERSION_CELL, CALIFORNIA_POLICY.version), *catalog.MARKERS,
            *zip(catalog.TABLE_CODE_CELLS, (p.jurisdiction for p in catalog.POLICIES), strict=True),
            *zip(catalog.TABLE_VERSION_CELLS, (p.version for p in catalog.POLICIES), strict=True))


def catalog_ready() -> str:
    """A changed, calculated or mistyped catalog invalidates the context before Calculate."""
    tests = []
    for address, expected in catalog_entries():
        cell = f'{LAW_SHEET}!{absolute(address)}'
        tests.append(f'NOT(_xlfn.ISFORMULA({cell}))')
        if isinstance(expected, int):
            tests.extend((f'ISNUMBER({cell})', f'SIGN({cell}-{expected})=0'))
        else:
            tests.extend((f'ISTEXT({cell})', f'EXACT({cell},"{expected}")'))
    return 'AND(' + ','.join(tests) + ')'


NAME_WHITESPACE = '\t\n\v\f\r\x1c\x1d\x1e\x1f \x85\xa0\u1680' + ''.join(chr(i) for i in range(8192, 8203)) + '\u2028\u2029\u202f\u205f\u3000'


def name_ready() -> str:
    """Match str.strip() on a scenario name. Excel TRIM alone leaves nonbreaking spaces."""
    expression = f'{PLAN_SHEET}!$B$7'
    for char in NAME_WHITESPACE:
        token = f'CHAR({ord(char)})' if ord(char) < 32 else f'"{char}"'
        expression = f'SUBSTITUTE({expression},{token},"")'
    return f'LEN({expression})>0'


INPUTS_READY = (f'IFERROR(IF(AND({catalog_ready()},{name_ready()},'
                f'SUMPRODUCT(--(LEN(Engine_InputErrors)>0))=0),{PLAN_SHEET}!$B$70,0),0)')


def column_index(letters: str) -> int:
    """The 1-based number of a column, from its letters."""
    return address_of(f'{letters}1')[0]


def ref(sheet: str, address: str, *, local: str | None = None) -> str:
    """An absolute reference to a cell, without the sheet name when it is on ``local``."""
    return absolute(address) if sheet == local else f'{quoted(sheet)}!{absolute(address)}'


def segment_formula(cell: str) -> str:
    """The segment formula of one entry cell (without ``=``): formula marker, kind branch, end mark.

    The number branch makes the segment an error when the value needs more than 15 significant
    digits, so such an entry makes the whole context an error (state ``invalid``).
    """
    text = SEGMENT_ERROR
    for test, _, marker, rest in reversed(SEGMENT_BRANCHES):
        branch = f'"{marker}"{rest.format(cell=cell)}'
        if test == 'ISNUMBER':
            # Excel accepts equality for some adjacent stored numbers. SIGN keeps the difference
            # observable. Subtraction converts the scientific text to a number on both hosts.
            branch = f'IF(SIGN({cell}-TEXT({cell},"{NUMBER_FORMAT}")),{SEGMENT_ERROR},{branch})'
        text = f'IF({test}({cell}),{branch},{text})'
    return f'IF(_xlfn.ISFORMULA({cell}),"{FORMULA_MARK}","{LITERAL_MARK}")&{text}&"{SEGMENT_END}"'


def segment(value: float | int | str | bool | None, *, formula: bool = False) -> str | None:
    """What ``segment_formula`` shows for a cell, in Python; ``None`` where the workbook shows an error.

    ``None`` as a value is a blank cell, ``''`` a cell holding an empty text. A number is shown
    by its 15-digit text; one that text does not give back exactly is an error.
    """
    marker = {kind: mark for _, kind, mark, _ in SEGMENT_BRANCHES}
    head = FORMULA_MARK if formula else LITERAL_MARK
    if value is None:
        body = marker['ENGINE_CELL_BLANK']
    elif isinstance(value, bool):
        body = f'{marker["ENGINE_CELL_FLAG"]}{int(value)}'
    elif isinstance(value, str):
        body = f'{marker["ENGINE_CELL_TEXT"]}{len(value)}:{value}'
    else:
        shown = f'{float(value):.14E}'
        if float(shown) != value:
            return None
        body = f'{marker["ENGINE_CELL_NUMBER"]}{shown}'
    return f'{head}{body}{SEGMENT_END}'


def exact_at_fifteen_digits(value: object) -> bool:
    """Whether a value is not a number, or a number that its 15-digit text gives back exactly."""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return True
    return float(f'{float(value):.14E}') == value


def chunk_formulas(segments: Sequence[str], *, prefix: str = CONTEXT_PREFIX) -> list[str]:
    """Join segment cell references in order into chunk formulas of at most ``MAX_FORMULA`` characters.

    The first chunk starts with the context prefix. No segment is split across two chunks.
    """
    chunks: list[str] = []
    current = f'"{prefix}"'
    for reference in segments:
        if len(current) + 1 + len(reference) > MAX_FORMULA:
            chunks.append(current)
            current = reference
        else:
            current = f'{current}&{reference}' if current else reference
    chunks.append(current)
    # Balance a short final chunk with its full neighbour. Keep the prefixed chunk intact.
    if len(chunks) > 2:
        left, right = chunks[-2].split('&'), chunks[-1].split('&')
        while len(left) > 1:
            moved = [left[-1], *right]
            if len('&'.join(moved)) >= len('&'.join(left)):
                break
            left.pop()
            right = moved
        chunks[-2:] = ['&'.join(left), '&'.join(right)]
    return chunks


def status_formula(chunks: int) -> str:
    """The base status, ``invalid`` > ``none`` > ``stale`` > ``review`` > ``current``, any error giving ``invalid``."""
    live, stored = 'Engine_LiveContext', 'Engine_BaseContext'
    return (f'IFERROR(IF(OR(SUMPRODUCT(--ISERROR({live}))>0,SUMPRODUCT(--(LEN({live})>32767))>0),"invalid",'
            f'IF(NOT(AND(ISNUMBER(Engine_InputsReady),Engine_InputsReady>0)),"invalid",'
            f'IF(SUMPRODUCT(--(LEN({stored})>0))=0,"none",'
            f'IF(SUMPRODUCT(--EXACT({live},{stored}))<>{chunks},"stale",'
            f'IF(LEN(Engine_ReviewYear)>0,"review","current"))))),"invalid")')


def banner_formula() -> str:
    """The banner for each state; ``current`` shows none."""
    status = 'Engine_BaseStatus'
    return (f'IF({status}="invalid","{BANNERS["invalid"]}",IF({status}="none","{BANNERS["none"]}",'
            f'IF({status}="stale","{BANNERS["stale"]}",IF({status}="review","The plan needs review from "'
            f'&Engine_ReviewYear&" ("&Engine_ReviewRule&"). Later years are not shown.",""))))')


# What Summary says of the base result on its first page, which the banner is not printed on.
RESULT_LINES = {
    'current': 'Up to date with the inputs.',
    'none': 'Not calculated yet. Choose Calculate plan.',
    'stale': 'Out of date. Choose Calculate plan.',
}


def result_formula() -> str:
    """The line on Summary for each state. It reads the base status and works out no state itself."""
    tests = ''.join(f'IF(Engine_BaseStatus="{state}","{text}",' for state, text in RESULT_LINES.items())
    return (f'{tests}IF(Engine_BaseStatus="review","Needs review from "&Engine_ReviewYear&". Later years are not shown.",'
            f'"{BANNERS["invalid"]}"' + ')' * (len(RESULT_LINES) + 1))


def cap_cells() -> list[tuple[str, str]]:
    """Each input cap test, by label and formula (without ``=``): ``TRUE`` when that cell is above its cap.

    The money rows are read from the selected column through ``Inputs!B``; the expense cells from ``Inputs!C75:C82``. A year's total is tested once for
    each expense row, summing the cells of that row's year.
    """
    tests: list[tuple[str, str]] = []
    for row in MONEY_ROWS:
        cell = f'{PLAN_SHEET}!$B${row}'
        tests.append((f'{PLAN_SHEET}!B{row}', f'IF(ISNUMBER({cell}),ABS({cell})>{MONEY_CAP:.0E},FALSE)'))
    years, amounts = (f'{PLAN_SHEET}!${column}${EXPENSE_ROWS[0]}:${column}${EXPENSE_ROWS[-1]}' for column in 'BC')
    for row in EXPENSE_ROWS:
        cell = f'{PLAN_SHEET}!$C${row}'
        tests.append((f'{PLAN_SHEET}!C{row}', f'IF(ISNUMBER({cell}),ABS({cell})>{MONEY_CAP:.0E},FALSE)'))
    for row in EXPENSE_ROWS:
        year = f'{PLAN_SHEET}!$B${row}'
        tests.append((f'{PLAN_SHEET}!B{row} year total',
                      f'IF(ISNUMBER({year}),SUMIF({years},{year},{amounts})>{EXPENSE_TOTAL_CAP:.0E},FALSE)'))
    return tests


def cap_check_formula() -> str:
    """The one cap check cell: an error when any cap test holds, else ``CAP_OK``."""
    first, last = CAP_FIRST_ROW, CAP_FIRST_ROW + len(cap_cells()) - 1
    return f'IF(COUNTIF($B${first}:$B${last},TRUE)>0,NA(),"{CAP_OK}")'


def mix_cells() -> dict[str, str]:
    """The ``Mix`` block on ``Engine_State``, by address: formulas (without ``=``) in the registry's layout.

    Rows: asset names, means, volatilities, ordinary yields, qualified yields, the correlation
    rows, then the four account rows of the working profile and of the retirement profile; one
    column an asset. A profile cell selects the plan's profile with ``CHOOSE``.
    """
    sheet = quoted(ALLOCATION_SHEET)
    rows: list[list[str]] = [[f'{sheet}!$A${row}' for row in ASSET_ROWS]]
    for column in 'BCDE':
        rows.append([f'{sheet}!${column}${row}' for row in ASSET_ROWS])
    for row in CORRELATION_ROWS:
        rows.append([f'{sheet}!${column}${row}' for column in 'BCDEF'])
    for selector in (WORKING_PROFILE_ROW, RETIREMENT_PROFILE_ROW):
        for column in ACCOUNT_COLUMNS:
            rows.append([
                f'CHOOSE({PLAN_SHEET}!$B${selector},' + ','.join(
                    f'{sheet}!${column}${asset_profile_start(profile) + asset}' for profile in range(1, PROFILES + 1)) + ')'
                for asset in range(ASSETS)])
    cells: dict[str, str] = {}
    for offset, values in enumerate(rows):
        for index, formula in enumerate(values):
            cells[f'{column_letter(2 + index)}{MIX_FIRST_ROW + offset}'] = formula
    return cells


def mix_area() -> str:
    """The ``Mix`` block's range on ``Engine_State``."""
    last = MIX_FIRST_ROW + 1 + 4 + ASSETS + 2 * len(ACCOUNT_COLUMNS) - 1
    return f'$B${MIX_FIRST_ROW}:${column_letter(1 + ASSETS)}${last}'


def rules_area() -> str:
    """The ``Rules`` block's range on ``Engine_State``."""
    return f'$B${RULES_FIRST_ROW}:$B${RULES_FIRST_ROW + len(RULES) - 1}'


def block_areas() -> dict[str, str]:
    """Each base block's range on the candidate, by block name, in the registry's order."""
    return {
        'Plan': f'{PLAN_SHEET}!$B$1:$B${PLAN_ROW_TOTAL}',
        'Law': f'{LAW_SHEET}!$A$1:$H${TAX_TABLE_LAST_ROW}',
        'Mix': f'{STATE_SHEET}!{mix_area()}',
        'OneOffs': f'{PLAN_SHEET}!$B${ONE_TIME_EXPENSE_ROWS.start}:$C${ONE_TIME_EXPENSE_ROWS.stop}',
        'Rules': f'{STATE_SHEET}!{rules_area()}',
        SOURCES: f'{law_sources.SHEET}!{law_sources.AREA}',
    }


def block_cells(view: FormulaView, entries: Mapping[str, frozenset[str]]) -> dict[str, list[tuple[str, str]]]:
    """The cells each base block's reader loads, in block order.

    ``Plan``: ``Inputs!B`` at ``plan_rows``. ``Law``: the numeric literals of ``Tax_Tables!A1:H265``
    (texts and formulas load as blank and so drive nothing). ``Mix`` and ``Rules``: their
    ``Engine_State`` ranges. ``OneOffs``: ``Inputs!B75:C83``, the expense rows and the row the
    reader refuses entries in. ``Sources``: the figures of ``law_sources``.
    """
    law = [(LAW_SHEET, f'{column}{row}') for row in range(1, TAX_TABLE_LAST_ROW + 1) for column in LAW_COLUMNS
           if f'{column}{row}' in entries.get(LAW_SHEET, frozenset())]
    mix = [(STATE_SHEET, address) for address in mix_cells()]
    rules = [(STATE_SHEET, f'B{RULES_FIRST_ROW + offset}') for offset in range(len(RULES))]
    one_offs = [(PLAN_SHEET, f'{column}{row}') for row in range(ONE_TIME_EXPENSE_ROWS.start, ONE_TIME_EXPENSE_ROWS.stop + 1)
                for column in 'BC']
    del view
    return {'Plan': [(PLAN_SHEET, f'B{row}') for row in plan_rows()], 'Law': law, 'Mix': mix,
            'OneOffs': one_offs, 'Rules': rules, SOURCES: [(law_sources.SHEET, place) for place in law_sources.FIGURES]}


def entry_cells(view: FormulaView, sheets: Iterable[str]) -> dict[str, frozenset[str]]:
    """The unlocked cells of each named sheet, by ``workbook_protection``'s rule for the product build."""
    found: dict[str, frozenset[str]] = {}
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True)
    for sheet in sheets:
        root = etree.fromstring(view.archive.read(view.parts[sheet]), parser)
        found[sheet] = frozenset(workbook_protection.entry_cells(sheet, root))
    return found


@dataclass(frozen=True)
class Closure:
    """The precedent closure of the base blocks.

    ``entries`` holds each entry cell once, in the generated order (block order, then the
    order the closure first reaches it); ``derived`` the formula cells followed; ``locked``
    each literal or blank on a locked cell, with its kind; ``constants`` the ``Rules`` cells;
    ``by_block`` the entry cells each block reaches; ``feeds`` each block cell's entry cells.
    """

    entries: tuple[tuple[str, str], ...]
    derived: frozenset[tuple[str, str]]
    locked: tuple[tuple[str, str, str], ...]
    constants: tuple[tuple[str, str], ...]
    by_block: Mapping[str, tuple[tuple[str, str], ...]]
    feeds: Mapping[tuple[str, str], tuple[tuple[str, str], ...]] = field(repr=False)


def result_sheets() -> frozenset[str]:
    """Sheets no closure cell may lie on: results, reports, the state sheet and the retired families."""
    import report_census

    return frozenset(report_census.RESULT_SHEETS) | frozenset(report_census.REPORT_SHEETS) | {STATE_SHEET} | frozenset(
        report_census.CALCULATION_SHEETS)


def closure(view: FormulaView, *, forbidden: frozenset[str] | None = None) -> Closure:
    """Follow every formula the base blocks read, back to entry cells, locked literals and build constants.

    ``ClosureError`` when a closure cell lies on a forbidden sheet (outside the ``Mix`` and
    ``Rules`` ranges of ``Engine_State``), or a formula's precedents are not fixed.
    """
    forbidden = result_sheets() if forbidden is None else forbidden
    entries = entry_cells(view, [sheet for sheet in view.sheetnames if sheet not in forbidden])
    allowed = {address for _, address in block_cells(view, entries)['Mix']}
    constants = tuple(block_cells(view, entries)['Rules'])
    order: dict[tuple[str, str], None] = {}
    derived: set[tuple[str, str]] = set()
    locked: dict[tuple[str, str], str] = {}
    by_block: dict[str, tuple[tuple[str, str], ...]] = {}
    feeds: dict[tuple[str, str], tuple[tuple[str, str], ...]] = {}
    memo: dict[tuple[str, str], tuple[tuple[str, str], ...]] = {}

    def reach(start: tuple[str, str]) -> tuple[tuple[str, str], ...]:
        """The entry cells one cell depends on, in first-reached order, recording what it passes."""
        if start in memo:
            return memo[start]
        found: dict[tuple[str, str], None] = {}
        stack, seen = [start], set()
        while stack:
            cell = stack.pop()
            if cell in seen:
                continue
            seen.add(cell)
            sheet, address = cell
            if sheet in forbidden and not (sheet == STATE_SHEET and address in allowed):
                raise ClosureError(f'The base blocks read {sheet}!{address}, a cell on a result, report or state sheet.')
            if address in entries.get(sheet, ()):
                found[cell] = None
                order.setdefault(cell, None)
                continue
            if sheet == STATE_SHEET and STATE_SHEET not in view.sheetnames:
                value, formula = None, mix_cells()[address]
            else:
                value = view.cell(sheet, address)
                formula = value.formula
            if formula is None:
                locked[cell] = value.kind if value is not None else ''
                continue
            derived.add(cell)
            for item in reversed(references(formula, sheet, view)):
                stack.extend((item.sheet, address) for address in _cells(item))
        memo[start] = tuple(found)
        return memo[start]

    for block, cells in block_cells(view, entries).items():
        reached: dict[tuple[str, str], None] = {}
        for cell in cells:
            if block == 'Rules':
                continue
            feeds[cell] = reach(cell)
            reached.update(dict.fromkeys(feeds[cell]))
        by_block[block] = tuple(reached)
    return Closure(tuple(order), frozenset(derived), tuple((s, a, k) for (s, a), k in sorted(locked.items())),
                   constants, by_block, feeds)


def _cells(item: Area) -> list[str]:
    """The addresses of a referenced range; a whole row or column is refused, since it has no fixed size."""
    if item.size > 20_000:
        raise ClosureError(f'The base blocks read the whole range {item.sheet}!{item.min_col}:{item.max_col} '
                           f'rows {item.min_row}-{item.max_row}; name a fixed range.')
    return list(item.cells())


def inexact_entries(view: FormulaView, cells: Iterable[tuple[str, str]]) -> list[tuple[str, str, float]]:
    """Each entry cell whose literal needs more than 15 significant digits; expected none on a candidate."""
    found: list[tuple[str, str, float]] = []
    for sheet, address in cells:
        value = view.cell(sheet, address).value
        if isinstance(value, (int, float)) and not exact_at_fifteen_digits(value):
            found.append((sheet, address, float(value)))
    return found


class _Layout(dict[str, object]):
    """Cells by address that refuse a second value at one address, so two parts of the layout cannot overlap."""

    def __setitem__(self, address: str, value: object) -> None:
        """Place one cell; refuse an address already used."""
        if address in self:
            raise ValueError(f'{STATE_SHEET}!{address} is laid out twice.')
        super().__setitem__(address, value)


@dataclass(frozen=True)
class StateLayout:
    """Everything the candidate build writes on ``Engine_State``: cells by address and the names it defines."""

    cells: Mapping[str, object]
    names: Mapping[str, str]
    closure: Closure
    chunks: int
    segments: int


def _error(cell: tuple[str, str]) -> str:
    return f'ISERROR({ref(*cell, local=STATE_SHEET)})'


def _error_sources(entries: Sequence[tuple[str, str]]) -> str:
    return '&'.join(f'IF({_error(cell)}," {"!".join(cell)}","")' for cell in entries)


def input_error(block: tuple[str, str], entries: Sequence[tuple[str, str]], helper: str = '') -> str:
    """Name error cells even where Value2 coerces a spreadsheet error to a number."""
    label = '!'.join(block)
    if not entries or tuple(entries) == (block,):
        return f'IF({_error(block)},"{label}","")'
    faults = f'LEN({helper})>0' if helper else 'OR(' + ','.join(map(_error, entries)) + ')'
    return (f'IF({faults},"{label} fed by"&{helper or _error_sources(entries)},'
            f'IF({_error(block)},"{label} formula",""))')


def state_layout(view: FormulaView, *, version: str | None = None) -> StateLayout:
    """Lay out ``Engine_State`` for the workbook ``view`` reads.

    The first segment is the engine version; then one segment for each entry cell of the
    closure, in the generated order; then the cap check cell. Segment cells sit in column
    ``SEGMENT_COLUMN`` with the cell they show named in ``SEGMENT_SOURCE_COLUMN``.
    """
    found = closure(view)
    cells = _Layout()
    for name, address in CELLS.items():
        cells[f'A{address[1:]}'] = LABELS[name]
    cells[CELLS['Engine_Version']] = version or engine_version()
    cells[CELLS['Engine_InputsReady']] = '=' + INPUTS_READY
    cells[CELLS['Engine_CapCheck']] = '=' + cap_check_formula()
    cells[f'A{LIVE_ROW}'], cells[f'A{STORED_ROW}'] = 'Live context', 'Stored base context'
    cells[f'A{RULES_FIRST_ROW - 1}'] = 'Rules block'
    for offset, (label, value) in enumerate(RULES):
        cells[f'A{RULES_FIRST_ROW + offset}'], cells[f'B{RULES_FIRST_ROW + offset}'] = label, value
    cells[f'A{MIX_FIRST_ROW - 1}'] = 'Mix block'
    for address, formula in mix_cells().items():
        cells[address] = '=' + formula
    cells[f'A{CAP_FIRST_ROW - 1}'] = 'Input cap tests'
    for offset, (label, formula) in enumerate(cap_cells()):
        cells[f'A{CAP_FIRST_ROW + offset}'], cells[f'B{CAP_FIRST_ROW + offset}'] = label, '=' + formula
    # Evaluate errors before the macro reads the blocks or applies defaults to blank entries.
    cells['M1'] = 'Input diagnostics'
    diagnostics = []
    for index, (block, inputs) in enumerate(found.feeds.items(), 2):
        formula = input_error(block, inputs)
        if len(formula) > 500:
            helper = f'N{index}'
            cells[helper] = '=' + _error_sources(inputs)
            formula = input_error(block, inputs, helper)
        diagnostics.append(formula)
    # The reader consumes the jurisdiction selector and four locked rules separately.
    diagnostics.extend(input_error(block, ()) for block in (*found.constants, (PLAN_SHEET, 'B136')))
    diagnostics.extend(f'IF(B{CAP_FIRST_ROW + i},"InputAboveCap: {label} is above the cap.","")'
                       for i, (label, _) in enumerate(cap_cells()))
    for i, formula in enumerate(diagnostics, 2):
        cells[f'M{i}'] = '=' + formula
    sources = [(STATE_SHEET, CELLS['Engine_Version']), *found.entries, (STATE_SHEET, CELLS['Engine_CapCheck'])]
    cells[f'{SEGMENT_SOURCE_COLUMN}{SEGMENT_FIRST_ROW - 1}'] = 'Context cell'
    cells[f'{SEGMENT_COLUMN}{SEGMENT_FIRST_ROW - 1}'] = 'Segment'
    references_: list[str] = []
    for offset, (sheet, address) in enumerate(sources):
        row = SEGMENT_FIRST_ROW + offset
        cells[f'{SEGMENT_SOURCE_COLUMN}{row}'] = f'{sheet}!{address}'
        cells[f'{SEGMENT_COLUMN}{row}'] = '=' + segment_formula(ref(sheet, address, local=STATE_SHEET))
        references_.append(f'{SEGMENT_COLUMN}{row}')
    chunks = chunk_formulas(references_)
    if 1 + len(chunks) >= column_index(SEGMENT_SOURCE_COLUMN):
        raise ValueError(f'{len(chunks)} context chunks would reach the segment columns of {STATE_SHEET}.')
    for index, formula in enumerate(chunks):
        cells[f'{column_letter(2 + index)}{LIVE_ROW}'] = '=' + formula
    cells[CELLS['Engine_ChunkCount']] = len(chunks)
    cells[CELLS['Engine_BaseStatus']] = '=' + status_formula(len(chunks))
    cells[CELLS['Engine_Banner']] = '=' + banner_formula()
    last = column_letter(1 + len(chunks))
    names = {name: f'{STATE_SHEET}!{absolute(address)}' for name, address in CELLS.items()}
    names['Engine_InputErrors'] = f'{STATE_SHEET}!$M$2:$M${len(diagnostics) + 1}'
    names['Engine_LiveContext'] = f'{STATE_SHEET}!$B${LIVE_ROW}:${last}${LIVE_ROW}'
    names['Engine_BaseContext'] = f'{STATE_SHEET}!$B${STORED_ROW}:${last}${STORED_ROW}'
    names.update({f'Engine_In_{block}': area for block, area in block_areas().items()})
    return StateLayout(cells, names, found, len(chunks), len(sources))


def return_refusals() -> list[str]:
    """Generate what the reader says of a past return that is missing or wrong: the visible cell and the words of the workbook's check."""
    lines = ["' What is wrong with a past return, by scenario, return and the number ReturnGap gives.",
             "' Rule: a past return that is needed and missing is never estimated; the text says what to enter.",
             "' Source: doc:docs/model-methods.md#medicare-income-surcharges",
             'Private Function ReturnRefusal(ByVal scenario As Double, ByVal position As Long, ByVal gap As Long) As String',
             '    Dim reason As String', '    Select Case 4 * position + gap']
    for position, entry in enumerate(HISTORY, 1):
        for gap, kind in enumerate(('status', 'joint', 'magi', 'year'), 1):
            line = input_order.ROWS[error_row(entry, kind)]
            text = error_message(entry, kind, f' on {input_order.SHEET} row {line}')
            lines += [f'        Case {4 * position + gap}', f'            reason = "{line}: {text}."']
    return [*lines, '    End Select', f'    ReturnRefusal = "{input_order.SHEET}!" & Mid$("DEF", CLng(scenario), 1) & reason', 'End Function']


def age_place(name: str, row: int, what: str) -> list[str]:
    """Generate the function that names the cell where a person enters an age for the selected scenario."""
    columns, places = zip(*((column, input_order.ENTRIES[f'{column}{row}'][1:]) for column in 'DEF'), strict=True)
    if len(set(places)) != 1:
        raise ValueError(f'The ages of Inputs row {row} do not share one row of {input_order.SHEET}.')
    return [f"' The cell where a person enters {what} for the selected scenario.",
            "' Rule: the refusal names the cell on Plan Inputs that the person can change.",
            "' Source: record:inputs-that-v180-adds",
            f'Private Function {name}(ByVal scenario As Double) As String',
            f'    {name} = "{input_order.SHEET}!" & Mid$("{"".join(columns)}", CLng(scenario), 1) & "{places[0]}"',
            'End Function', '']


def reader_mapping() -> str:
    """Generate the product reader's Plan row membership and named block order."""
    rows = plan_rows()
    lines = ["' Generated by engine_context.reader_mapping. Keep the membership exact.",
             "' Whether the reader takes one row of the Plan block.",
             "' Rule: only the generated Plan rows are read, and no other row can change a result.",
             "' Source: record:written-rows-close-the-display-boundary",
             'Private Function PlanEntry(ByVal r As Long) As Boolean',
             '    Select Case r']
    for start in range(0, len(rows), 15):
        lines.extend(('        Case ' + ', '.join(map(str, rows[start:start + 15])),
                      '            PlanEntry = True'))
    lines.extend(('    End Select', 'End Function', '',
                  "' The rows a person may leave blank (input_order.OPTIONAL_BLANKS).",
                  "' Rule: these rows may be blank, and a blank there is never read as 0.",
                  "' Source: record:inputs-that-v180-adds",
                  'Private Function PlanBlank(ByVal r As Long) As Boolean',
                  '    Select Case r',
                  '        Case ' + ', '.join(map(str, input_order.OPTIONAL_BLANKS)),
                  '            PlanBlank = True',
                  '    End Select', 'End Function', '',
                  "' Keep unused spouse values out of the calculation.",
                  "' Rule: a Single plan has fixed values in the spouse rows and does not use what is typed there.",
                  "' Source: record:inputs-that-v180-adds",
                  'Private Sub ApplySingleDefaults(ByRef held As Variant)'))
    for row, value in SINGLE_DORMANT_INPUTS.items():
        lines.append(f'    held({row}, 1) = {value}#')
    for staged in input_order.STAGED:
        if staged.joint_only:
            lines.append(f'    held({staged.row}, 1) = ' + ('Empty' if staged.optional else f'{staged.carry}#'))
    lines.extend(('End Sub', '',
                  "' The formula that one expense cell of Inputs must hold.",
                  "' Check each link before using its resolved year or amount.",
                  "' Rule: each generated link to Plan Inputs is checked against the built workbook.",
                  "' Source: record:written-rows-close-the-display-boundary",
                  'Private Function ExpenseLink(ByVal r As Long, ByVal c As Long) As String',
                  '    Select Case 2 * r + c'))
    for r in range(1, 9):
        for c, col in enumerate('BC', 1):
            expression = input_order.relay(f'{col}{74 + r}').replace('"', '""')
            lines.extend((f'        Case {2 * r + c}', f'            ExpenseLink = "{expression}"'))
    lines.extend(('    End Select', 'End Function', '',
                  *age_place('StartAgePlace', input_order.START_AGE_ROW, 'the start age of required withdrawals'),
                  *age_place('ClaimAgePlace', input_order.CLAIM_AGE_ROW, 'the Social Security claim age'),
                  *return_refusals(), '',
                  "' Locate the editable source independently of the resolved input block.",
                  "' Rule: the expenses are read where the person types them, and a formula there is refused.",
                  "' Source: record:written-rows-close-the-display-boundary",
                  'Private Function ExpenseSource() As Range',
                  f'    Set ExpenseSource = ThisWorkbook.Worksheets("{input_order.SHEET}").Range('
                  f'"{input_order.ENTRIES["B75"]}:{input_order.ENTRIES["C82"]}")',
                  'End Function', '',
                  "' Read the six input blocks of the plan.",
                  "' All six ranges must refer to this workbook's own input cells.",
                  "' Rule: the six blocks are read in the registry's order.",
                  "' Source: record:written-rows-close-the-display-boundary",
                  'Private Sub ReadBaseAreas(ByRef jurisdiction As String)'))
    for label, area in block_areas().items():
        sheet, address = area.split('!')
        lines.append(f'    ReadBaseArea "{label}", "{sheet}", "{address}", jurisdiction')
    lines.extend(('End Sub', '',
                  "' Load each figure of the law sources (law_sources.FIGURES). Any other cell of the area stays blank.",
                  "' Rule: a law figure is a number or a blank, and anything else stops the calculation.",
                  "' Source: record:law-figures-of-the-source-blocks",
                  'Private Sub LoadSources(ByRef held As Variant)', '    Dim b As Long',
                  f'    b = EngineInputs_AddBlock("{SOURCES}", SOURCE_ROW_TOTAL, SOURCE_COLUMN_TOTAL)'))
    places = tuple(law_sources.FIGURES)
    for start in range(0, len(places), 20):
        lines.append(f'    LoadFigures b, held, "{" ".join(places[start:start + 20])}"')
    return '\n'.join([*lines, 'End Sub', ''])
