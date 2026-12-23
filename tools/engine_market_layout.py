"""Bind the product reader to the market controls and capture ranges already authored in the workbook."""

from __future__ import annotations

from collections.abc import Iterable

from risk_engine.market_layout import trial
from risk_engine.market_layout import funding_paths as funding
import native_results as results
import report_census
from risk_engine.plan_inputs import RISK_RUN_ROWS
from risk_engine.scenario import RISK_CONTROL_ROWS, RISK_RETURN_BASIS_ROW, RISK_STRESS_ROWS
import state_catalog
from workbook_formulas import FormulaView, area, references

SETTING_ROWS = (*RISK_CONTROL_ROWS, RISK_RETURN_BASIS_ROW, *RISK_RUN_ROWS, *RISK_STRESS_ROWS)
OUTPUTS = {
    'Trials': f'{trial.SHEET}!$B${trial.FIRST}:${trial.SIGNATURE}${trial.LAST}',
    'IDs': f'{trial.SHEET}!$A${trial.FIRST}:$A${trial.LAST}',
    'Header': f'{results.SHEET}!$Z$6:$Z$7',
    'Details': f'{results.SHEET}!$Z$9:$Z$14',
    'Paths': f'{funding.DATA_SHEET}!$B${funding.FIRST_ROW}:${funding.SIGNATURE}${funding.LAST_ROW}',
    'PathIDs': f'{funding.DATA_SHEET}!$A${funding.FIRST_ROW}:$A${funding.LAST_ROW}',
}
CONTROLS = {'Engine_LiveMarketContext': trial.CONTEXT, 'Engine_MarketStatus': f'{results.SHEET}!$Z$1',
            'Engine_MarketReady': trial.READY}
# The market identity block: the typed assumption record, the readiness checks, the stress end age
# and the correlation and return parameters the checks read. The release draft authors it on DRAFT.
# The build moves it to HOME at the same addresses (cutover unit K9-3m).
HOME = trial.CONTEXT.split('!')[0]
DRAFT = results.CONTEXT.split('!')[0]
BLOCK = ('BA1:BD725', 'AK3:AL6', 'F3', 'AO6:AY22')
# What a block formula may read.
BLOCK_SOURCES = ('Inputs', 'Plan Inputs', 'Tax_Tables', 'Asset_Allocation', 'Risk_Settings')
# The draft's stress end age reads the path code entered at Risk_Trials!B3, which the build removes
# with the trial model. At the code's only value left, 0, the term is 0.
PATH_CODE_TERM = 'IF(Risk_Trials!$B$3=2203,100,IF(OR(Risk_Trials!$B$3=2204,Risk_Trials!$B$3=2205),105,0))'
# The trial model's copies of the state and the household profile, which only the draft's AL4 compares.
TRIAL_COPIES = (',EXACT(Inputs!$B$136,Trial_Inputs!$B$136)', ',EXACT(Inputs!$B$137,Trial_Inputs!$B$137)')
# The readiness message as a formula on another sheet names it: relative, as the release wrote it.
READY = trial.READY.replace('$', '')
# The cells whose text the build inherits from the draft, where the draft names the block's old home,
# and the two tokens the build re-points in them (``repoint``).
INHERITED = {results.SHEET: ('Z5', 'AB2', 'BB20')}
# The row of each capture sheet that held the trial model's templates. The build clears it.
TEMPLATE_ROW = 7
TEMPLATES = {trial.SHEET: ('RiskTrialCurrent', 'A3:B3'), funding.DATA_SHEET: ('RiskPathCurrent', None)}
MOVED = {results.CONTEXT: trial.CONTEXT, f'{DRAFT}!AL3': READY}


def repoint(text: str) -> str:
    """Read the assumption record and the readiness message at their new home in an inherited formula."""
    for old, new in MOVED.items():
        text = text.replace(old, new)
    return text


def block_addresses() -> list[str]:
    """Every address of the market identity block, range by range and row by row."""
    return [address for part in BLOCK for address in area(part, HOME).cells()]


def home_cells(view: FormulaView) -> dict[str, object]:
    """The block as the build writes it on HOME: each draft formula and caption, text unchanged.

    Two formulas differ from the draft's: AL4 loses its two comparisons with the trial model's
    copies of the state and the household profile, and F3 its term for the entered path code.
    A block formula that reads anything but an input sheet or the block itself is refused.
    """
    draft = view.sheet(DRAFT)
    block = set(block_addresses())
    cells: dict[str, object] = {}
    for address in block_addresses():
        cell = draft.get(address)
        if cell is None or (cell.formula is None and cell.value in (None, '')):
            continue
        if cell.formula is None:
            if isinstance(cell.value, str) and cell.value.startswith('='):
                raise ValueError(f'{DRAFT}!{address} holds a caption that would be written as a formula.')
            cells[address] = cell.value
            continue
        text = cell.formula
        if address == 'AL4':
            if any(text.count(copy) != 1 for copy in TRIAL_COPIES):
                raise ValueError(f'Unexpected trial identity checks at {DRAFT}!AL4.')
            for copy in TRIAL_COPIES:
                text = text.replace(copy, '')
        if address == 'F3':
            if text.count(PATH_CODE_TERM) != 1:
                raise ValueError(f'Unexpected stress end age at {DRAFT}!F3.')
            text = text.replace(PATH_CODE_TERM, '0')
        if f'{DRAFT}!' in text:
            raise ValueError(f'{DRAFT}!{address} names {DRAFT} in its own formula and would still read it after the move.')
        for item in references(text, DRAFT, view):
            inside = item.sheet == DRAFT and item.size <= len(block) and block.issuperset(item.cells())
            if not inside and item.sheet not in BLOCK_SOURCES:
                raise ValueError(f'{DRAFT}!{address} reads {item.sheet} outside the market identity block.')
        cells[address] = '=' + text
    return cells


def old_readers(view: FormulaView, *, skip: Iterable[str] = ()) -> list[str]:
    """Each formula or name outside the trial model that reads the block on DRAFT, as ``Sheet!A1``.

    The trial model is ``report_census.TRIAL_MODEL``, DRAFT included; ``skip`` adds sheets the
    caller drops. A sheet whose part never names DRAFT is not opened, and the template row the
    build clears is not read.
    """
    block = [area(part, DRAFT) for part in BLOCK]

    def reads(text: str, owner: str) -> bool:
        """Whether a formula text names a cell of the block on DRAFT."""
        return f'{DRAFT}!' in text and any(
            item.sheet == DRAFT and item.min_col <= part.max_col and part.min_col <= item.max_col
            and item.min_row <= part.max_row and part.min_row <= item.max_row
            for item in references(text, owner, view) for part in block)

    found = []
    for sheet in view.sheetnames:
        if sheet in report_census.TRIAL_MODEL or sheet in skip:
            continue
        if DRAFT.encode() not in view.archive.read(view.parts[sheet]):
            continue
        found.extend(f'{sheet}!{address}' for address, cell in view.sheet(sheet).items()
                     if cell.formula and reads(cell.formula, sheet)
                     and not (sheet in TEMPLATES and address.lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ') == str(TEMPLATE_ROW)))
    found.extend(name for name, text in view.names.items() if reads(text, view.sheetnames[0]))
    found.extend(f'{owner}!{name}' for (owner, name), text in view.local_names.items()
                 if owner not in report_census.TRIAL_MODEL and reads(text, owner))
    return found


def check_live_key(view: FormulaView, home: str = HOME) -> None:
    """Trace BB3 through the segment columns to every risk setting without following the trial model."""
    found: set[str] = set()
    pending = {'BB3'}
    visited = set()
    while pending:
        address = pending.pop()
        visited.add(address)
        formula = view.cell(home, address).formula
        if not formula:
            raise ValueError(f'Missing market assumption formula at {address}.')
        for item in references(formula, home, view):
            if item.size > 20000:
                raise ValueError('Unbounded market context reference.')
            if item.sheet == home:
                pending.update(set(item.cells()) - visited)
            elif item.sheet == 'Risk_Settings':
                found.update(item.cells())
    if found != {f'B{r}' for r in SETTING_ROWS}:
        raise ValueError(f'{trial.CONTEXT} must include every market setting.')


def names(view: FormulaView, *, home: str = HOME) -> dict[str, str]:
    """Add direct workbook names after checking the release layout and inherited sheet-local names.

    ``home`` is the sheet that holds the block in ``view``: HOME in a built workbook, DRAFT in the
    release draft the build reads.
    """
    for key, local in [('Trials', 'RiskTrialResults'), ('IDs', 'RiskTrialIDs'),
                       ('Paths', 'RiskPathResults'), ('PathIDs', 'RiskPathTrials')]:
        if view.local_names.get((trial.SHEET, local), '').replace("'", '') != OUTPUTS[key]:
            raise ValueError(f'Unexpected market layout for {local}.')
    if view.cell(results.SHEET, 'Z2').value != state_catalog.NATIVE_SCHEMA:
        raise ValueError('Unexpected market schema.')
    for target in CONTROLS.values():
        sheet, address = target.split('!')
        if not view.cell(home if sheet == HOME else sheet, address).is_formula:
            raise ValueError(f'Missing market formula at {target}.')
    check_live_key(view, home)
    return {**{'Engine_Out_Market' + k: v for k, v in OUTPUTS.items()}, **CONTROLS,
            'Engine_MarketContext': f'{results.SHEET}!$Z$8'}


def reader_mapping() -> str:
    """Generate direct reference checks and the input order from the same layout."""
    lines = ["' Generated by engine_market_layout.reader_mapping. The Writer alone owns the stored key.",
             'Public Function EngineSheetRead_MarketArea(ByVal areaLabel As String) As Range',
             '    Select Case areaLabel']
    outputs = {'Engine_Out_Market' + k: v for k, v in OUTPUTS.items()}
    for key, target in (outputs | CONTROLS).items():
        sheet, address = target.split('!')
        lines.extend([f'        Case "{key}"',
                      f'            Set EngineSheetRead_MarketArea = EngineSheetRead_DirectArea(areaLabel, "{sheet}", "{address}")'])
    lines.extend(['        Case Else', '            Refuse "Unknown market area."', '    End Select', 'End Function', '',
                  "' Reject a missing or moved output area before the first path.",
                  'Private Sub CheckMarketTargets()', '    Dim area As Range'])
    lines.extend(f'    Set area = EngineSheetRead_MarketArea("{label}")' for label in outputs)
    lines.extend(['End Sub', '', "' Row numbers in typed Market block order.",
                  'Private Function MarketRows() As Variant',
                  '    MarketRows = Array(' + ', '.join(map(str, SETTING_ROWS)) + ')', 'End Function'])
    return '\n'.join(lines)
