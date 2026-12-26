"""B19 product test. Force a 2029 review in memory after a complete Texas plan.

The workbook on disk never contains the hook. The only save is a macro-free
Calc snapshot. Inspect that snapshot in a new document with macros disabled.
"""
from collections import Counter, defaultdict
from difflib import SequenceMatcher
from hashlib import sha256
import math
from pathlib import Path
from typing import Any
from unittest.mock import patch
from zipfile import ZipFile

import base_population
import calc_binary
import candidate_layout
import engine_candidate
import engine_context
import engine_fixture
import engine_parity as parity
import engine_state_calc as calc
from input_order import ROWS
import market_transaction
from package_macro import verify_engine_candidate
import report_census
import review_seam
from risk_engine import annual, facts, ledger, ledger_view
from risk_engine.plan_inputs import load_plan_inputs
import saved_ledger
from vba_modules import ENGINE
from workbook_formulas import FormulaView

STOP = (2029, 'StepBudget', 13, True, 7)
BANNER = 'The plan needs review from 2029 (StepBudget). Later years are not shown.'
AREAS = ('?Engine_State!B2:B3', 'Engine_State!B6:B10', '?Engine_State!B101:B102')
# The FI target at Planning Metrics!B8 is withheld along with ledger-dependent reports.
GATE_DIGEST = 'c3f5813733829a488f197d7b7283f4035c1ff4c661866dd82051a3d1f5d90e35'
COUNTS = {'blank': 3797, 'zero': 1, 'chart': 630, 'banner': 16, 'line': 1}
# The market pages that take their text of state from Risk Results!B3, on sheets the census does not read otherwise.
PAGES = {'Risk_Trials!A3': "'Risk Results'!$B$3", 'Funding_Path_Data!A3': "'Risk Results'!$B$3",
         'Funding_Paths!A2': 'IF(Risk_Data!$Z$1="current",IF(Summary!$K$18="Future dollars","Future dollars","Today’s dollars")&" from Summary. '
                             'Each path keeps its own annual prices.",\'Risk Results\'!$B$3)'}
# The cells that show the banner: the first row of each sheet that has one, and the market texts of a plan that is not current.
BANNERS = {*(f'{name}!B1' for name in engine_candidate.SHOWN_BANNERS), 'Risk Results!B3', 'Risk_Settings!A43', *PAGES}
# What the first page of Summary says of the plan, by the reading: the changed entry, then the review.
RESULT_LINE = 'Summary!B4'
LINES = {'stale': 'Out of date. Choose Calculate plan.', 'review': f'Needs review from {STOP[0]}. Later years are not shown.'}
# One cell is withheld in part and is not among the blanks (cutover unit K9-3m): Risk_Settings!A44 shows the
# market input message whatever the base status, and withholds only the last run's message, which shows for a current batch alone. Its text is held here;
# test_cutover_phase_3m holds what it shows.
IN_PART = {'Risk_Settings!A44': 'IF(Engine_State!AL3<>"OK",Engine_State!AL3,'
                                'IF(Risk_Data!Z1="current",Risk_Data!Z9&"",""))'}


def expected(model: annual.AnnualModel) -> ledger_view.View:
    """Use the same coded review seam as the kernel parity controls."""
    with review_seam.forced_review(model, *STOP):
        try:
            model.run(model.baseline_returns, audit=True)
        except annual.YearNeedsReview as error:
            view = ledger_view.written_view(model, error.written, error)
            if view.rows != 2 or view.review != 7 or len(view.cells) != 60228:
                raise ValueError('Unexpected review prefix.')
            return view
    raise ValueError('Review was not reached.')


def injection() -> str:
    """Copy only insertions from the existing parity seam to the loaded document's Basic library."""
    original = parity.loader_sources()
    patched = review_seam.host_sources(original, {})
    lines = ['    Dim reviewCode As String']
    for name, count in (('EngineYear', 1), ('EngineWalk', 3)):
        before, after = original[name].splitlines(), patched[name].splitlines()
        edits = [item for item in SequenceMatcher(a=before, b=after, autojunk=False).get_opcodes()
                 if item[0] != 'equal']
        if len(edits) != count or any(op != 'insert' for op, *_ in edits):
            raise ValueError(f'Unexpected {name} review seam.')
        lines.append(f'    reviewCode = library.getByName("{name}")')
        for _, i, _, start, end in edits:
            extra = '\n'.join(after[start:end])
            lines.append('    calcBody = ' + calc_binary._literal(extra))
            if i == len(before):
                lines.append('    reviewCode = reviewCode & Chr$(10) & calcBody & Chr$(10)')
            else:
                anchor = before[i]
                if original[name].count(anchor) != 1:
                    raise ValueError(f'Ambiguous review hook at {anchor}')
                lines.extend((f'    nativeBody = "{anchor}"',
                              '    If UBound(Split(reviewCode, nativeBody)) <> 1 Then Err.Raise 20820, "B19", nativeBody',
                              '    reviewCode = Replace(reviewCode, nativeBody, calcBody & Chr$(10) & nativeBody)'))
        lines.append(f'    library.replaceByName("{name}", reviewCode)')
    return '\n'.join(lines)


# The input file stays untouched. Reopen only the macro-free snapshot and run no document code in it.
DRIVER = '''
Private Sub ArmReview()
    Dim request(0 To 4) As Variant
    request(0) = CLng(@YEAR@)
    request(1) = CLng(@RULE@)
    request(2) = CLng(@PIECE@)
    request(3) = @PASS@
    request(4) = CLng(@DETAIL@)
    CallEngine "EngineWalk", "EngineWalk_TestReview", request
End Sub

Private Sub ReopenReview()
    Dim options(0 To 2) As New com.sun.star.beans.PropertyValue
    options(0).Name = "Hidden"
    options(0).Value = True
    options(1).Name = "MacroExecutionMode"
    options(1).Value = 0
    options(2).Name = "ReadOnly"
    options(2).Value = True
    mDocument.setModified(False)
    mDocument.close(True)
    mDocument = StarDesktop.loadComponentFromURL(ConvertToURL(mFolder & "/review.xlsx"), "_blank", 0, options())
End Sub

Private Sub ReviewGates(ByRef words() As String)
    Dim title As String
    Dim sheet As Object
    Dim cell As Object
    Dim i As Long
    Dim f As Integer
    Dim valid As Boolean
    Dim values As Variant
    Dim firstRow As Variant
    title = Replace(words(3), "~", " ")
    sheet = mDocument.Sheets.getByName(title)
    f = FreeFile
    Open mFolder & "/" & words(1) & "-gates.txt" For Append As #f
    For i = 4 To UBound(words)
        cell = sheet.getCellRangeByName(words(i))
        If cell.getCellByPosition(0, 0).getType() <> 3 Then Err.Raise 20820, "B19", "Missing formula at " & title & words(i)
        If words(2) = "chart" Then
            valid = cell.getCellByPosition(0, 0).getError() <> 0 And cell.getCellByPosition(0, 0).getString() = "#N/A"
        Else
            If cell.getCellByPosition(0, 0).getError() <> 0 Then Err.Raise 20820, "B19", "Formula error at " & title & words(i)
            values = cell.getDataArray()
            firstRow = values(0)
            Select Case words(2)
                Case "blank"
                    valid = VarType(firstRow(0)) = 8 And Len(firstRow(0)) = 0
                Case "zero"
                    valid = VarType(firstRow(0)) = 5 And firstRow(0) = 0
                Case "banner"
                    If words(1) = "stale" Then
                        valid = firstRow(0) = "Results are out of date. Calculate."
                    Else
                        valid = firstRow(0) = "@BANNER@"
                    End If
                Case "line"
                    If words(1) = "stale" Then
                        valid = firstRow(0) = "@STALE@"
                    Else
                        valid = firstRow(0) = "@REVIEW@"
                    End If
                Case Else
                    valid = False
            End Select
        End If
        If Not valid Then Err.Raise 20820, "B19", "Expected " & words(2) & " at " & title & "!" & words(i)
        Print #f, words(2) & " " & title & "!" & words(i)
    Next i
    Close #f
End Sub
'''


def instrument(driver: str) -> str:
    """Add the seam and three driver commands, failing closed on installation drift."""
    provider = '    mProvider = mDocument.getScriptProvider()'
    capture = '        Case "capture"'
    if driver.count(provider) != 1 or driver.count(capture) != 1 or 'ArmReview' in driver:
        raise ValueError('Unexpected review driver.')
    year, rule, piece, convert, detail = STOP
    code = ledger.CODES['funding_detail.review_rule'].index(rule) + 1
    extra = DRIVER.replace('@BANNER@', BANNER).replace('@STALE@', LINES['stale']).replace('@REVIEW@', LINES['review'])
    for label, value in zip(('YEAR', 'RULE', 'PIECE', 'PASS', 'DETAIL'), (year, code, piece, convert, detail), strict=True):
        extra = extra.replace(f'@{label}@', str(value))
    driver = driver.replace(provider, injection() + '\n' + provider)
    return driver.replace(capture, '''        Case "arm"
            ArmReview
        Case "reopen"
            ReopenReview
        Case "gates"
            ReviewGates words
''' + capture) + extra


def install(profile: Path) -> None:
    """Install a private driver and the standard transport in the disposable profile."""
    original = parity.install_profile

    def adapted(path: Path, sources: dict[str, str]) -> None:
        """Intercept the profile driver only, leaving product source files alone."""
        original(path, {**sources, 'EngineStateDriver': instrument(sources['EngineStateDriver'])})

    with patch.object(parity, 'install_profile', adapted):
        calc_binary.install(profile, market=True)


def gates(book: Path) -> dict[str, str]:
    """Enumerate the guarded report formulas. Q2 alone keeps a numeric print-area sentinel."""
    found = {}
    part: set[str] = set()
    with FormulaView(book) as view:
        for sheet in (*report_census.REPORT_SHEETS, *report_census.INPUT_SHEETS, *candidate_layout.SHEETS):
            for addr, cell in view.sheet(sheet).items():
                text = cell.formula or ''
                key = f'{sheet}!{addr}'
                if key in IN_PART:
                    if text != IN_PART[key]:
                        raise ValueError(f'Unexpected partly withheld formula at {key}')
                    part.add(key)
                    continue
                if text == 'Engine_Banner':
                    found[key] = 'banner'
                elif key == RESULT_LINE and text == engine_context.result_formula():
                    found[key] = 'line'
                elif text.startswith('IF(Engine_BaseStatus="current",'):
                    if text.endswith(',"")'):
                        found[key] = 'blank'
                    elif text.endswith(',NA())'):
                        found[key] = 'chart'
                    elif text.endswith(',Engine_Banner)'):
                        found[key] = 'banner'
                    elif key == 'Report_Data!Q2' and text.endswith(',0)'):
                        found[key] = 'zero'
                    else:
                        raise ValueError(f'Unexpected review fallback at {key}')
        for key, want in PAGES.items():
            sheet, _, addr = key.partition('!')
            if (cell := view.sheet(sheet).get(addr)) is None or cell.formula != want:
                raise ValueError(f'Unexpected text of state at {key}')
            found[key] = 'banner'
    digest = sha256(''.join(f'{key} {kind}\n' for key, kind in sorted(found.items())).encode()).hexdigest()
    if (digest != GATE_DIGEST or Counter(found.values()) != COUNTS or part != set(IN_PART)
            or {k for k, v in found.items() if v == 'banner'} != BANNERS):
        raise ValueError(f'Review census changed: {Counter(found.values())}')
    return found


def withheld(lines: list[str], cells: dict[str, str]) -> dict[str, int]:
    """Require an observation for every withheld address, without omissions or duplicates."""
    if Counter(lines) != Counter(f'{kind} {key}' for key, kind in cells.items()):
        raise ValueError('Incomplete review withholding receipt.')
    return dict(Counter(cells.values()))


def saved_change(want: Any, got: Any) -> bool:
    """Record numeric reserialization separately. Reject a type change, lost zero or larger drift."""
    if saved_ledger.same(want, got):
        return False
    if (type(want) in (int, float) and type(got) in (int, float) and want and got
            and math.isclose(want, got, rel_tol=5e-15)):
        return True
    raise ValueError(f'Persisted value changed: {want!r} to {got!r}')


def commands(cells: dict[str, str]) -> list[str]:
    """Prime all years, interrupt decision three, read before serialization, then close and reopen."""
    grouped: dict[tuple[str, str], list[str]] = defaultdict(list)
    for key, kind in cells.items():
        sheet, address = key.split('!')
        grouped[sheet.replace(' ', '~'), kind].append(address)
    steps = ['call CalculatePlan', ' '.join(('capture', 'prior', *AREAS)),
             'reports Conversion_Detail 5 59 1 22 prior-conversion.txt',
             f'plan 4 {ROWS[53]} n ' + engine_fixture.encode(93), 'status edited']
    for (sheet, kind), addresses in grouped.items():
        for start in range(0, len(addresses), 48):
            steps.append(' '.join(('gates', 'stale', kind, sheet, *addresses[start:start + 48])))
    steps.extend((f'plan 4 {ROWS[53]} n ' + engine_fixture.encode(95), 'status restored', 'arm', 'call CalculatePlan'))
    for tag in ('live', 'reopened'):
        if tag == 'reopened':
            steps.extend(('save review.xlsx', 'reopen'))
        steps.append(' '.join(('capture', tag, *AREAS)))
        steps.extend(f'reports {sheet} 5 130 1 {len(columns)} {tag}-{sheet}.txt'
                     for sheet, columns in candidate_layout.headers().items())
        steps.append(f'reports Conversion_Detail 5 59 1 22 {tag}-conversion.txt')
        for (sheet, kind), addresses in grouped.items():
            for start in range(0, len(addresses), 48):
                steps.append(' '.join(('gates', tag, kind, sheet, *addresses[start:start + 48])))
    return steps


def read_state(folder: Path, tag: str) -> str:
    """Read current versus review state, precise posted shape, banner and comparison state."""
    flags, observed = market_transaction.parse((folder / f'{tag}.txt').read_text('ascii').splitlines(), AREAS)
    if tag == 'prior':
        want = {'B2': 'current', 'B8': 61., 'B9': 35., 'B10': 95., 'B101': 'current'}
    else:
        want = {'B2': 'review', 'B3': BANNER, 'B6': 2029., 'B7': 'StepBudget', 'B8': 3., 'B9': 35., 'B10': 37.,
                'B101': 'stale', 'B102': BANNER}
    if observed != {('Engine_State', key): value for key, value in want.items()}:
        raise ValueError(f'{tag} unexpected review state: {observed}')
    return flags


def check_ledgers(folder: Path, view: ledger_view.View, comparison: base_population.Comparison) -> dict[str, Any]:
    """Compare live values exactly and separately identify Calc numeric save changes on reopen."""
    checked = 0
    changes = []
    tables = dict(candidate_layout.headers())
    keys = {sheet: [(sheet, row, col) for row in range(5, 131) for col, _ in cols]
            for sheet, cols in tables.items()}
    keys['conversion'] = [('Conversion Detail', row, col) for row in range(5, 60) for col in 'ABCDEFGHIJKLMNOPQRSTUV']
    grid = {key: comparison[key[0], key[2] + str(key[1])] for key in keys['conversion']}
    base_population.rectangle(folder / 'prior-conversion.txt', keys['conversion'], grid)
    for sheet, places in keys.items():
        values = grid if sheet == 'conversion' else view.cells
        base_population.rectangle(folder / f'live-{sheet}.txt', places, values)
        tokens = (folder / f'reopened-{sheet}.txt').read_text('ascii').splitlines()
        for key, token in zip(places, tokens, strict=True):
            want = values[key]
            got = engine_fixture.decode_cell(token)
            if saved_change(want, got):
                label = f'{key[0]}!{key[2]}{key[1]}'
                changes.append({'cell': label, 'before': float(want).hex(), 'after': float(got).hex()})
            checked += 1
    if checked != 60228 + 1210:
        raise ValueError(f'Wrong review population: {checked}')
    return {'base_cells_per_read': len(view.cells), 'comparison_cells_per_read': len(grid),
            'review_row': view.review, 'blank_base_cells': sum(x is None for x in view.cells.values()),
            'save_changes': changes}


def run(book: Path, folder: Path) -> dict[str, Any]:
    """Require a full current plan, forced review and macro-free reopen in a fresh evidence directory."""
    folder.mkdir(parents=True, exist_ok=True)
    if any(folder.iterdir()):
        raise ValueError('Use an empty review evidence directory.')
    original = sha256(book.read_bytes()).hexdigest()
    review_seam.assert_unarmed({module.name: module.path.read_text('ascii') for module in ENGINE})
    verify_engine_candidate(book)
    inputs = load_plan_inputs(book)
    view = expected(annual.AnnualModel.from_facts(inputs, facts.plan_facts(inputs)))
    comparison = base_population.comparison_for(inputs)
    cells = gates(book)
    profile, capture = folder / 'profile', folder / 'capture'
    created = parity.create_profile(profile)
    if created.status != 'done':
        raise ValueError(created)
    install(profile)
    result = calc.run_commands(profile, book, capture, commands(cells), limit=1000)
    if sha256(book.read_bytes()).hexdigest() != original or sha256((capture / book.name).read_bytes()).hexdigest() != original:
        raise ValueError('The original or copied macro workbook changed.')
    if (result.outcome.status != 'done' or len(result.results) != 5
            or not result.results[0].startswith('call CalculatePlan -> done|')
            or list(result.results[1:3]) != ['status edited stale', 'status restored current']
            or not result.results[3].startswith('call CalculatePlan -> review|The plan needs review.')
            or 'The comparison was not run.' not in result.results[3]
            or result.results[4] != 'save review.xlsx -> automatic calculation True'):
        raise ValueError(result)
    snapshot = capture / 'review.xlsx'
    with ZipFile(snapshot) as package:
        if any('vbaproject' in item.lower() for item in package.namelist()):
            raise ValueError('The review snapshot includes macros.')
    flags = read_state(capture, 'prior')
    counts = {'stale': withheld((capture / 'stale-gates.txt').read_text('ascii').splitlines(), cells)}
    for tag in ('live', 'reopened'):
        if flags != read_state(capture, tag):
            raise ValueError(f'Changed protection after {tag} review.')
        lines = (capture / f'{tag}-gates.txt').read_text('ascii').splitlines()
        counts[tag] = withheld(lines, cells)
    return {'forced': True, 'gates_sha256': GATE_DIGEST, 'year': STOP[0], 'rule': STOP[1], 'piece': STOP[2], 'convert': STOP[3], 'detail': STOP[4],
            'posted': view.rows, 'withheld': counts, 'protection': flags, 'candidate': original,
            'snapshot': sha256(snapshot.read_bytes()).hexdigest(), 'seconds': result.outcome.seconds,
            'outcomes': list(result.results), **check_ledgers(capture, view, comparison)}
