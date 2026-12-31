"""Four K6 product faults in the in-memory VBA library of a disposable Calc document."""

from __future__ import annotations

from dataclasses import replace
from hashlib import sha256
from pathlib import Path
import re
from typing import Sequence
from unittest.mock import patch

import base_population
import calc_binary
import engine_fixture as fixture
import engine_parity as parity
import engine_state_calc as calc
import market_transaction as market

CHECKS = ('subnormal-ledger-value-is-refused', 'input-changes-during-run', 'written-result-must-show-current',
          'ledger-negative-zero-written-as-zero')
TAGS = ('before', 'tiny', 'edit', 'blocked', 'zero', 'recovery')
BALANCES = (15000, 15001, 15003, 15004, 15005, 15000)
STATE = 'Engine_State'
ENTRY = ('Plan Inputs', 'D28')
TARGET = ('Projection', 'BR6')
AREAS = ('Plan Inputs!D28', '?Engine_State!B2', '?Report_Data!Q2', '?Engine_State!B101',
         '?Engine_State!B13:I13', 'Engine_State!B14:I14', 'Engine_State!B6:B10',
         'Engine_State!B105:J105', 'Conversion Detail!A5:V59',
         *(f'{sheet}!A5:{cols[-1][0]}130' for sheet, cols in market.candidate_layout.headers().items()))

# The changed investment balance ensures the normal "already current" shortcut cannot
# suppress publication. BR6 is numeric +0 for this household before either mutation.
NUMBER = '''    Select Case ThisWorkbook.Worksheets("Plan Inputs").Range("D28").Value2
        Case 15001, 15005
            If kinds(6, 70) <> ENGINE_CELL_NUMBER Or grid(6, 70) <> 0 Then Refuse "Unexpected BR6"
            If ThisWorkbook.Worksheets("Plan Inputs").Range("D28").Value2 = 15001 Then
                grid(6, 70) = 1#
                For k = 1 To 1023
                    grid(6, 70) = grid(6, 70) / 2#
                Next k
                ReportBits grid(6, 70), words
                If words.highPart <> 524288 Or words.lowPart <> 0 Then Refuse "Missing subnormal fault"
            Else
                grid(6, 70) = -grid(6, 70)
                ReportBits grid(6, 70), words
                If words.highPart >= 0 Or words.lowPart <> 0 Then Refuse "Missing negative zero fault"
            End If
    End Select'''
EDIT = '''                If ThisWorkbook.Worksheets("Plan Inputs").Range("D28").Value2 = 15002 Then
                    ThisWorkbook.Worksheets("Plan Inputs").Range("D28").Value2 = 15003#
                End If'''
BOUNDARY = '''    If mBaseWrite Then
        Select Case ThisWorkbook.Worksheets("Plan Inputs").Range("D28").Value2
            Case 15001, 15002, 15003
                Refuse "A precommit refusal reached the write boundary"
        End Select
    End If'''
PATCHES = (
    ('EngineWriter', '    EngineLedger_Base grid(), kinds()', NUMBER, True),
    ('EngineWriter', '    PrepareSheets', BOUNDARY, False),
    ('EngineRunner', '                reportNote = EngineWriter_BaseBlocks(ledgers)', EDIT, True),
)
CONTROLS = '''        Case "blockstatus", "restorestatus"
            Dim statusSheet As Object
            Dim statusCell As Object
            statusSheet = mDocument.Sheets.getByName("Engine_State")
            statusCell = statusSheet.getCellRangeByName("B2")
            Dim protectedState As Boolean
            protectedState = statusSheet.isProtected()
            If protectedState Then statusSheet.unprotect("")
            If words(0) = "blockstatus" Then
                mFaultStatus = statusCell.getFormula()
                If Left(mFaultStatus, 1) <> "=" Then Err.Raise 20820, "Calc", "Missing original status"
                statusCell.setFormula("=""stale""")
            Else
                statusCell.setFormula(mFaultStatus)
                If statusCell.getFormula() <> mFaultStatus Then Err.Raise 20820, "Calc", "Status not restored"
            End If
            If protectedState Then statusSheet.protect("")
            mDocument.calculateAll()
        Case "capture"
            Dim areaIndex As Long
            For areaIndex = 2 To UBound(words)
                words(areaIndex) = Replace(words(areaIndex), "Conversion_Detail!", "Conversion Detail!")
                words(areaIndex) = Replace(words(areaIndex), "Plan_Inputs!", "Plan Inputs!")
            Next areaIndex'''


def instrument(driver: str) -> str:
    """Add measured input and grid perturbations after the ordinary report bridge."""
    anchor = '    mProvider = mDocument.getScriptProvider()'
    capture = '        Case "capture"'
    installed = '    library.replaceByName("EngineWriter", writer)'
    if (driver.count(anchor) != 1 or driver.count(capture) != 1 or driver.count(installed) != 1
            or driver.index(installed) > driver.index(anchor) or 'mFaultStatus' in driver):
        raise ValueError('Expected one installed Calc product bridge.')
    patches = []
    for module, marker, body, after in PATCHES:
        source = (Path(__file__).resolve().parents[1] / f'tools/vba/engine/{module}.bas').read_text('ascii')
        if source.count(marker) != 1:
            raise ValueError(f'Unexpected fault site in {module}.')
        replacement = (marker + '\n' + body) if after else (body + '\n' + marker)
        patches.append(f'''    writer = library.getByName("{module}")
    nativeBody = {calc_binary._literal(marker)}
    If UBound(Split(writer, nativeBody)) <> 1 Then Err.Raise 20820, "Calc", "Missing fault hook in {module}"
    calcBody = {calc_binary._literal(replacement)}
    library.replaceByName("{module}", Replace(writer, nativeBody, calcBody))
''')
    return (driver.replace('Option Explicit', 'Option Explicit\nPrivate mFaultStatus As String', 1)
            .replace(capture, CONTROLS).replace(anchor, ''.join(patches) + anchor))


def install(profile: Path) -> None:
    """Keep all shared code unchanged and isolate the injected source in this one profile."""
    original = parity.install_profile

    def extended(path: Path, sources: dict[str, str]) -> None:
        original(path, {**sources, 'EngineStateDriver': instrument(sources['EngineStateDriver'])})

    with patch.object(parity, 'install_profile', extended):
        calc_binary.install(profile, market=True)


def commands() -> list[str]:
    """Capture the live caches immediately after each product action."""
    result = []
    for tag, balance in zip(TAGS, BALANCES, strict=True):
        if tag == 'zero':
            result.append('restorestatus')
        if tag != 'before':
            entered = 15002 if tag == 'edit' else balance
            result.append(f'plan 4 {market.input_order.ROWS[25]} n {fixture.encode(float(entered))}')
        if tag == 'blocked':
            result.append('blockstatus')
        result.extend(('call CalculatePlan', ' '.join(('capture', tag, *(s.replace(' ', '_') for s in AREAS)))))
    return result


def check_outcomes(lines: Sequence[str]) -> None:
    """Demand the actual product reason and a precise negative-zero disclosure."""
    faults = {'tiny': ('Subnormal result at Projection!BR6',),
              'edit': ('The inputs changed during the run. Calculate again.',),
              'blocked': ('the prior results were restored.', "The written results did not pass the workbook's own check.")}
    for tag, line in zip(TAGS, lines, strict=True):
        outcome = 'failed' if tag in faults else 'done'
        if (not line.startswith(f'call CalculatePlan -> {outcome}|') or any(p not in line for p in faults.get(tag, ()))
                or tag == 'tiny' and not re.search(r'Subnormal result at Projection!BR6\b', line)
                or any(p in line for p in ('could not be restored', 'Could not refresh', 'could not be marked'))):
            raise ValueError(f'{tag}: unexpected outcome: {line}')
        base_population.check_zero_notice(line, [('Projection', 6, 'BR')] if tag == 'zero' else [])


def unchanged(tag: str, prior: market.Cells, actual: market.Cells) -> None:
    """Allow only the input edit and its live formula consequences after a refusal."""
    changing = {ENTRY, (STATE, 'B2'), (STATE, 'B101'), ('Report_Data', 'Q2')}
    changing.update((STATE, col + '13') for col in 'BCDEFGHI')
    market.identical(tag, {k: v for k, v in prior.items() if k not in changing},
                     {k: v for k, v in actual.items() if k not in changing})


def verify(inputs: market.PlanInputs, folder: Path) -> None:
    """Check all seven published ledgers, comparison and saved identities, including blank tails."""
    prior: market.Cells = {}
    flags = ''
    for tag, balance in zip(TAGS, BALANCES, strict=True):
        protection, cells = market.parse((folder / (tag + '.txt')).read_text('ascii').splitlines(), AREAS)
        if tag == 'before':
            flags, prior = protection, cells
        if protection != flags or cells.get(ENTRY) != balance:
            raise ValueError(f'{tag}: wrong investment balance or protection change.')
        failure = tag in ('tiny', 'edit', 'blocked')
        status = 'stale' if failure else 'current'
        if (cells.get((STATE, 'B2')) != status or cells.get((STATE, 'B101')) != status
                or cells.get(('Report_Data', 'Q2')) != (0. if failure else 2.)):
            raise ValueError(f'{tag}: incorrect plan or comparison status.')
        live = [cells[STATE, c + '13'] for c in 'BCDEFGHI']
        stored = [cells[STATE, c + '14'] for c in 'BCDEFGHI']
        if (live == stored) == failure or not all(isinstance(v, str) and v for v in live + stored):
            raise ValueError(f'{tag}: invalid base context.')
        if failure:
            unchanged(tag, prior, cells)
            continue
        plan = replace(inputs, values={**inputs.values, 25: balance})
        expected = market.base_cells(plan, cells)
        for key in (('Engine_State', 'AL3'), ('Risk_Settings', 'B29')):
            del expected[key]
        expected.update({key: v for key, v in base_population.comparison_for(plan).items() if v is not None})
        expected.update({ENTRY: float(balance), (STATE, 'B101'): 'current'})
        for col in 'BCDEFGHIJ':
            expected[STATE, col + '105'] = (cells[STATE, col + '14'] if col != 'H'
                                             else ''.join(f'vn{n:.14E}|' for n in (0., 0., 250000.)))
        market.identical(tag, expected, cells)
        if fixture.bits(cells[TARGET]) != 0:
            raise ValueError(f'{tag}: expected positive zero at Projection!BR6.')
        if tag == 'recovery':
            market.identical(tag, prior, cells)


def run(book: Path, folder: Path) -> tuple[str, ...]:
    """Use only a new external folder and return the check identifiers after all six actions pass."""
    if folder.exists() or fixture.in_repository(folder):
        raise ValueError('Expected an unused product fault evidence directory outside the checkout.')
    before = sha256(book.read_bytes()).digest()
    folder.mkdir(parents=True)
    plan, profile, captured = folder / 'plan.xlsm', folder / 'profile', folder / 'captured'
    inputs = market.plan_copy(book, plan)
    if inputs.values[25] != 15000 or market.input_order.ENTRIES['D25'] != ENTRY[1]:
        raise ValueError('The example brokerage entry moved or changed.')
    created = parity.create_profile(profile)
    if created.status != 'done':
        raise ValueError(created)
    install(profile)
    result = calc.run_commands(profile, plan, captured, commands(), limit=1200)
    if before != sha256(book.read_bytes()).digest() or result.outcome.status != 'done':
        raise ValueError(result)
    check_outcomes(result.results)
    verify(inputs, captured)
    print(f'{len(CHECKS)} product faults, six live publications or refusals in {result.outcome.seconds:.1f}s.', CHECKS)
    return CHECKS
