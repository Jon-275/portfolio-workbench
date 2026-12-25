"""B7b in the product runner. Stages 1 and 101 stop only after a successful read, before a write."""

from __future__ import annotations

from pathlib import Path
from typing import Sequence
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree
from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple

import calc_binary
import engine_parity as parity
import engine_state_calc as calc
import input_order
from reader_refusal_census_cases import INVALID, MARKET, PLAN, PROBES, RISK, VALID, Probe
from workbook_formulas import FormulaView
from xlsx_values import X, sheet_parts

READ = {'base': 'Injected fault: the run stopped after reading the inputs.',
        'market': 'Injected fault after reading market inputs.'}


def logical_copy(source: Path, target: Path) -> None:
    """UNO setValue would coerce True to 1. Open a disposable file with the real logical literal first."""
    if PROBES[0].edits != {'B5': True} or PROBES[0].sheet != RISK:
        raise ValueError('Expected the logical market probe first.')
    with ZipFile(source) as before, ZipFile(target, 'x') as after:
        part = sheet_parts(before)[RISK]
        for member in before.infolist():
            data = before.read(member)
            if member.filename == part:
                root = etree.fromstring(data)
                cell, = root.findall(f'.//{X}c[@r="B5"]')
                if cell.find(X + 'f') is not None:
                    raise ValueError('Expected a literal at Risk_Settings!B5.')
                cell.set('t', 'b')
                cell.find(X + 'v').text = '1'
                data = etree.tostring(root, encoding='UTF-8', xml_declaration=True)
            after.writestr(member, data)


def instrument(driver: str) -> str:
    """Keep all production checks. Add post-run reads and verify each actual edit in the disposable workbook."""
    anchor = '    Select Case words(0)'
    if driver.count(anchor) != 1 or driver.count('    mDocument.calculateAll()') != 2:
        raise ValueError('State driver commands changed.')
    # Avoid a global calculation between every cell of a multi-cell edit. The real runner
    # refreshes all its dependencies on entry and on exit, before the proof below.
    driver = driver.replace('    mDocument.calculateAll()', '')
    # The protected overflow sentinel accepts a number through UNO but refuses
    # both range clear and empty text. Restore only the temporary copy between runs.
    clear = 'cell.clearContents(1 + 2 + 4 + 16)'
    if driver.count(clear) != 1:
        raise ValueError('State driver clear command changed.')
    driver = driver.replace(clear, '''Dim sheet As Object
            Dim wasProtected As Boolean
            sheet = mDocument.Sheets.getByName(words(1))
            wasProtected = sheet.isProtected()
            If wasProtected Then sheet.unprotect("")
            cell.clearContents(23)
            If wasProtected Then sheet.protect("")
            If sheet.isProtected() <> wasProtected Then Err.Raise 20820, "B7b", "Changed sheet protection."''')
    driver = driver.replace('            SetCell words', '''            SetCell words
            VerifyEdit words''')
    driver = driver.replace('            SetFormula words', '''            SetFormula words
            VerifyEdit words''')
    return driver.replace(anchor, '''    If words(1) = "Plan_Inputs" Then words(1) = "Plan Inputs"
    Select Case words(0)
        Case "proof"
            Dim ready As Object
            Dim state As Object
            Dim gate As Object
            ready = mDocument.Sheets.getByName("Inputs").getCellRangeByName("B70")
            state = mDocument.Sheets.getByName("Engine_State").getCellRangeByName("B2")
            gate = mDocument.Sheets.getByName("Engine_State").getCellRangeByName("AL3")
            If ready.getError() <> 0 Or ready.getType() <> 3 Or state.getError() <> 0 Then Err.Raise 20820, "B7b", "Invalid status."
            LogLine textLine & "|" & CStr(ready.getValue()) & "|" & state.getString() & "|" & gate.getString()''') + '''
Private Sub VerifyEdit(ByRef words() As String)
    Dim cell As Object
    Dim valid As Boolean
    cell = mDocument.Sheets.getByName(words(1)).getCellByPosition(CLng(words(2)) - 1, CLng(words(3)) - 1)
    Select Case words(4)
        Case "n"
            valid = cell.getType() = 1 And cell.getValue() = ParityCodec_FromTokens(words, 5)
        Case "t"
            valid = cell.getType() = 2 And cell.getString() = ParityCodec_Unquote(words(5))
        Case "b"
            valid = cell.getType() = 0
        Case Else
            valid = cell.getType() = 3 And cell.getFormula() = words(4)
    End Select
    If Not valid Then Err.Raise 20820, "B7b", "Failed to enter " & Join(words, " ")
End Sub
'''


def edit(sheet: str, address: str, value: object) -> str:
    physical = 'Plan_Inputs' if sheet == PLAN else sheet
    if value is None or value == '':
        row, col = coordinate_to_tuple(address)
        return f'set {physical} {col} {row} b'
    kind = ('formula' if value.startswith('=') else 'text') if isinstance(value, str) else 'set'
    return calc.command((kind, physical, address, value))


def action(case: Probe) -> str:
    return 'run 101 0' if case.sheet == RISK else 'run 1 0'


def commands(book: Path, cases: Sequence[Probe] = PROBES) -> list[str]:
    """First compute a genuine current base. Restore and prove acceptance after every single refusal."""
    lines = ['run 0 0']
    with FormulaView(book) as view:
        version = input_order.known_version(view.cell('Inputs', input_order.MARKER).value)
        for case in cases:
            edits = case.entered(version)
            if case is not PROBES[0]:
                lines.extend(edit(case.sheet, addr, value) for addr, value in edits.items())
            lines.extend((action(case), f'proof {case.name}'))
            for addr in edits:
                original = view.cell(case.sheet, addr)
                if original.is_formula:
                    raise ValueError(f'{case.name}: cannot replace an expression.')
                lines.append(edit(case.sheet, addr, original.value))
            lines.extend((action(case), f'proof restore-{case.name}'))
    return lines


def verify(lines: Sequence[str], cases: Sequence[Probe] = PROBES) -> None:
    """A failure after the read proves acceptance. No other failure can stand in for a specific refusal."""
    if len(lines) != 1 + 4 * len(cases) or not lines[0].startswith('run 0 0 -> done|'):
        raise ValueError(f'Incomplete B7b results: {len(lines)} lines, opening {lines[:1]}.')
    failures = []
    for i, case in enumerate(cases):
        for restored in (False, True):
            offset = 1 + 4 * i + 2 * int(restored)
            result, proof = lines[offset:offset + 2]
            tag = ('restore-' if restored else '') + case.name
            accepted = restored or case.vba == VALID
            reason = READ[case.route] if accepted else case.vba
            expected = f'{action(case)} -> failed|Calculation stopped. {reason}'
            label, rows, status, gate = proof.split('|', 3)
            ok = result == expected and label == f'proof {tag}'
            if restored:
                ok &= (rows, status, gate) == ('61', 'current', 'OK')
            elif case.route == 'market':
                ok &= rows == '61' and status == 'current'
                ok &= gate == ('Review risk assumptions' if case.vba == MARKET else 'OK')
            elif case.mapping == 'invalid':
                ok &= rows == '0' and status == 'invalid'
                if case.name == 'selector':
                    ok &= gate == 'Check Medicare return history inputs'
                if case.name == 'taxable':
                    ok &= gate == 'Check tax inputs'
            elif case.name == 'cap':
                # B70 still has a plan length. The independent cap guard invalidates the base.
                ok &= (rows, status, gate) == ('61', 'invalid', 'OK')
            elif case.name in ('duplicate', 'order', 'profile'):
                # A label-only edit leaves the numeric base identity intact.
                ok &= (rows, status, gate) == ('61', 'current', 'OK')
            elif case.name in ('asymmetric', 'diagonal'):
                ok &= (rows, status, gate) == ('61', 'stale', 'Review risk assumptions')
            elif accepted or case.name in ('age-formula', 'staged-formula') or case.sheet == 'Tax_Tables':
                ok &= (rows, status, gate) == ('61', 'stale', 'OK')
            else:
                raise ValueError(f'{tag}: no expected workbook state for this refusal.')
            if not ok:
                failures.append(f'{tag} expected {expected!r}, found {result!r} and {proof!r}')
    if failures:
        raise ValueError('\n'.join(failures))


def exercise(book: Path, folder: Path, *, cases: Sequence[Probe] = PROBES) -> None:
    """Run one profile with disposable input edits and no test replacements in the reader."""
    folder.mkdir(parents=True, exist_ok=False)
    copy, profile = folder / book.name, folder / 'profile'
    if not cases or (PROBES[0] in cases and cases[0] is not PROBES[0]):
        raise ValueError('A logical edit must be first.')
    if cases[0] is PROBES[0]:
        logical_copy(book, copy)
    else:
        copy = book
    typed = load_workbook(copy, read_only=True)
    try:
        if cases[0] is PROBES[0] and typed[RISK]['B5'].value is not True:
            raise ValueError('The opening test cell lost its logical type.')
    finally:
        typed.close()
    setup = parity.create_profile(profile)
    if setup.status != 'done':
        raise RuntimeError(setup)
    driver = folder / 'state.bas'
    driver.write_text(instrument(calc.DRIVER.read_text('ascii')), encoding='ascii')
    with patch.object(calc, 'DRIVER', driver):
        calc_binary.install(profile, market=True)
    script = commands(book, cases)
    # Budget 35 seconds per runner entry and 6 per edit, plus a setup allowance and 50% margin.
    limit = 180 + 1.5 * (35 * (1 + 2 * len(cases)) + 6 * (len(script) - 1 - 4 * len(cases)))
    found = calc.run_commands(profile, copy, folder / 'cases', script, limit=limit)
    if found.outcome.status != 'done':
        raise RuntimeError(found.outcome)
    verify(found.results, cases)


def validate_groups(book: Path, groups: Sequence[Path]) -> None:
    """Recheck raw execution files from separate profiles. Only an exact partition can pass."""
    from collections import Counter
    from tempfile import TemporaryDirectory

    by_name = {probe.name: probe for probe in PROBES}
    seen = []
    for group in groups:
        root = group / 'cases'
        script = (root / 'commands.txt').read_text('ascii').splitlines()
        names = [line[6:] for line in script if line.startswith('proof ') and not line.startswith('proof restore-')]
        if not names or not set(names) <= by_name.keys():
            raise ValueError(f'{group}: missing or unknown probes.')
        cases = [by_name[name] for name in names]
        if (script != [book.name, *commands(book, cases)] or
                (group / 'state.bas').read_text('ascii') != instrument(calc.DRIVER.read_text('ascii'))):
            raise ValueError(f'{group}: reader driver or edit commands changed.')
        with TemporaryDirectory() as temp:
            expected = book
            if PROBES[0] in cases:
                if cases[0] is not PROBES[0]:
                    raise ValueError('Logical case out of order.')
                expected = Path(temp) / book.name
                logical_copy(book, expected)
            if (root / book.name).read_bytes() != expected.read_bytes():
                raise ValueError(f'{group}: another candidate was used.')
        if ((root / 'error.txt').exists() or (root / 'started.txt').read_text('ascii').strip() != 'started'
                or (root / 'done.txt').read_text('ascii').strip() != 'done'):
            raise ValueError(f'{group}: incomplete execution.')
        verify((root / 'results.txt').read_text('ascii').splitlines(), cases)
        seen.extend(names)
    if Counter(seen) != Counter(by_name.keys()):
        raise ValueError('Each reader probe must appear exactly once.')
