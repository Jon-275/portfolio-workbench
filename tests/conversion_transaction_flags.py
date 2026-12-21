"""Prove TRUE and FALSE independently in the product. Excel runs require the reserved empty session."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree

import calc_binary
import conversion_transaction as cv
import engine_candidate_workbook as candidate
import engine_context
import engine_fixture as fixture
import engine_state_mac as native
import market_transaction as market
from package_macro import verify_engine_candidate
from workbook_formulas import FormulaView
from xlsx_values import X, sheet_parts

ENTRIES = ('B5', 'B21', 'B36')
CASES = {f'{cell}-{str(value).lower()}': (cell, value) for cell in ENTRIES for value in (False, True)}


def prepare(source: Path, path: Path, address: str, value: bool) -> None:
    """A real OOXML Boolean. No host API may silently enter a number in its place."""
    index = ENTRIES.index(address)
    if type(value) is not bool:
        raise ValueError('Expected a logical literal.')
    with ZipFile(source) as book, ZipFile(path, 'x') as target:
        sheet = sheet_parts(book)[cv.TARGET]
        for member in book.infolist():
            data = book.read(member)
            if member.filename == sheet:
                root = etree.fromstring(data, etree.XMLParser(resolve_entities=False))
                flag, = root.findall(f'.//{X}c[@r="{address}"]')
                if flag.find(X + 'f') is not None or float(flag.findtext(X + 'v')) != cv.DEFAULT[index]:
                    raise ValueError('Expected the original numeric input.')
                flag.set('t', 'b')
                flag.find(X + 'v').text = str(int(value))
                data = etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
            target.writestr(member, data)
    with FormulaView(path) as view:
        actual = view.cell(cv.TARGET, address)
        if actual.value is not value or actual.is_formula:
            raise ValueError('Missing literal Boolean.')


def native_answer(address: str, flag: bool) -> str:
    """Only the changed leg is refused unless the year selection itself is invalid."""
    parts = cv.segments(cv.DEFAULT)
    parts[ENTRIES.index(address)] = f'vl{int(flag)}|'
    context = ''.join(parts)
    outcomes = {'B5': '1:1', 'B21': '4:2', 'B36': '2:4'}
    return f'{int(flag)}:current:current:{context}:{context}:{outcomes[address]}'


def reader(source: str) -> str:
    """Append one read-only action behind the existing sole-workbook and exact-path checks."""
    anchor = '            if actionName is "close" then'
    if source.count(anchor) != 1 or source.index('if (count workbooks) is not 1') > source.index(anchor):
        raise ValueError('Unexpected native launcher.')
    return source.replace(anchor, '''            if actionName is "comparison-flag" then
                if expectedName is not "comparison-flag.xlsm" then error "Unexpected logical workbook."
                if (do shell script "/usr/bin/pgrep -x 'Microsoft Excel'") is not (item 4 of argv) then error "Excel changed."
                considering case
                    if actualPath is not expectedPath and actualPath is not expectedHfs then error "Wrong logical path."
                end considering
                if calculation is not calculation automatic then error "Expected Automatic calculation."
                set logicalPlace to item 5 of argv
                if logicalPlace is not in {"B5", "B21", "B36"} then error "Unexpected target."
                set entered to range logicalPlace of worksheet "Income_Targeting" of book
                if has formula of entered then error "Expected a literal."
                set flagValue to value2 of entered
                if (class of flagValue) is not boolean then error "Expected a Boolean."
                set flagText to "0"
                if flagValue is true then set flagText to "1"
                set stateTab to worksheet "Engine_State" of book
                set detailTab to worksheet "Conversion Detail" of book
                set planState to value of range "B2" of stateTab
                set compareState to value of range "B101" of stateTab
                set liveKey to value of range "H104" of stateTab
                set heldKey to value of range "H105" of stateTab
                set gridValue to value2 of range "G58" of detailTab
                set customValue to value2 of range "H58" of detailTab
                if (class of gridValue) is not in {real, integer} or (class of customValue) is not in {real, integer} then error "Expected numeric outcomes."
                set gridCode to gridValue as integer
                set customCode to customValue as integer
                if gridValue is not gridCode or customValue is not customCode then error "Fractional outcome."
                return flagText & ":" & planState & ":" & compareState & ":" & liveKey & ":" & heldKey & ":" & gridCode & ":" & customCode
            end if
''' + anchor)


def excel_probe(plan: Path, root: Path, address: str, flag: bool) -> dict:
    """Use EngineTest_Run on a unique local working copy, then close without a save."""
    import native_base_plan as base

    excel = native.Excel()
    owner = excel.pid()
    if not owner:
        raise ValueError('A single reserved Excel process is required.')
    script = root / 'read.applescript'
    script.write_text(reader(native.SCRIPT.read_text()), encoding='utf-8')
    original = native.digest(plan)
    working = base.excel_working_copy('comparison-flag.xlsm')
    base.copy_new(plan, working)
    with base.session(excel, working, owner=owner, pinned=original) as trial:
        build = native.excel_build(trial.opened)
        message = trial.run(0, 0, 'done')
        with patch.object(native, 'SCRIPT', script):
            found = trial.call('comparison-flag', owner, address)
        if not build or found != native_answer(address, flag):
            raise ValueError(f'{address} {flag}: {found!r}.')
    if excel.pid() != owner or native.digest(working) != original:
        raise ValueError('Excel or the disposable file changed.')
    base.discard_working_copy(working)
    return dict(host='Excel', build=build, result=message, observed=found)


def calc_import(address: str, flag: bool) -> cv.Cells:
    """Calc imports OOXML logical values as numeric formulas. This cannot prove native Boolean admission."""
    marker = engine_context.segment(float(flag), formula=True)
    part = 'BCD'[ENTRIES.index(address)]
    return {(cv.STATE, 'B2'): 'current', (cv.STATE, 'B101'): 'none',
            (cv.STATE, part + '103'): marker, (cv.TARGET, address): float(flag)}


def require_refusal(message: str, cells: cv.Cells, address: str, flag: bool) -> None:
    end = f'The base plan was retained. Comparison stopped. Check Income_Targeting!{address}'
    if not message.startswith(f'{cv.PUBLIC} -> failed|') or not message.endswith(end):
        raise ValueError(f'Calc did not refuse the imported formula at {address}: {message}, {cells}.')
    market.identical(address, calc_import(address, flag), cells)


def calc_probe(plan: Path, root: Path, address: str, flag: bool) -> dict:
    profile, data = root / 'profile', root / 'captured'
    setup = cv.parity.create_profile(profile)
    if setup.status != 'done':
        raise ValueError(setup)
    calc_binary.install(profile, market=True)
    part = 'BCD'[ENTRIES.index(address)]
    areas = ('?Engine_State!B2', '?Engine_State!B101', f'?Engine_State!{part}103',
             'Engine_State!B105:H105', f'?{cv.TARGET}!{address}')
    result = cv.calc.run_commands(profile, plan, data, [cv.PUBLIC, ' '.join(('capture', 'flag', *areas)),
                                                       'reports Conversion_Detail 5 59 1 22 detail.txt'], limit=420)
    if result.outcome.status != 'done' or result.outcome.detail:
        raise ValueError(result)
    line, = result.results
    protection, cells = market.parse((data / 'flag.txt').read_text('ascii').splitlines(), areas)
    if '0' in protection or native.digest(plan) != native.digest(data / plan.name):
        raise ValueError('Protection or inputs changed.')
    (root / 'observed.json').write_text(json.dumps(dict(
        host='Calc', result=line, entered=flag, address=address,
        cells={f'{sheet}!{place}': str(value)[:160] for (sheet, place), value in cells.items()}),
        indent=2) + '\n', encoding='ascii')
    require_refusal(line, cells, address, flag)
    cv.check_detail(address, {}, (data / 'detail.txt').read_text('ascii').splitlines())
    return dict(host='Calc', result=line, marker=cells[cv.STATE, part + '103'], native_boolean=False)


def run(source: Path, out: Path, name: str, *, excel: bool) -> dict:
    address, value = CASES[name]
    original = native.digest(source)
    root = fixture.fixture_folder(out) / name
    root.mkdir()
    plan = root / 'plan.xlsm'
    prepare(source, plan, address, value)
    verify_engine_candidate(plan)
    report = (excel_probe if excel else calc_probe)(plan, root, address, value)
    if native.digest(source) != original:
        raise ValueError('Source changed.')
    report.update(candidate=original, case=name, plan=native.digest(plan))
    (root / 'verified.json').write_text(json.dumps(report, indent=2) + '\n', encoding='ascii')
    return report


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--out', required=True, type=Path)
    parser.add_argument('--host', choices=('calc', 'excel'), required=True)
    parser.add_argument('--case', action='append', choices=list(CASES))
    args = parser.parse_args()
    source = candidate.candidate(build=False)
    for name in args.case or CASES:
        print(json.dumps(run(source, args.out, name, excel=args.host == 'excel')), flush=True)
