"""Exercise K6 context guards, error attribution and exact entry boundaries in a disposable Calc profile."""
from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass
from hashlib import sha256
from pathlib import Path
import re
from unittest.mock import patch
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree

import base_population
import calc_binary
import engine_context
import engine_fixture as fixture
import engine_parity as parity
import engine_state_calc as calc
from input_order import ENTRIES, ROWS, fixture_entries
import market_transaction as market
import product_cases
from shared_state_baseline import zero_returns
from workbook_formulas import FormulaView
from xlsx_values import X, sheet_parts, write_values

CHECKS = ('numeric-to-text-after-logical-import', 'formula-in-a-result-range-is-refused',
          'entry-literal-replaced-by-equal-formula', 'input-cell-error-is-named',
          'over-long-text-makes-context-invalid', 'input-negative-zero-context', 'derived-share-cell-calculates',
          'input-above-cap-is-refused', 'calculate-count-per-run')
AREAS = (*product_cases.AREAS, 'Conversion Detail!A5:V59', 'Engine_State!B105:J105')
# The survivor's share: a derived input cell. No derived input is computed from two entries, so none has 17 digits.
SHARE = .57
CALL = 'call CalculatePlan'
STATE = 'Engine_State'


@dataclass(frozen=True)
class Step:
    """A real edit and the base status before and after the public button."""
    tag: str
    before: str
    after: str
    required: tuple[str, ...] = ()

    @property
    def outcome(self) -> str:
        """Only successful changes have no required refusal wording."""
        return 'failed' if self.required else 'done'


CASES = (
    Step('base', 'none', 'current'),
    Step('text', 'stale', 'current'),
    Step('result', 'current', 'current', ('Engine_Out_Projection overlaps a formula',)),
    Step('space', 'invalid', 'invalid', ('Check the active plan inputs',)),
    Step('joint', 'invalid', 'invalid', ('Plan Inputs!D10',)),
    Step('entry', 'invalid', 'invalid', (f'Plan Inputs!{ENTRIES["D25"]}', 'Inputs!B25')),
    Step('law', 'invalid', 'invalid', ('Tax_Tables!B6',)),
    Step('derived', 'invalid', 'invalid', ('Inputs!B55', 'formula')),
    Step('long', 'invalid', 'invalid', ('context chunk',)),
    Step('expense', 'invalid', 'invalid', ('Inputs!C82',)),
    Step('money', 'invalid', 'invalid', ('Inputs!B12',)),
    Step('recovered', 'current', 'current'),
)


def observe(driver: str) -> str:
    """Count the sole whole-application calculation site after the ordinary Calc bridge is installed."""
    anchor = '    mProvider = mDocument.getScriptProvider()'
    capture = '        Case "capture"'
    source = Path(__file__).resolve().parents[1] / 'tools/vba/engine'
    calls = [p.name for p in source.glob('*.bas') for _ in re.finditer(r'(?im)^\s*Application\.Calculate\b',
                                                                        p.read_text('ascii'))]
    if (calls != ['EngineSheetRead.bas'] or driver.count(anchor) != 1 or driver.count(capture) != 1
            or 'mCountCalls' in driver or 'library.replaceByName("EngineWriter", writer)' not in driver):
        raise ValueError('Unexpected calculation site or installed bridge.')
    probe = '''    writer = library.getByName("EngineSheetRead")
    nativeBody = "        Application.Calculate"
    If UBound(Split(writer, nativeBody)) <> 1 Then Err.Raise 20820, "Calc", "Unexpected Calculate site"
    writer = Replace(writer, "Option Explicit", "Option Explicit" & Chr$(10) & "Private mCountCalls As Long")
    writer = Replace(writer, nativeBody, nativeBody & Chr$(10) & "        mCountCalls = mCountCalls + 1")
    writer = writer & Chr$(10) & "Public Function WitnessCalls() As Long" & Chr$(10) & _
        "    WitnessCalls = mCountCalls" & Chr$(10) & "End Function" & Chr$(10)
    library.replaceByName("EngineSheetRead", writer)
'''
    cases = '''        Case "witness"
            ContextWitness
        Case "probe"
            ContextEdit words(1)
        Case "capture"
            Dim iArea As Long
            For iArea = 2 To UBound(words)
                words(iArea) = Replace(words(iArea), "Conversion_Detail!", "Conversion Detail!")
            Next iArea'''
    return (driver.replace('Option Explicit', 'Option Explicit\nPrivate mResolved As String\nPrivate mTitle As String', 1)
            .replace(anchor, probe + anchor).replace(capture, cases)
            + '\n' + Path(__file__).with_suffix('.bas').read_text('ascii'))


def install(profile: Path) -> None:
    """Use product report I/O with instrumentation confined to the disposable library."""
    original = parity.install_profile

    def extended(path: Path, sources: dict[str, str]) -> None:
        original(path, {**sources, 'EngineStateDriver': observe(sources['EngineStateDriver'])})

    with patch.object(parity, 'install_profile', extended):
        calc_binary.install(profile, market=True)


def commands() -> list[str]:
    """Interleave direct status readings, macro actions and exact protected ledger snapshots."""
    # Move off +0 first so an equal-value edit cannot mask the signed input.
    signed = f'plan 4 {ROWS[38]} n'
    result = ['probe imported', f'{signed} {fixture.encode(1.)}']
    for case in CASES:
        result.append(f'{signed} 1 0 0 0' if case.tag == 'base' else f'probe {case.tag}')
        result.extend((f'status {case.tag}-before', CALL, f'status {case.tag}-after'))
        if case.tag == 'base':
            result.extend(('witness', 'inputs loaded.txt'))
        elif case.tag == 'result':
            result.append('probe resultback')
        result.append(' '.join(('capture', case.tag, *(s.replace(' ', '_') for s in AREAS))))
    return result


def check_messages(lines: Sequence[str]) -> None:
    """Require exact source addresses, failed outcomes and status for every negative control."""
    pending = iter(lines)
    failures: list[str] = []
    alternatives = {'Inputs!C82': f'Plan Inputs!{ENTRIES["C82"]}', 'Inputs!B12': f'Plan Inputs!{ENTRIES["D12"]}',
                    'context chunk': f'Plan Inputs!{ENTRIES["E25"]}'}
    for case in CASES:
        before, line, after = (next(pending, '') for _ in range(3))
        head, delimiter, message = line.partition('|')
        if (not delimiter or head != f'{CALL} -> {case.outcome}' or before != f'status {case.tag}-before {case.before}'
                or after != f'status {case.tag}-after {case.after}'
                or any(not re.search(r'\b(?:' + re.escape(word) + '|' + re.escape(alternatives.get(word, word))
                                     + r')\b', message, re.I) for word in case.required)
                or any(fragment in line for fragment in ('could not be restored', 'Could not refresh', 'Runtime error'))):
            failures.append(f'{case.tag}: {before}, {line}, {after}')
    if next(pending, None) is not None or failures:
        raise ValueError(f'Unexpected context run results: {failures}')


def check_inputs(blocks: dict[str, list[list[fixture.CellValue]]]) -> None:
    """Inspect the typed blocks actually used by the product, without reloading them."""
    plan = blocks['Plan']
    for row, value in ((12, 1e12), (38, 0.), (55, SHARE)):
        if fixture.encode_cell(plan[row - 1][0]) != fixture.encode_cell(value):
            raise ValueError(f'Wrong loaded Plan row {row}: {plan[row - 1][0]!r}.')
    if blocks['OneOffs'] != [[2027., 8e12]]:
        raise ValueError('Expected all eight allowed expenses in one active year.')


def check_witness(lines: Sequence[str]) -> None:
    """Distinguish a Calc logical or numeric marker from its text, and read back the signed input."""
    count, raw, zero, flag, literal, share = lines
    if (count != '8' or raw != fixture.encode(-0.) or zero != engine_context.segment(-0.)
            or flag not in (engine_context.segment(True), engine_context.segment(1.))
            or literal != engine_context.segment('Joint') or share != fixture.encode(SHARE)):
        raise ValueError(f'Unexpected calculation count, input markers or survivor share: {lines}.')


def prepare(book: Path, root: Path) -> Path:
    """Give the unselected profile one genuine Boolean literal via its OOXML type."""
    staged, plan = root / 'staged.xlsm', root / 'plan.xlsm'
    flag_cell = ENTRIES['E25']
    entries = fixture_entries({
        'D8': 124, 'D9': 122, 'D10': 124, 'D53': 125, 'D137': 'Joint', 'D44': 40000.03, 'D55': SHARE, 'D12': 1e12, 'E25': 1,
        **zero_returns('D', joint=True, opening=2026),
        **{f'{c}{r}': v for r in range(75, 83) for c, v in [('B', 2027), ('C', 1e12)]}})
    write_values(book, staged, {'Plan Inputs': entries, 'Risk_Settings': {'B29': 1, 'B30': 137, 'B32': 0}})
    with ZipFile(staged) as original, ZipFile(plan, 'x', ZIP_DEFLATED) as target:
        sheet = sheet_parts(original)['Plan Inputs']
        for name in original.namelist():
            data = original.read(name)
            if name == sheet:
                content = etree.fromstring(data, etree.XMLParser(resolve_entities=False))
                flag, = content.findall(f'.//{X}c[@r="{flag_cell}"]')
                if flag.findtext(X + 'v') != '1' or flag.find(X + 'f') is not None:
                    raise ValueError('Expected a literal flag in the unused scenario.')
                flag.set('t', 'b')
                data = etree.tostring(content, encoding='UTF-8', xml_declaration=True, standalone=True)
            target.writestr(name, data)
    with FormulaView(plan) as view:
        if view.cell('Plan Inputs', flag_cell).value is not True:
            raise ValueError('Missing Boolean witness.')
        for address, label in [('K36', flag_cell), ('K76', ENTRIES['D38']), ('K127', ENTRIES['D137'])]:
            if view.cell(STATE, address).value != f'Plan Inputs!{label}':
                raise ValueError(f'Moved context segment {address}.')
    return plan


def check_publication(plan: Path, initial: market.Cells, current: market.Cells, marker: str) -> None:
    """Independently price all eight ledgers and verify the only change was the flag's type."""
    inputs = market.load_plan_inputs(plan)
    if inputs.values[55] != SHARE or inputs.one_offs != {2027: 8e12} or inputs.values[12] != 1e12:
        raise ValueError('The independent household missed the survivor or cap boundary.')
    calculated = market.base_cells(inputs, {(STATE, c + '13'): initial[STATE, c + '14'] for c in 'BCDEFGHI'})
    for key in (('Engine_State', 'AL3'), ('Risk_Settings', 'B29'), ('Report_Data', 'Q2')):
        del calculated[key]
    calculated.update({k: v for k, v in base_population.comparison_for(inputs).items() if v is not None})
    for col in 'BCDEFGHI':
        calculated[STATE, col + '105'] = calculated.pop((STATE, col + '13'))
    calculated[STATE, 'J105'] = ''.join(f'vn{n:.14E}|' for n in (0., 0., 250000.))
    market.identical('base', calculated, initial)
    chunks = [str(initial[STATE, c + '14']) for c in 'BCDEFGHI']
    if engine_context.segment(-0.) not in ''.join(chunks):
        raise ValueError('Signed input not included in the stored identity.')
    changed = [i for i, c in enumerate('BCDEFGHI') if current[STATE, c + '14'] != chunks[i]]
    if len(changed) != 1:
        raise ValueError(f'Expected one changed context chunk, found {changed}.')
    i = changed[0]
    replacement = str(current[STATE, 'BCDEFGHI'[i] + '14'])
    text = str(engine_context.segment('TRUE'))
    if not any(chunks[i][:match.start()] + text + chunks[i][match.end():] == replacement
               for match in re.finditer(re.escape(marker), chunks[i])):
        raise ValueError('Committed chunks do not exactly reflect the flag-to-text edit.')
    for row in ('14', '105'):
        calculated[STATE, 'BCDEFGHI'[i] + row] = replacement
    market.identical('text', calculated, current)


def verify(root: Path) -> tuple[str, ...]:
    """Replay a completed batch from its files without using Calc."""
    folder = root / 'captured'
    check_messages((folder / 'results.txt').read_text('ascii').splitlines())
    witness = (folder / 'witness.txt').read_text('ascii').splitlines()
    check_witness(witness)
    check_inputs(fixture.read_blocks(folder / 'loaded.txt'))
    snapshots: dict[str, product_cases.Snapshot] = {}
    for case in CASES:
        snapshot = market.parse((folder / f'{case.tag}.txt').read_text('ascii').splitlines(), AREAS)
        snapshots[case.tag] = snapshot
        if snapshot[0] != snapshots['base'][0] or snapshot[1].get((STATE, 'B2')) != case.after:
            raise ValueError(f'{case.tag}: protection changed or wrong final status.')
        if case.tag not in ('base', 'text'):
            product_cases.unchanged(snapshots['text'], snapshot)
    check_publication(root / 'plan.xlsm', snapshots['base'][1], snapshots['text'][1], witness[3])
    return CHECKS


def run(book: Path, root: Path) -> tuple[str, ...]:
    """Run in a fresh external directory with a verified, independent copy of the product."""
    if root.exists() or fixture.in_repository(root):
        raise ValueError('Use a fresh external context test directory.')
    root.mkdir(parents=True)
    before = sha256(book.read_bytes()).digest()
    plan = prepare(book, root)
    market.verify_engine_candidate(plan)
    profile = root / 'profile'
    created = parity.create_profile(profile)
    if created.status != 'done':
        raise ValueError(created)
    install(profile)
    result = calc.run_commands(profile, plan, root / 'captured', commands(), limit=1800)
    if sha256(book.read_bytes()).digest() != before or result.outcome.status != 'done':
        raise ValueError(result)
    checked = verify(root)
    print(f'{len(checked)} context checks in {result.outcome.seconds:.1f}s, 8 Calculate calls in the initial run.')
    return checked
