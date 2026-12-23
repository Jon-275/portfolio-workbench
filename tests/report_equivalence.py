"""Compare the candidate's retained report formulas on the companion release's own results.

An isolated Calc profile runs only the test driver. No published runner, Python pricing
model or stored result cache supplies either set of calculations.
"""

from __future__ import annotations

import argparse
from collections import Counter
from collections.abc import Mapping, Sequence
from hashlib import sha256
import json
from math import isfinite
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import time
from typing import Any

from lxml import etree

from base_population import cases
import candidate_layout
from cell_numbers import is_negative_zero, is_subnormal
import engine_candidate_workbook as candidate
import engine_context
import engine_fixture
import engine_parity as parity
import report_census
from workbook_formulas import FormulaView, X, area
from xlsx_values import write_values

ROOT = Path(__file__).resolve().parents[1]
Cell = tuple[str, str]
Saved = tuple[str, str] | None
COUNTS = {
    'Start Here': 0, 'Plan Inputs': 100, 'Inputs': 523, 'Summary': 265, 'Planning Metrics': 40,
    'Asset_Allocation': 107, 'Income_Targeting': 44, 'Risk_Settings': 4, 'Tax_Tables': 215,
    'Appendix': 0, 'Annual Detail': 1136, 'Risk Results': 768, 'Conversion Detail': 1123,
    'Report_Data': 2281, 'Risk_Data': 2120, 'Funding_Paths': 15121, 'Funding_Path_Data': 0,
}
# The companion's staging sheet for the market identity block, which the candidate holds on Engine_State.
# Its 1,559 formulas are not paired here: test_cutover_phase_4 holds their text on the build.
STAGING = 'Market_Paths'
RETIRED = {name for names, _ in report_census.RETIRED.values() for name in names}
DETAIL = 'Conversion Detail'
TARGET = 'Income_Targeting'
STATE = 'Engine_State'
GRID = {(DETAIL, addr) for addr in area('A5:V55', DETAIL).cells()}
SLOTS = tuple(area('A5:V59', DETAIL).cells())
TRANSFERS = {addr: (DETAIL, addr) for _, addr in GRID}
TRANSFERS.update({f'{letter}59': (TARGET, f"{'BCD'[i // 6]}{i % 6 + 24}")
                  for i, letter in enumerate('ABCDEFGHIJKLMNOPQR')})
TRANSFERS.update(C57=(TARGET, 'C31'), D58=(TARGET, 'B34'), E58=(TARGET, 'B35'), F58=(TARGET, 'B37'))
BANNERS = {(s, 'B1') for s in ('Summary', 'Plan Inputs', 'Annual Detail', 'Planning Metrics')}
CAPTIONS = {(DETAIL, 'A2'), (TARGET, 'A2')}
# These checks only exist in the candidate. They are never paired values or difference allowances.
MARKET_CHECKS = {('Risk_Data', f'Z{row}') for row in range(15, 45)}
ADDED = BANNERS | CAPTIONS | MARKET_CHECKS
GUIDE = {('Appendix', 'B24'), ('Appendix', 'E24')}
BLOCKS = [(s, f'A5:{candidate_layout.headers()[s][-1][0]}130') for s in candidate_layout.RELEASE_SHEETS]
BLOCKS += [(DETAIL, 'A5:V55'), (TARGET, 'B24:D29'), (TARGET, 'B34'), (TARGET, 'B35'), (TARGET, 'B37')]
SHORT = json.loads((Path(__file__).parent / 'reference' / 'short.json').read_text())['metrics']


def scope(view: FormulaView, *, engine: bool = False) -> dict[Cell, str]:
    """Pin formula populations on both sides, including all replaced conversion literals."""
    expected = set(COUNTS) | RETIRED | set(candidate_layout.RELEASE_SHEETS)
    if engine:
        expected.remove('Funding_Calc')
        expected.update((*candidate_layout.ENGINE_SHEETS, STATE, 'Path_Ledger'))
    else:
        expected.add(STAGING)
    if set(view.sheetnames) != expected:
        raise ValueError(f'Changed sheet scope: {expected.symmetric_difference(view.sheetnames)}')
    result = {}
    for sheet, count in COUNTS.items():
        formulas = {(sheet, addr): cell.formula for addr, cell in view.sheet(sheet).items() if cell.is_formula}
        if engine:
            count += sum(s == sheet for s, _ in ADDED)
            count -= len(GRID) if sheet == DETAIL else 0
        if len(formulas) != count:
            raise ValueError(f'{sheet}: {len(formulas)} formulas, expected {count}.')
        result.update(formulas)
    return result


def require_repairs(before: Mapping[Cell, str], after: Mapping[Cell, str]) -> None:
    """Bind the exact added market checks and the revised formulas to the companion release."""
    import engine_denominators
    import engine_market_ranks
    import engine_market_status

    status = ('Risk_Data', 'Z1')
    rules = engine_market_status.formulas(before[status], engine_market_ranks.rank_checks())
    expected = {('Risk_Data', address): rule for address, rule in rules.items()}
    if expected.keys() - {status} != MARKET_CHECKS:
        raise ValueError('Unexpected market check population.')
    for key in (('Inputs', 'B71'), ('Planning Metrics', 'B8')):
        expected[key] = engine_denominators.formula(*key, before[key])
    for key, formula in expected.items():
        if after.get(key) != formula:
            raise ValueError(f'Unexpected report control at {key}.')


def require_market_checks(checks: Mapping[str, Any]) -> None:
    """All 26 settings are valid. These fixtures have no completed batch or stored rank IDs."""
    if set(checks) != {'!'.join(key) for key in MARKET_CHECKS}:
        raise ValueError('Incomplete market check caches.')
    for row in range(15, 45):
        address = f'Risk_Data!Z{row}'
        flag = '1' if row <= 40 else '0'
        if checks[address] != ['b', flag]:
            raise ValueError(f'Unexpected saved market check at {address}: {checks[address]!r}.')


def require_target(values: Mapping[Cell, Saved]) -> None:
    """Require the completed active plan's positive rate and a numeric FI target, including zero."""
    if values.get(('Inputs', 'B71')) != ('str', 'OK'):
        raise ValueError('Invalid active plan at Inputs!B71.')
    for key in (('Inputs', 'B41'), ('Planning Metrics', 'B8')):
        token = values.get(key)
        if token is None or token[0] != 'n':
            raise ValueError(f'Missing number at {key}.')
        value = float(token[1])
        if not isfinite(value) or value < 0 or (key[0] == 'Inputs' and value == 0):
            raise ValueError(f'Invalid number at {key}.')


def census(reference: Path, engine: Path, out: Path) -> tuple[set[Cell], set[Cell]]:
    """Record changed formula text once. A changed formula is never a value exemption."""
    with FormulaView(reference) as left, FormulaView(engine) as right:
        before, after = scope(left), scope(right, engine=True)
        if before.keys() - after.keys() != GRID or after.keys() - before.keys() != ADDED:
            raise ValueError('Unexpected formula additions or removals.')
        require_repairs(before, after)
        for addr, pair in SHORT.items():
            if [table['Planning Metrics', addr] for table in (before, after)] != pair:
                raise ValueError(f'Unexpected verdict or amount formula at Planning Metrics!{addr}.')
        for sheet, addr in GUIDE:
            if not left.cell(sheet, addr).value or right.cell(sheet, addr).value is not None:
                raise ValueError(f'Unexpected removed guide location {sheet}!{addr}.')
        changes = {f'{s}!{a}': [before.get((s, a)), after.get((s, a))] for s, a in sorted(before.keys() | after.keys())
                   if before.get((s, a)) != after.get((s, a))}
        (out / 'formula-changes.json').write_text(json.dumps(changes, indent=2) + '\n')
    return set(before), set(after)


def prefix() -> str:
    """The version is the first segment of the first stored context chunk."""
    return engine_context.CONTEXT_PREFIX + str(engine_context.segment(engine_context.engine_version()))


def require_current(state: Mapping[str, Any]) -> None:
    """Require both live identities, their exact copies and no withheld report."""
    for status, banner in (('B2', 'B3'), ('B101', 'B102')):
        if state.get(status) != 'current' or state.get(banner) != '':
            raise ValueError(f'State is not current at {status}: {state.get(status)} {state.get(banner)}')
    if state.get('B1') != engine_context.engine_version() or not str(state.get('B13')).startswith(prefix()):
        raise ValueError('Missing version segment.')
    for col in 'BCDEFGH':
        live = state.get(col + '104')
        if not isinstance(live, str) or not live or state.get(col + '105') != live:
            raise ValueError(f'Stale comparison context in {col}.')
        if col != 'H' and (state.get(col + '13') != live or state.get(col + '14') != live):
            raise ValueError(f'Stale base context in {col}.')


def short(status: str, gap: float) -> int:
    """A sub-cent Unfunded year belongs to the separate changed-verdict control."""
    if status not in ('Funded', 'Unfunded') or gap < 0:
        raise ValueError(f'Unreconciled year: {status}, {gap}.')
    if status == 'Unfunded' and 0 < gap < .01:
        raise ValueError(f'Unexpected sub-cent Unfunded year: {gap}.')
    return int(gap >= .01)


def custom(result: Any) -> dict[str, Any]:
    """Transfer the displayed custom outcome, whose labels differ from annual funding status."""
    if result not in ('Funded', 'Cash shortfall', 'Request not fully funded', 'Check funding calculation', ''):
        raise ValueError(f'Unexpected conversion status: {result}.')
    return dict(C57=result or None, H58=4 if result else 1)


def writes(saved: FormulaView, lines: Sequence[str]) -> dict[str, dict[str, Any]]:
    """Recreate publication inputs from release values, before save rounding of binary numbers."""
    cells: dict[str, dict[str, Any]] = {}
    keys = [(sheet, addr) for sheet, block in BLOCKS for addr in area(block, sheet).cells()]
    for (sheet, addr), line in zip(keys, lines, strict=True):
        source = saved.cell(sheet, addr)
        if not source.is_formula:
            raise ValueError(f'Missing release formula at {sheet}!{addr}.')
        if line == 'text':
            if not isinstance(source.value, str):
                raise ValueError(f'Expected release text at {sheet}!{addr}.')
            value = source.value or None
        else:
            if type(source.value) not in (float, int):
                raise ValueError(f'Expected release number at {sheet}!{addr}.')
            value = engine_fixture.decode(line.split())
        cells.setdefault(sheet, {})[addr] = value
    count, first, last = (saved.cell('Inputs', key).value for key in ('B70', 'B8', 'B53'))
    if any(type(n) is not int for n in (count, first, last)) or not 2 <= count <= 126 or last - first + 1 != count:
        raise ValueError(f'Invalid shape: {count}, {first}, {last}.')
    cells[STATE] = dict(B6=None, B7=None, B8=count, B9=first, B10=last)
    cells['Funding_Detail'] = details = {}
    for row in range(6, count + 5):
        details[f'A{row-1}'] = cells['Projection'][f'B{row}']
        details[f'M{row-1}'] = short(cells['Cash_Flow'][f'L{row}'], cells['Projection'][f'BR{row}'])
    # K8 reads its summary from row 59 and the three grid controls from row 58.
    summary = cells.pop(TARGET)
    for col, keys in zip('BCD', ('ABCDEF', 'GHIJKL', 'MNOPQR'), strict=True):
        for r, key in enumerate(keys, 24):
            cells[DETAIL][key + '59'] = summary[f'{col}{r}']
    for addr, key in zip(('B34', 'B35', 'B37'), 'DEF', strict=True):
        cells[DETAIL][key + '58'] = summary[addr]
    cells[DETAIL].update(custom(saved.cell(TARGET, 'C31').value))
    return cells


def values(view: FormulaView, wanted: set[Cell], *, prepared: bool = False) -> dict[Cell, Saved]:
    """Read raw numeric cache strings. A missing cache cannot pass as a computed blank."""
    observed: dict[Cell, Saved] = {}
    for sheet in ((DETAIL,) if prepared else COUNTS):
        root = etree.fromstring(view.archive.read(view.parts[sheet]), etree.XMLParser(resolve_entities=False))
        for node in root.iter(X + 'c'):
            key = (sheet, node.get('r'))
            literal = sheet == DETAIL and key[1] in SLOTS
            if not literal and (prepared or key not in wanted and key not in GUIDE | CAPTIONS | BANNERS):
                continue
            formula = node.find(X + 'f') is not None
            if formula != (key in wanted) or key in observed:
                raise ValueError(f'Unexpected formula identity at {key}.')
            value, kind = node.findtext(X + 'v'), node.get('t', 'n')
            if kind == 'e' or (formula and value is None):
                raise ValueError(f'Error or missing cache at {key}: {value}.')
            if kind in ('s', 'inlineStr'):
                value, kind = view.cell(*key).value, 'str'
            observed[key] = None if value is None else (kind, value)
    if wanted - observed.keys():
        raise ValueError(f'Missing saved formulas: {sorted(wanted-observed.keys())[:10]}')
    return observed


def verify_prepared(actual: Mapping[str, Saved], submitted: Mapping[str, Any]) -> None:
    """Require the exact OOXML literal or genuine empty slot before Calc can coerce it."""
    for addr in SLOTS:
        value = submitted.get(addr)
        expected: Saved = None
        if isinstance(value, str):
            expected = ('str', value)
        elif value is not None:
            expected = ('n', repr(0.0 if is_negative_zero(value) else value))
        if actual.get(addr) != expected:
            raise ValueError(f'Wrong prepared literal at {DETAIL}!{addr}: {actual.get(addr)} vs {expected}.')


def differences(left: Mapping[Cell, Saved], right: Mapping[Cell, Saved]) -> dict[str, list[Saved]]:
    """Every retained report formula must have identical raw cache text and type."""
    changed = {}
    for key in sorted(left.keys() | right.keys()):
        before, after = left.get(key), right.get(key)
        if before != after:
            changed['!'.join(key)] = [before, after]
    return changed


def zero_witness(lines: Sequence[str]) -> dict[str, str]:
    """Corroborate getDataArray zeros with a second scalar read before the release is saved."""
    transfer = {origin: addr for addr, origin in TRANSFERS.items()}
    found = {}
    for line in lines:
        block, row, column, token = line.split(' ', 3)
        sheet = DETAIL if block == 'A5:V55' else TARGET
        region = area(block, sheet)
        r, c = int(row), int(column)
        if not 0 <= r <= region.max_row - region.min_row or not 0 <= c <= region.max_col - region.min_col:
            raise ValueError(f'Bad source zero location: {line}.')
        addr = transfer[sheet, f'{chr(64 + region.min_col + c)}{region.min_row + r}']
        if addr in found or token not in ('0 0 0 0', '1 0 0 0'):
            raise ValueError(f'Bad zero witness: {line}.')
        found[addr] = token
    return found


def ledger(left: Mapping[Cell, Saved], right: Mapping[Cell, Saved], submitted: Mapping[str, Any],
           live: Mapping[str, str], zeros: Mapping[str, str], normalized: Sequence[str]) -> dict[str, Any]:
    """Prove release-derived literals independently of the saved report comparison.

    This fixture populates only the hidden inputs to report formulas. K8 exercises the
    full custom solve. All 65 unused positions here must remain physically empty.
    """
    if set(submitted) != TRANSFERS.keys() | {'H58'} or set(live) != set(SLOTS):
        raise ValueError('Incomplete conversion transfer or snapshot.')
    counted = Counter(addr for addr in normalized if addr.startswith(DETAIL + '!'))
    changes: dict[str, Any] = {}
    reviews: dict[str, Any] = {}
    faults: dict[str, Any] = {}
    blanks: list[str] = []
    zero_slots = {a for a, value in submitted.items() if value == 0}
    if set(zeros) != zero_slots:
        faults['zero_witness'] = sorted(set(zeros) ^ zero_slots)
    if counted != Counter(f'{DETAIL}!{a}' for a, v in submitted.items() if is_negative_zero(v)):
        faults['writer'] = dict(counted)
    for addr in SLOTS:
        key = (DETAIL, addr)
        place = '!'.join(key)
        origin = TRANSFERS.get(addr)
        raw = left[origin] if origin else None
        if addr == 'H58':
            raw = ('n', '4' if left[TARGET, 'C31'] != ('str', '') else '1')
        actual, sent = right.get(key), submitted.get(addr)
        detail = {'source': '!'.join(origin) if origin else ('custom status' if addr == 'H58' else 'unused'),
                  'raw': [raw, actual], 'transfer': engine_fixture.encode_cell(sent), 'live': live[addr]}
        if raw != actual:
            changes[place] = detail
        expected = raw
        token = detail['transfer']
        valid = True
        if raw is None:
            valid = origin is None and sent is None
        elif raw == ('str', ''):
            expected = None
            valid = sent is None
            blanks.append(place)
        elif raw[0] == 'str':
            valid = sent == raw[1]
        elif raw[0] != 'n' or type(sent) not in (int, float):
            valid = False
        elif sent == 0:
            detail['scalar'] = zeros.get(addr)
            token = 'n 0 0 0 0'
            expected = ('n', '0')
            if raw == ('n', '-0') and not is_negative_zero(sent):
                # A transport sign loss is distinct from the writer normalizing -0.
                # Both measurements must prove zero before the candidate is created.
                reviews[place] = detail
                valid = zeros.get(addr) in ('0 0 0 0', '1 0 0 0')
            else:
                valid = raw == ('n', '-0' if is_negative_zero(sent) else '0') and (
                    zeros.get(addr) == engine_fixture.encode(sent))
        elif raw[1] in ('0', '-0') or is_subnormal(sent):
            valid = False
        if not valid or actual != expected or live[addr] != token:
            faults[place] = detail
    return dict(positions=len(SLOTS), unused=len(SLOTS) - len(submitted), raw_changes=changes,
                empty_as_blank=blanks, writer_normalizations=list(counted.elements()),
                source_review=reviews, unexpected=faults)


def driver() -> str:
    """Build the standalone observer from the same ordered source ranges the decoder uses."""
    text = Path(__file__).with_suffix('.bas').read_text(encoding='ascii')
    observer = Path(__file__).with_name('calc_reports.bas').read_text(encoding='ascii')
    text += '\n' + observer.replace('mDocument', 'mBook')
    calls = '\n'.join(f'    ExportBlock f, "{sheet}", "{block}"' for sheet, block in BLOCKS)
    return text.replace("    ' EXPORT_BLOCKS", calls).replace('EXPECTED_VERSION', engine_context.engine_version())


def calculate(source: Path, profile: Path) -> float:
    """Calculate all cells with workbook macros disabled, writing a separate saved copy."""
    folder = source.parent
    outcome = parity.run_macro(profile, 'Standard.ReportDriver.RunReports',
                               {'B13_FOLDER': str(folder), 'B13_INPUT': source.name},
                               done=folder / 'done.txt', limit=600, started=folder / 'started.txt')
    if outcome.status != 'done' or outcome.detail or not (folder / 'saved.xlsx').is_file():
        raise ValueError(f'{folder}: {outcome}')
    return round(outcome.seconds, 3)


def compare_saved(release: Path, result: Path, formulas: tuple[set[Cell], set[Cell]],
                  cells: Mapping[str, Mapping[str, Any]], normalized: Sequence[str], receipt: Path) -> dict[str, Any]:
    """Require live statuses before comparing reports. Record every allowed and unexpected difference."""
    with FormulaView(release) as original, FormulaView(result) as changed:
        state = {addr: cell.value for addr, cell in changed.sheet(STATE).items()}
        require_current(state)
        if any(state.get(addr) != expected for addr, expected in cells[STATE].items()):
            raise ValueError('Stored shape or review changed.')
        left, right = values(original, formulas[0]), values(changed, formulas[1])
    for key in BANNERS:
        if right.get(key) != ('str', '') or left.get(key) is not None:
            raise ValueError(f'Unexpected base banner: {key}.')
    for key in CAPTIONS:
        if right.get(key) is None or not right[key][1] or right[key][0] != 'str':
            raise ValueError(f'Missing conversion caption: {key}.')
    for key in GUIDE:
        if left.get(key) is None or right.get(key) is not None:
            raise ValueError(f'Unexpected guide entry: {key}.')
    permitted = BANNERS | CAPTIONS | GUIDE
    kept = formulas[0] & formulas[1]
    if len(kept) != 22725 or formulas[0] - kept != GRID or formulas[1] - kept != ADDED:
        raise ValueError('Unexpected retained formula population.')
    before = {k: left[k] for k in kept}
    after = {k: right[k] for k in kept}
    live = dict(zip(SLOTS, result.with_name('ledger.txt').read_text('ascii').splitlines(), strict=True))
    zeros = zero_witness(release.with_name('zeros.txt').read_text('ascii').splitlines())
    conversion = ledger(left, right, cells[DETAIL], live, zeros, normalized)
    checks = {'!'.join(key): list(right[key]) if right[key] is not None else None
              for key in sorted(MARKET_CHECKS)}
    detail = {'market_checks': checks,
              'named': {'!'.join(key): [left.get(key), right.get(key)] for key in sorted(permitted)},
              'unexpected': differences(before, after), 'ledger': conversion}
    receipt.write_text(json.dumps(detail, indent=2) + '\n')
    if detail['unexpected'] or conversion['unexpected']:
        raise AssertionError(f"{len(detail['unexpected'])} report differences and "
                             f"{len(conversion['unexpected'])} ledger violations: {receipt}")
    require_market_checks(checks)
    require_target(left)
    require_target(right)
    return dict(market_checks=len(checks), formulas=len(kept), release_formulas=len(formulas[0]), converted=len(GRID),
                literal_slots=len(SLOTS), blank_ledger=len(conversion['empty_as_blank']),
                raw_ledger_changes=len(conversion['raw_changes']), source_review=len(conversion['source_review']),
                writer_zeros=len(conversion['writer_normalizations']), exceptions=len(permitted),
                differences=0, subcent_unfunded=0)


def run_one(name: str, engine: Path, release: Path, formulas: tuple[set[Cell], set[Cell]], out: Path) -> dict[str, Any]:
    """Start with fresh copies of both books. Preserve any non-equivalence as evidence."""
    started = time.monotonic()
    overrides = cases()[name]
    with TemporaryDirectory(prefix='reports-') as scratch:
        root = Path(scratch).resolve()
        profile = root / 'profile'
        created = parity.create_profile(profile)
        if created.status != 'done':
            raise ValueError(created)
        parity.install_profile(profile, {'ReportDriver': driver(), 'ParityCodec': parity.harness_sources()['ParityCodec']})
        source = root / 'release' / 'release.xlsx'
        target = root / 'candidate' / 'candidate.xlsm'
        write_values(release, source, overrides)
        first = calculate(source, profile)
        saved = source.with_name('saved.xlsx')
        with FormulaView(saved) as view:
            cells = writes(view, source.with_name('values.txt').read_text(encoding='ascii').splitlines())
        if overrides.keys() & cells.keys():
            raise ValueError('Release-ledger writes overlap the input overrides.')
        numbers = write_values(engine, target, {**overrides, **cells})
        with FormulaView(target) as prepared:
            mapped = {a: v for (_, a), v in values(prepared, set(), prepared=True).items()}
            verify_prepared(mapped, cells[DETAIL])
        second = calculate(target, profile)
        extra = int(target.with_name('binding-ms.txt').read_text()) / 1000
        report = compare_saved(saved, target.with_name('saved.xlsx'), formulas, cells,
                               numbers.negative_zeros, out / f'{name}.json')
        report.update(plan=name, release_s=first, candidate_s=second, extra_recalculation_s=extra,
                      seconds=round(time.monotonic() - started, 3), normalized=numbers.negative_zeros)
        print(json.dumps(report), flush=True)
        return report


def require_full(names: Sequence[str]) -> None:
    """A smoke run never qualifies as the full product matrix."""
    if sorted(names) != sorted(cases()) or len(names) != 13:
        raise ValueError(f'Incomplete B13 case list: {names}.')


def run(selected: Sequence[str] = ()) -> list[str]:
    """Use a single verified candidate and release pair across the selected cases."""
    names = list(selected or cases())
    engine = candidate.candidate()
    release = engine.with_name('release-example.xlsx')
    if not release.is_file():
        raise ValueError('Missing companion release-example.xlsx.')
    with TemporaryDirectory(prefix='report-log-') as temp:
        out = Path(os.environ.get('ENGINE_REPORT_EVIDENCE', Path(temp) / 'evidence')).resolve()
        if out.exists() or engine_fixture.in_repository(out):
            raise ValueError('Use a fresh evidence folder outside the repository.')
        out.mkdir(parents=True)
        formulas = census(release, engine, out)
        results = [run_one(name, engine, release, formulas, out) for name in names]
        receipt = dict(build=candidate.tree_hash(), host=parity.SOFFICE,
                       engine=sha256(engine.read_bytes()).hexdigest(), release=sha256(release.read_bytes()).hexdigest(),
                       counts=COUNTS, formulas=sum(item['formulas'] for item in results),
                       market_checks=sum(item['market_checks'] for item in results), results=results)
        (out / 'receipt.json').write_text(json.dumps(receipt, indent=2) + '\n')
        print(f"B13 compared {receipt['formulas']} formulas on {len(names)} plan(s). No unexpected differences.")
        return names


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--case', choices=sorted(cases()))
    args = parser.parse_args()
    run([args.case] if args.case else [])
