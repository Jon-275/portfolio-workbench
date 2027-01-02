"""Replay the independent CP3 product receipts without launching a spreadsheet host.

Set ENGINE_STATE_RECEIPTS to a directory containing the original output folders
from product_cases.execute (base), market_transaction.run (market),
conversion_transaction.run (comparison), view_transaction.run (view),
native_product_receipts.verify (native-base), native_transactions (native-actions,
default 60-year run), conversion_transaction_visible (visible), both
conversion_transaction_flags hosts (flags and native-flags), and reader/group-{0,1,2,3} (or set ENGINE_READER_EVIDENCE).
Keep Calc profile sources and marker mtimes intact. Replay in the capture timezone.
Use one clean revision and one cached candidate for the entire set.
"""
from __future__ import annotations

from collections.abc import Mapping, Sequence
from datetime import datetime
from decimal import Context, ROUND_HALF_UP
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl.utils.datetime import to_excel

import calc_binary
import conversion_transaction as compare
import conversion_transaction_flags as logical
import conversion_transaction_visible as visible
import engine_candidate_workbook as candidate
import engine_context
import engine_state_calc as calc
from market_matrix_receipts import HOST
import market_transaction as market
import native_base_plan
import native_product_receipts as native_base
import native_transactions as actions
import product_cases as base
import reader_refusal_census as readers
import reader_refusal_census_live as reader_live
from risk_engine.plan_inputs import PlanInputs
import view_transaction as view
from workbook_formulas import Cell, FormulaView

Coord = tuple[str, str]
Expected = dict[Coord, tuple[bool, object]]
STATE = 'Engine_State'
TAGS = {
    'base': 'fresh base risk law undo edited read compute cancel write0 write1 write3 write6 write7 write8 write9 '
            'short restore recover1 break1 recover7 break7 recover9 break9 retry invalid cap normal',
    'market': 'base first edit undo between last compute change slots rollback lost retry return abandon final',
    'comparison': 'refused initial market edit changed read pricing grid commit limit write rollback lost retry mixed '
                  'abandon recover again undo explicit text error-age error-limit above bad-limit zero',
    'view': 'base missing first fixed badcode badtype selected read cancel compute review invalidstage invalidboundary '
            'clear grid rollback lost stress abandon recover edit stale rebatch final tamper',
    'native-base': 'fresh original edited cancel fault1 fault7 fault8 fault9 short reopened failed_restore abandoned',
    'native-actions': 'plan market between fixed changed restored again interrupted comparison selected cancel invalid '
                      'badcode reselect stale blocked undo flexible marker idle',
}


def inventory() -> dict[str, int]:
    """A producer dropping, duplicating or renaming a state must not silently weaken the gate."""
    observed = {'base': [s.name for s in base.CASES], 'market': [s.tag for s in market.STEPS],
                'comparison': [s.tag for s in compare.STEPS], 'view': [s.tag for s in view.STEPS],
                'native-base': list(native_base_plan.STATES), 'native-actions': [s.tag for s in actions.steps(False)]}
    for name, tags in TAGS.items():
        if observed[name] != tags.split():
            raise ValueError(f'{name} checkpoint inventory changed.')
    return {name: len(tags) for name, tags in observed.items()}


def same_parts(expected: Path, observed: Path) -> None:
    """Edited copies regenerate ZIP timestamps. Require every named part to match byte for byte."""
    with ZipFile(expected) as source, ZipFile(observed) as target:
        names = source.namelist()
        if len(set(names)) != len(names) or names != target.namelist():
            raise ValueError(f'{observed}: workbook members changed.')
        for name in names:
            if source.read(name) != target.read(name):
                raise ValueError(f'{observed}: different workbook component {name}.')


def regenerate(profile: Path, name: str) -> None:
    """Recreate the lane-specific driver from this checkout, without starting Calc."""
    (profile / 'user').mkdir(parents=True)
    if name == 'comparison':
        compare.install(profile)
    elif name == 'shown':
        import shown_verdict
        shown_verdict.install(profile)
    elif name in ('base', 'reader'):
        instrument = base.instrument if name == 'base' else reader_live.instrument
        driver = profile / 'product.bas'
        driver.write_text(instrument(calc.DRIVER.read_text('ascii')), encoding='ascii')
        with patch.object(calc, 'DRIVER', driver):
            calc_binary.install(profile, market=True)
    else:
        calc_binary.install(profile, market=True)


def check_driver(profile: Path, name: str, *, nightly: bool = False) -> None:
    """Include the codec and the host translations used to run and read the product."""
    def modules(folder: Path) -> dict[str, bytes]:
        library = folder / 'user/basic/Standard'
        return {file.name: file.read_bytes() for file in library.iterdir() if file.suffix in ('.xba', '.xlb')}

    # Calc writes the exact build into every isolated profile on first launch.
    stamp = profile / 'user/extensions/buildid'
    expected = HOST
    if nightly and stamp.is_file():
        # Only a live nightly can select the Linux build. Offline CP3 replay stays Mac-only.
        import platform
        import engine_parity

        approved = {'Darwin': HOST, 'Linux': 'LibreOffice 24.2.7.2 420(Build:2)'}
        expected = approved.get(platform.system(), '')
        if not expected or engine_parity.soffice_version() != expected:
            raise ValueError(f'{name}: missing or different Calc build.')
    if not stamp.is_file() or stamp.read_bytes() != expected.split()[-1].encode('ascii'):
        raise ValueError(f'{name}: missing or different Calc build.')
    with TemporaryDirectory() as temp:
        regenerate(Path(temp), name)
        if modules(Path(temp)) != modules(profile):
            raise ValueError(f'{name} Calc driver changed.')


def execution(folder: Path, book: str, commands: list[str]) -> tuple[list[str], float, float]:
    """Bind each transcript to the exact commands and the engine's completion markers."""
    def lines(name: str) -> list[str]:
        return (folder / name).read_text('ascii').splitlines()

    def serial(name: str) -> float:
        return to_excel(datetime.fromtimestamp((folder / name).stat().st_mtime))

    start, end = serial('started.txt'), serial('done.txt')
    if (lines('commands.txt') != [book, *commands] or lines('started.txt') != ['started']
            or lines('done.txt') != ['done'] or (folder / 'error.txt').exists() or end < start):
        raise ValueError(f'{folder}: incomplete or changed execution.')
    results = lines('results.txt')
    expected = [f'{line} -> automatic calculation True' for line in commands if line.startswith('save ')]
    if [line for line in results if line.startswith('save ')] != expected:
        raise ValueError(f'{folder}: missing save or calculation left off.')
    return results, start - 2 / 86400, end + 2 / 86400


def chunks(cells: market.Cells) -> tuple[str, ...]:
    """Collect all eight parts of the committed base identity for comparisons across independent captures."""
    values: list[str] = []
    for col in 'BCDEFGHI':
        value = cells[STATE, col + '14']
        if not isinstance(value, str) or not value or len(value) > engine_context.MAX_CHUNK_TEXT:
            raise ValueError('Missing or oversized base identity.')
        values.append(value)
    if not values[0].startswith(engine_context.CONTEXT_PREFIX):
        raise ValueError('Unexpected base version.')
    return tuple(values)


def agree(first: market.Cells, other: market.Cells) -> None:
    """Require the same edited household and seed, but allow each live run to record its own time."""
    identity = first[market.LIVE]
    if (chunks(first) != chunks(other) or not isinstance(identity, str) or not identity.startswith('native-risk-v6|')
            or any(cells[k] != identity for cells in (first, other)
                   for k in (market.LIVE, market.KEY, ('Risk_Trials', 'B8')))):
        raise ValueError('Independent product runs disagree on the base or market identity.')


def saved_keys(live: market.Cells, *, path: bool) -> Expected:
    """Link stored identities to live cells. Even a stale selected path must retain its own key."""
    keys: Expected = {}
    for col, part in zip('BCDEFGHI', chunks(live), strict=True):
        for row in (13, 14, 104, 105):
            keys[STATE, f'{col}{row}'] = row in (13, 104), part
    for row in (104, 105):
        keys[STATE, f'J{row}'] = row == 104, ''.join(compare.segments(compare.DEFAULT))
    for address in ('B2', 'B101'):
        keys[STATE, address] = True, 'current'
    for key in (market.LIVE, ('Risk_Data', 'Z1'), ('Risk_Data', 'Z5')):
        keys[key] = True, live[key]
    for key in (market.KEY, ('Risk_Trials', 'B8'), ('Risk_Data', 'Z12'), ('Risk_Data', 'Z13'), ('Risk_Data', 'Z14')):
        keys[key] = False, live.get(key)
    # Calc saves 15 significant digits of the decimal clock, rounding a midpoint up.
    # Formatting the binary float directly can put that midpoint on the wrong side.
    # Apply this only to the saved clock. The live time is checked against the run window.
    stamp = live.get(market.STAMP)
    clock = Context(prec=15, rounding=ROUND_HALF_UP)
    keys[market.STAMP] = False, None if stamp is None else float(clock.create_decimal(str(stamp)))
    if path:
        for address in ('B3', 'E3', 'H3', 'K3', 'L3', 'M3', 'N3'):
            keys[view.SHEET, address] = address in ('E3', 'H3'), live.get((view.SHEET, address), '' if address == 'E3' else None)
    return keys


def check_keys(cells: Mapping[Coord, Cell], expected: Expected) -> None:
    """Check the identity value, literal versus formula, and saved formula cache together."""
    for key, (formula, value) in expected.items():
        actions.check_cell(key, cells[key], value, formula=formula)


def saved(folder: Path, tag: str, live: market.Cells, *, path: bool) -> None:
    """A saved workbook from a different batch must not substitute for the checked live capture."""
    expected = saved_keys(live, path=path)
    with FormulaView(folder / f'{tag}.xlsx') as workbook:
        check_keys({k: workbook.cell(*k) for k in expected}, expected)


def snapshot(folder: Path, tag: str, areas: Sequence[str]) -> base.Snapshot:
    """Read the original sparse capture, including its empty tails."""
    return market.parse((folder / f'{tag}.txt').read_text('ascii').splitlines(), areas)


def loaded(folder: Path, inputs: PlanInputs) -> None:
    """The producer writes expected blocks. Regenerate them in scratch and leave all receipts untouched."""
    with TemporaryDirectory() as temp:
        for name in ('base-loaded.txt', 'first-loaded.txt'):
            (Path(temp) / name).write_bytes((folder / name).read_bytes())
        market.verify_loaded(Path(temp), inputs)


def artifacts(root: Path, name: str, source: Path, commands: list[str], flags: str, *,
              nightly: bool = False) -> tuple[list[str], float, float]:
    """Reject foreign candidates, scripts, extra snapshots, truncated coverage and disabled protection."""
    folder = root / 'captured'
    check_driver(root / 'profile', name, nightly=nightly)
    file = {'base': source.name, 'view': 'view.xlsm'}.get(name, 'plan.xlsm')
    if name == 'base':
        if (folder / file).read_bytes() != source.read_bytes():
            raise ValueError('The base run used a different candidate.')
    else:
        same_parts(source, folder / file)
        if (folder / file).read_bytes() != (root / file).read_bytes():
            raise ValueError(f'{name}: Calc source copy differs from the prepared plan.')
    expected = {'commands.txt', 'started.txt', 'results.txt', 'done.txt', file}
    for line in commands:
        if line.startswith('capture '):
            filename = line.split()[1] + '.txt'
            expected.add(filename)
            with (folder / filename).open(encoding='ascii') as stream:
                if stream.readline().rstrip() != flags:
                    raise ValueError(f'{name}: {filename} has unexpected protection.')
        if line.startswith(('save ', 'inputs ', 'detail ', 'reports ')):
            expected.add(line.split()[-1])
    # Some producers retain redundant expected input block files. They cannot satisfy an observation.
    found = {path.name for path in folder.iterdir() if path.suffix in ('.txt', '.xlsx', '.xlsm')}
    if name in ('market', 'view'):
        found -= {'base-expected.txt', 'first-expected.txt'}
    if expected != found:
        raise ValueError(f'{name}: missing or extra artifacts {sorted(expected ^ found)}.')
    return execution(folder, file, commands)


def calc_sessions(book: Path, root: Path) -> None:
    """Check original and one-year runs separately. Join only sessions whose inputs must be identical."""
    with FormulaView(book) as sheets:
        flags = 'protected ' + '1' * len(sheets.sheetnames)
    artifacts(root / 'base', 'base', book, base.commands(), flags)
    states = base.verify(root / 'base/captured')
    full, shorter = chunks(states['base'][1]), chunks(states['short'][1])
    if full == shorter:
        raise ValueError('A shorter projection reused the original identity.')
    del states
    with TemporaryDirectory() as temp:
        plan = Path(temp) / 'plan.xlsm'
        inputs = market.plan_copy(book, plan)
        results, start, end = artifacts(root / 'market', 'market', plan, market.commands(), flags)
        folder = root / 'market/captured'
        market.outcomes(results)
        loaded(folder, inputs)
        permitted = market.verify_live(inputs, folder, start, end)
        batches = {tag: snapshot(folder, tag, market.AREAS)[1] for tag in (*market.SAVES, 'retry')}
        if chunks(batches['first']) in (full, shorter):
            raise ValueError('A one-year projection reused a longer plan identity.')
        for tag in market.SAVES:
            saved(folder, tag, batches[tag], path=False)
        market.verify_saved(folder, permitted)

        results, start, end = artifacts(root / 'comparison', 'comparison', plan, compare.commands(market.AREAS), flags)
        folder = root / 'comparison/captured'
        compare.outcomes(results)
        compare.verify_live(inputs, folder, start, end)
        step = next(s for s in compare.STEPS if s.tag == 'market')
        agree(batches['first'], snapshot(folder, step.tag, compare.areas(step, market.AREAS))[1])

        results, start, end = artifacts(root / 'view', 'view', plan, view.commands(), flags)
        folder = root / 'view/captured'
        view.outcomes(results)
        loaded(folder, inputs)
        if (folder / 'first-loaded.txt').read_bytes() != (folder / 'fixed-loaded.txt').read_bytes():
            raise ValueError('Path replay used different typed inputs from the batch.')
        captures = {s.tag: snapshot(folder, s.tag, view.AREAS) for s in view.STEPS}
        view.verify(inputs, captures, start, end)
        agree(batches['first'], captures['first'][1])
        agree(batches['retry'], captures['rebatch'][1])
        for tag in view.SAVES:
            saved(folder, tag, captures[tag][1], path=True)
        view.verify_saved(folder)


def native_sessions(book: Path, root: Path) -> None:
    """Check all saved workbooks and compare the unchanged base identity across the two Excel runs."""
    original = root / 'native-base'
    combined = root / 'native-actions'
    controls = native_base.verify(book, original)
    if len(controls) != 5 or len(set(controls)) != 5:
        raise ValueError('Missing native-only controls.')
    manifest = native_base.read(original / 'matrix/capture.json', {})
    record = native_base.read(combined / 'receipt.json', {'build': manifest['build'], 'os': manifest['macos']})
    if record['saved'] in manifest['captures'].values():
        raise ValueError('A base snapshot cannot stand in for an independent product run.')
    counts = actions.verify(combined, short=False, buttons=False)
    if counts['market_slots'] != 595820 or counts['rank_ids'] != 3 or counts['years'] != 60:
        raise ValueError('Incomplete combined native run.')
    with FormulaView(original / 'matrix/original.xlsm') as before, FormulaView(combined / book.name) as after:
        native_keys(before, after, plan_identity(book))


def native_keys(before: FormulaView, after: FormulaView, expected: tuple[str, ...]) -> None:
    """The Excel examples have one household and different comparison requests."""
    identity = {(STATE, c + '14'): before.cell(STATE, c + '14').value for c in 'BCDEFGHI'}
    if chunks(identity) != expected:
        raise ValueError('Excel plan identity differs from the candidate inputs.')
    for col, part in zip('BCDEFGHI', expected, strict=True):
        for row in (13, 14, 104, 105):
            key = STATE, f'{col}{row}'
            for source in (before, after):
                actions.check_cell(key, source.cell(*key), part, formula=row in (13, 104))
    for row in (104, 105):
        key = STATE, f'J{row}'
        actions.check_cell(key, before.cell(*key), ''.join(compare.segments(compare.DEFAULT)), formula=row == 104)
        actions.check_cell(key, after.cell(*key), ''.join(compare.segments(actions.SETTINGS)), formula=row == 104)


_LOGICAL_CASES = tuple(f'{key}-{value}' for key in ('B5', 'B21', 'B36') for value in ('false', 'true'))
COMPARISONS = {
    'flags': _LOGICAL_CASES,
    'native-flags': _LOGICAL_CASES,
    'visible': ('texas-example', *(f'{state}-{status}' for state in ('ca', 'fl', 'tx', 'ks', 'or', 'mo')
                                    for status in ('single', 'joint')), 'active-positive'),
}


def comparison_folders(root: Path) -> dict[tuple[str, str], Path]:
    """Require one distinct capture for every named plan and each host's six logical inputs."""
    if tuple(logical.CASES) != _LOGICAL_CASES or tuple(visible.cases()) != COMPARISONS['visible']:
        raise ValueError('Comparison case definitions changed.')
    result = {}
    for lane, names in COMPARISONS.items():
        folder = root / lane
        if not folder.is_dir() or {p.name for p in folder.iterdir() if p.is_dir()} != set(names):
            raise ValueError(f'Incomplete or unexpected {lane} cases.')
        result.update({(lane, name): folder / name for name in names})
    if len({p.resolve() for p in result.values()}) != len(result):
        raise ValueError('Comparison cases must use distinct captures.')
    return result


def comparison_clock(folder: Path, limit: int) -> float:
    """Check the raw marker interval without the tolerance used to compare spreadsheet dates."""
    elapsed = ((folder / 'done.txt').stat().st_mtime_ns - (folder / 'started.txt').stat().st_mtime_ns) / 1.e9
    if not 0 <= elapsed <= limit:
        raise ValueError(f'Invalid comparison duration {elapsed} s.')
    return elapsed


def check_cleanup(line: str) -> None:
    """A valid refusal must also restore application state and update all freshness markers."""
    if any(token in line.lower() for token in ('could not be restored', 'could not refresh', 'could not be marked')):
        raise ValueError('Comparison cleanup or freshness failure.')


def plan_identity(plan: Path) -> tuple[str, ...]:
    """Rebuild all eight chunks from the regenerated plan, independently of the live capture."""
    ec = engine_context
    markers = {}
    with FormulaView(plan) as view:
        for row in range(ec.SEGMENT_FIRST_ROW, ec.SEGMENT_FIRST_ROW + 838):
            source = view.cell(STATE, f'{ec.SEGMENT_SOURCE_COLUMN}{row}').value
            if not isinstance(source, str) or '!' not in source:
                raise ValueError('Missing input identity source.')
            sheet, address = source.rsplit('!', 1)
            item = view.cell(sheet, address)
            cap = (sheet, address) == (STATE, ec.CELLS['Engine_CapCheck'])
            value = ec.segment(ec.CAP_OK if cap else item.value, formula=item.is_formula)
            if value is None:
                raise ValueError(f'Cannot encode {source}.')
            markers[f'{ec.SEGMENT_COLUMN}{row}'] = value
        if view.cell(STATE, f'{ec.SEGMENT_SOURCE_COLUMN}{row + 1}').value is not None:
            raise ValueError('Unexpected extra input identity source.')
    result = []
    for formula in ec.chunk_formulas(tuple(markers)):
        result.append(''.join(ec.CONTEXT_PREFIX if part == f'"{ec.CONTEXT_PREFIX}"' else markers[part]
                              for part in formula.split('&')))
    if len(result) != 6:
        raise ValueError('Unexpected comparison chunk count.')
    return tuple(result)


def check_base_identity(cells: market.Cells, wanted: tuple[str, ...]) -> None:
    """Reject even a consistent substitution across all four copies of the base context."""
    if chunks(cells) != wanted or any(tuple(cells[STATE, col + row] for col in 'BCDEFGHI') != wanted
                                      for row in ('13', '104', '105')):
        raise ValueError('Comparison used another household.')


def logical_excel(folder: Path, name: str, source: str, build: str) -> None:
    """Require the actual editor value, separate live and saved keys, and both leg statuses."""
    address, flag = logical.CASES[name]
    script = logical.reader(logical.native.SCRIPT.read_text())
    if (folder / 'read.applescript').read_text() != script:
        raise ValueError('Unexpected native comparison reader.')
    expected = dict(host='Excel', build=build, candidate=source, case=name,
                    plan=logical.native.digest(folder / 'plan.xlsm'), observed=logical.native_answer(address, flag))
    record = native_base.read(folder / 'verified.json', expected)
    result = record.get('result')
    if (not build or not isinstance(result, str) or not result.startswith('done|')
            or 'could not be restored' in result or 'Could not refresh' in result):
        raise ValueError(f'Incomplete native comparison at {name}.')
    check_cleanup(result)


def logical_calc(folder: Path, name: str, plan: Path, source: str, protection: str) -> None:
    """Calc imports a formula. Recheck its refusal and require the whole grid to be empty."""
    address, flag = logical.CASES[name]
    part = 'BCD'[logical.ENTRIES.index(address)]
    areas = ('?Engine_State!B2', '?Engine_State!B101', f'?Engine_State!{part}103',
             'Engine_State!B105:J105', f'?{compare.TARGET}!{address}')
    commands = [compare.PUBLIC, ' '.join(('capture', 'flag', *areas)),
                'reports Conversion_Detail 5 59 1 22 detail.txt']
    results, _, _ = artifacts(folder, 'flags', plan, commands, protection)
    line, = results
    check_cleanup(line)
    raw = folder / 'captured'
    comparison_clock(raw, 420)
    _, cells = market.parse((raw / 'flag.txt').read_text('ascii').splitlines(), areas)
    logical.require_refusal(line, cells, address, flag)
    compare.check_detail(address, {}, (raw / 'detail.txt').read_text('ascii').splitlines())
    record = native_base.read(folder / 'verified.json', dict(case=name, candidate=source, host='Calc',
                              plan=logical.native.digest(folder / 'plan.xlsm'), result=line,
                              marker=cells[STATE, part + '103']))
    if record.get('native_boolean') is not False:
        raise ValueError('Calc import is not native Excel evidence.')


def visible_calc(folder: Path, name: str, plan: Path, source: str, protection: str) -> int:
    """Reprice every visible result and all detail slots before accepting the retained session."""
    answers = visible.questions(name)
    tags = ['active', 'text', 'above', 'last'] if name == 'texas-example' else ['active']
    if list(answers) != tags:
        raise ValueError(f'{name}: selector coverage changed.')
    results, _, _ = artifacts(folder, 'visible', plan, visible.commands(answers), protection)
    raw = folder / 'captured'
    elapsed = comparison_clock(raw, 420 * len(answers))
    wanted = plan_identity(plan)
    for (tag, answer), line in zip(answers.items(), results, strict=True):
        check_cleanup(line)
        if not line.startswith(f'{compare.PUBLIC} -> done|'):
            raise ValueError(f'{name} {tag}: {line}')
        visible.population.check_zero_notice(line, answer.zeros if tag == 'active' else [])
        _, cells = market.parse((raw / f'{tag}.txt').read_text('ascii').splitlines(), visible.AREAS)
        check_base_identity(cells, wanted)
        visible.check(answer, cells, (raw / f'{tag}-detail.txt').read_text('ascii').splitlines())
    witness = native_base.read(folder / 'verified.json', dict(
        name=name, source=source, detail_slots=len(answers) * 1210,
        selectors={tag: list(answer.request) for tag, answer in answers.items()}))
    runtime = witness.get('elapsed')
    if type(runtime) not in (int, float) or not 0 < runtime <= 420 * len(answers) or runtime + 1 < elapsed:
        raise ValueError('Visible comparison duration disagrees with its budget or markers.')
    return len(answers)


def comparison_sessions(book: Path, root: Path) -> dict[str, int]:
    """Regenerate disposable inputs, compare their package contents and replay the host evidence."""
    source = logical.native.digest(book)
    build = native_base.read(root / 'native-base/matrix/capture.json', {})['build']
    protection = 'protected ' + ''.join('1' if v else '0' for v in visible.population.saved.read_protection(book).values())
    counts = dict.fromkeys(COMPARISONS, 0)
    cases = visible.cases()
    for (lane, name), folder in comparison_folders(root).items():
        with TemporaryDirectory() as temp:
            plan = Path(temp) / 'plan.xlsm'
            if lane == 'visible':
                visible.write_values(book, plan, cases[name])
                counts[lane] += visible_calc(folder, name, plan, source, protection)
            else:
                logical.prepare(book, plan, *logical.CASES[name])
                if lane == 'flags':
                    logical_calc(folder, name, plan, source, protection)
                else:
                    same_parts(plan, folder / 'plan.xlsm')
                    logical_excel(folder, name, source, build)
                counts[lane] += 1
    return counts


def verify(book: Path, root: Path, reader: Path | None = None) -> dict[str, int]:
    """Resolve all required capture roots before undertaking the more expensive offline replay."""
    counts = inventory()
    reader = reader or root / 'reader'
    groups = [reader / f'group-{i}' for i in range(4)]
    roots = [root / name for name in counts] + groups
    if any(not p.is_dir() for p in roots) or len({p.resolve() for p in roots}) != len(roots):
        raise ValueError('Distinct base, market, comparison, view, native-base, native-actions and four reader folders required.')
    if set(reader.glob('group-*')) != set(groups):
        raise ValueError('Unexpected reader groups.')
    before = sha256(book.read_bytes()).digest()
    if before != sha256(candidate.candidate(build=False).read_bytes()).digest():
        raise ValueError('Different cached candidate.')
    native_sessions(book, root)
    for group in groups:
        check_driver(group / 'profile', 'reader')
    checked = readers.collect(book, groups)
    if checked['unmatched'] or checked['probes'] != 62:
        raise ValueError('Incomplete reader evidence.')
    calc_sessions(book, root)
    additional = comparison_sessions(book, root)
    if before != sha256(book.read_bytes()).digest():
        raise ValueError('Candidate changed during replay.')
    return {**counts, 'reader': checked['probes'], **additional}
