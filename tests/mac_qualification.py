"""Capture the first-open example and restore its original plan in one Excel for Mac session.

Use the signed-off build information supplied by the release auditor. Only a
disposable copy is opened. The raw captures can be compared again without Excel.
"""
from __future__ import annotations

import argparse
from hashlib import sha256
import json
from itertools import zip_longest
from math import isfinite
from pathlib import Path

from openpyxl.utils.cell import get_column_letter

from base_population import price
from cutover.mac_publication import change_plan, compare_ledger, live_ledger, read_blocks, require_transition
from cutover.shipped_ledger import inspect_example, require_cell
from engine_state_mac import Excel, excel_build
from example_values import host_key, verify_empty_results
from excel_session import copy_new, discard_working_copy, excel_working_copy
from input_order import ENTRIES
from engine_fixture_workbook import read_protection
from native_base_plan import module_changes, protection_flags, read_modules, session
from native_transactions import Guarded
from package_macro import verify_engine_candidate
from risk_engine.plan_inputs import load_plan_inputs
from workbook_evidence import digest, read_json, write_json
from xlsx_read import Workbook


def first_open(status: str, raw: list) -> dict:
    """Extract both rows of input text and require all optional outputs to be unrun."""
    shape, contexts, key, grid, empty = raw
    live, stored = contexts
    if (len(key) != 1 or len(key[0]) != 7 or len(grid) != 55 or any(len(row) != 22 for row in grid)
            or any(cell not in (None, '') for row in key + grid for cell in row)
            or empty[0][0] is not True):
        raise ValueError('The comparison or market still contains results.')
    base, comparison, market, path = status.split('|')[:4]
    return dict(base=base, comparison=comparison, market=market, path=path, live=live, stored=stored,
                equal=live == stored, comparison_blanks=1210, market_empty=True,
                shape=[None if value == '' else value for value, in shape])


def verify_open(record: dict, expected: list[str]) -> None:
    """Diagnose the first differing input character, including a missing suffix."""
    for key in ('live', 'stored'):
        chunks = record.get(key)
        if not expected or not isinstance(chunks, list) or len(chunks) != len(expected):
            raise ValueError(f'Incomplete {key} context.')
        for index, (left, right) in enumerate(zip(chunks, expected, strict=True), 1):
            if not isinstance(left, str) or not left or not isinstance(right, str):
                raise ValueError(f'Invalid {key} block {index}.')
            if left != right:
                at = next(i for i, (x, y) in enumerate(zip_longest(left, right), 1) if x != y)
                raise ValueError(f'Different {key} block {index}, character {at}.')
    if (record != dict(base='current', comparison='none', market='none', path='none',
                       live=expected, stored=expected, equal=True, comparison_blanks=1210,
                       market_empty=True, shape=[None, None, 61, 35, 95])
            or record['equal'] is not True or record['market_empty'] is not True):
        raise ValueError('Incomplete first-open evidence or unexpected plan state.')


def _source(book: Path, approved: dict) -> tuple[list[str], dict]:
    """Require the owner Mac and read the build identity from the untouched workbook."""
    snapshot = inspect_example(book)
    stamp = snapshot['stamp']
    if (stamp['status'] != 'owner Mac' or stamp['host_key'] != host_key()
            or stamp['host_key'].get('machine') != 'arm64' or not stamp['host_key'].get('macos')):
        raise ValueError('A development build cannot qualify the release.')
    verify_engine_candidate(book)
    verify_empty_results(book)
    modules = {name: sha256(text.encode()).hexdigest() for name, text in read_modules(book).items()}
    observed = dict(stamp=stamp, sha256=snapshot['sha256'], modules=modules)
    if observed != approved:
        raise ValueError('Use the reviewed owner build and source modules.')
    with Workbook(book) as package:
        state = package['Engine_State']
        width = state['B5'].value
        if type(width) is not int or not 1 <= width < 16384:
            raise ValueError('Unexpected base context width.')
        chunks = [state[get_column_letter(i) + '14'].value for i in range(2, 2 + width)]
    models = {age: price(load_plan_inputs(book, overrides={'Plan Inputs': {ENTRIES['D53']: age}}))[0]
              for age in (93, 95)}
    return chunks, models


def _complete(result: dict) -> None:
    """Fail immediately after an incomplete or changed export, before another action."""
    if result['positions'] != 58_968 or result['differences'] != 0:
        raise ValueError(f'Base values differ: {result}')


def require_build(actual: str, expected: str) -> None:
    """Stop before the first product action on an unapproved build."""
    if not expected or actual != expected:
        raise ValueError('Unexpected Excel build for release qualification.')


def require_saved_state(book: Workbook, chunks: list[str]) -> None:
    """Read saved status and context caches directly, before any reopen can change them."""
    state = {'B2': 'current', 'B5': len(chunks), 'B6': None, 'B7': None,
             'B8': 61, 'B9': 35, 'B10': 95, 'B101': 'current'}
    for index, text in enumerate(chunks, 2):
        for row in (13, 14):
            state[f'{get_column_letter(index)}{row}'] = text
    for sheet, fields in [('Engine_State', state), ('Risk_Data', {'Z1': 'none'}), ('Path_Ledger', {'H3': 'none'})]:
        for address, expected in fields.items():
            cell = book[sheet][address]
            if cell.data_type == 'e' or isinstance(cell.value, bool) or cell.value != expected:
                raise ValueError(f'Saved {sheet}!{address} differs from the restored plan.')


def capture(book: Path, folder: Path, approved: dict, expected_build: str) -> None:
    """Collect exact values at first open, on both product actions and after a save and reopen."""
    chunks, models = _source(book, approved)
    pid = Excel().pid()
    if not pid:
        raise ValueError('Start an empty Excel for Mac session.')
    folder.mkdir(parents=True)
    working = excel_working_copy('portfolioworkbench-model.xlsm')
    copy_new(book, working)
    excel = Guarded(pid, working)
    with session(excel, working, owner=pid, pinned=approved['sha256']) as trial:
        build = excel_build(trial.opened)
        require_build(build, expected_build)
        settings = trial.call('settings')
        observed = trial.call('observe')
        context = f'B13:{get_column_letter(1 + len(chunks))}14'
        raw = read_blocks(trial, ['Engine_State', context, 'Engine_State', 'B105:H105',
                                  'Conversion Detail', 'A5:V59', 'Risk_Data', 'Z45:Z46'], folder / 'open.json')
        opening = first_open(observed, raw)
        verify_open(opening, chunks)
        _complete(live_ledger(trial, models[95], folder / 'initial.json'))
        for age in (93, 95):
            result = change_plan(trial, models[age], end_age=age, output=folder / f'live-{age}.json', product=True)
            write_json(folder / f'plan-{age}.json', result)
            _complete(result['ledger'])
        if Excel().call('save', working) != 'saved' or trial.call('saved') != 'saved':
            raise ValueError('Excel did not confirm the restored plan save.')
        copy_new(working, folder / 'saved.xlsm')
    with Workbook(folder / 'saved.xlsm') as stored:
        require_saved_state(stored, chunks)
        saved_hash = stored.package_sha256()
    with session(excel, working, owner=pid, pinned=saved_hash) as trial:
        if excel_build(trial.opened) != build or not settings or trial.call('settings') != settings:
            raise ValueError('The Excel build, settings or protection changed on reopen.')
        reopened = trial.call('observe')
        _complete(live_ledger(trial, models[95], folder / 'reopened.json'))
    if digest(book) != approved['sha256'] or digest(working) != saved_hash:
        raise ValueError('The original or reopened file changed.')
    discard_working_copy(working)
    write_json(folder / 'session.json', dict(excel_build=build, observed=observed, reopened=reopened,
                                              source=approved, saved_sha256=saved_hash, first_open=opening))


def verify(book: Path, folder: Path, approved: dict, build: str) -> dict:
    """Reconstruct the base receipt from the private files, independently of the session summary."""
    chunks, models = _source(book, approved)
    info = read_json(folder / 'session.json')
    if not build or info['excel_build'] != build or info['source'] != approved:
        raise ValueError('Unexpected source or Excel build.')

    def raw(name: str) -> list:
        """Read a Value2 capture without any conversion to display precision."""
        return json.loads((folder / name).read_bytes())

    opening = first_open(info['observed'], raw('open.json'))
    verify_open(opening, chunks)
    if info['first_open'] != opening or info['reopened'].split('|')[:4] != ['current', 'current', 'none', 'none']:
        raise ValueError('First-open or restored statuses disagree.')
    for tag in ('initial', 'reopened'):
        _complete(compare_ledger(models[95], raw(tag + '.json')))
    seconds = []
    for age in (93, 95):
        record = read_json(folder / f'plan-{age}.json')
        result = compare_ledger(models[age], raw(f'live-{age}.json'))
        _complete(result)
        duration = record['seconds']
        if (result != record['ledger'] or record['end_age'] != age or type(duration) not in (int, float)
                or not isfinite(duration) or duration <= 0):
            raise ValueError('Incomplete product calculation.')
        require_transition(record['outcome'], record['phases'], record['live'],
                           result['shape'][4], result['shape'][2], end_age=age)
        seconds.append(duration)
    saved = folder / 'saved.xlsm'
    if digest(saved) != info['saved_sha256'] or digest(book) != approved['sha256']:
        raise ValueError('Changed saved calculation or original file.')
    if (module_changes(read_modules(book), read_modules(saved))
            or protection_flags(read_protection(book)) != protection_flags(read_protection(saved))):
        raise ValueError('The saved workbook changed the engine or sheet protection.')
    if load_plan_inputs(book) != load_plan_inputs(saved):
        raise ValueError('The saved workbook did not restore the entered plan.')
    with Workbook(saved) as restored:
        require_saved_state(restored, chunks)
        for (sheet, row, column), expected in models[95].cells.items():
            require_cell(sheet, restored[sheet][f'{column}{row}'], expected)
    return dict(source=approved, excel_build=build, first_open=opening, positions=58_968,
                differences=0, elapsed_seconds=seconds, saved_sha256=info['saved_sha256'])


def main() -> None:
    """Capture once and verify offline. Write the base receipt only on a complete match."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('action', choices=('capture', 'verify'))
    parser.add_argument('book', type=Path)
    parser.add_argument('folder', type=Path)
    parser.add_argument('approved', type=Path, help='Reviewed owner build record with stamp, sha256 and modules')
    parser.add_argument('excel_build', help='Exact approved CFBundleVersion')
    args = parser.parse_args()
    source = read_json(args.approved)
    if args.action == 'capture':
        capture(args.book, args.folder, source, args.excel_build)
    report = verify(args.book, args.folder, source, args.excel_build)
    if args.action == 'capture':
        write_json(args.folder / 'base.json', report)
    elif read_json(args.folder / 'base.json') != report:
        raise ValueError('The recorded base receipt differs from its observations.')
    print(f"Excel {report['excel_build']} matched {report['positions']:,} base positions.")


if __name__ == '__main__':
    main()
