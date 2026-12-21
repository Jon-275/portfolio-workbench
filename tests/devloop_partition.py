"""Preflight for cold Devloop partitions. Never read or write Devloop records.

From the repository root, set ENGINE_PARITY_REQUIRE_CALC=1 and (for K7a)
ENGINE_MARKET_MUTANTS=1. Use the main venv and a new external round directory.

    python -I -B tests/devloop_partition.py run cp3-k6b DIR first
    python -I -B tests/devloop_partition.py run cp3-k6b DIR audit
    python -I -B tests/devloop_partition.py run cp3-k6b DIR rest
    python -I -B tests/devloop_partition.py verify cp3-k6b DIR

Each part runs cold in one isolated interpreter. First claims the directory.
Each later part requires all earlier receipts. An interrupted or failed attempt
leaves its files for inspection and requires a fresh round. Offline verification
checks host files without launching Calc. Keep the printed hashes independently.
For an actual gate round, call verify(task, folder, gate=True, final=...) with
the final receipt digest archived from the successful Devloop command log.
"""
from __future__ import annotations

import argparse
from hashlib import file_digest, sha256
import json
import os
from pathlib import Path
import platform
import re
from shutil import which
import subprocess
import sys
import time
from typing import Any
import unittest
import uuid

ROOT = Path(__file__).resolve().parents[1]
if __name__ == '__main__':
    sys.path[:0] = [str(ROOT / name) for name in ('tools', 'tests')]

import engine_parity as parity
from devloop_selection import RequiredSuite, cases, choose

Record = dict[str, Any]
PYTHON = '/Users/jon/Documents/projects/financial-model/.venv/bin/python'
MODULES = {
    'cp3-k6b': ('test_engine_ledger_parity',),
    'cp3-k7a': ('test_engine_sum_sites', 'test_engine_market_refusals', 'test_engine_market_parity'),
}
# Fixed method IDs, including inherited cases. No discovery-index or substring selectors.
GROUPS = {
    'cp3-k6b': {
        'first': (
            'test_engine_ledger_parity.LedgerParity.test_all_base_ledgers',
        ),
        'audit': (
            'test_engine_ledger_parity.LedgerParity.test_audit_path_inputs',
        ),
        'rest': (
            'test_engine_ledger_parity.LedgerParity.test_closed_window_table',
            'test_engine_ledger_parity.LedgerParity.test_context_vectors',
            'test_engine_ledger_parity.LedgerParity.test_injected_report_reasons',
            'test_engine_ledger_parity.LedgerParity.test_input_mode_recovery',
            'test_engine_ledger_parity.LedgerParity.test_one_cent_spending_steps',
            'test_engine_ledger_parity.LedgerParity.test_product_projection_constants',
            'test_engine_ledger_parity.LedgerParity.test_raw_expenses',
            'test_engine_ledger_parity.LedgerParity.test_real_base_blocks',
            'test_engine_ledger_parity.LedgerParity.test_registered_rows',
            'test_engine_ledger_parity.LedgerParity.test_resolved_plan_and_law',
            'test_engine_ledger_parity.LedgerParity.test_review_and_state_refusal_precedence',
            'test_engine_ledger_parity.LedgerParity.test_review_prefix_and_restart',
        ),
    },
    'cp3-k7a': {
        'first': (
            'test_engine_sum_sites.SumSites.test_a_missing_site_is_found',
            'test_engine_sum_sites.SumSites.test_a_textual_sum_is_not_a_site',
            'test_engine_sum_sites.SumSites.test_every_site_is_mapped_and_every_mapped_site_exists',
            'test_engine_sum_sites.SumSites.test_the_report_sites_are_counted',
            'test_engine_market_refusals.MarketRefusals.test_a_new_raise_is_found',
            'test_engine_market_refusals.MarketRefusals.test_each_k7a_refusal_is_met_by_its_setting',
            'test_engine_market_refusals.MarketRefusals.test_every_raise_has_an_owner',
            'test_engine_market_refusals.MarketRefusals.test_every_refused_setting_names_a_mapped_message',
            'test_engine_market_refusals.MarketRefusals.test_horizon_refusals_before_path_generation',
            'test_engine_market_parity.BatchOrder.test_execution_order_and_storage_positions',
            'test_engine_market_parity.BatchOutcomes.test_review_precedence_and_invalid_transitions',
            'test_engine_market_parity.FixedRanking.test_fixed_codes_match_python_at_all_three_positions',
            'test_engine_market_parity.HostMathInLibreOffice.test_every_host_math_class_equals_python',
        ),
        'mutants': (
            'test_engine_market_parity.MarketRuns.test_each_planted_defect_ends_as_the_table_says',
        ),
        'paths': (
            'test_engine_market_parity.MarketRuns.test_every_refusal_equals_python',
            'test_engine_market_parity.MarketRuns.test_fsum_and_every_constant_equal_python',
            'test_engine_market_parity.MarketRuns.test_market_batch_equals_python_end_state',
            'test_engine_market_parity.MarketRuns.test_paths_equal_python_but_the_random_returns',
            'test_engine_market_parity.MarketRuns.test_random_returns_equal_python',
            'test_engine_market_parity.MarketRuns.test_random_returns_equal_python_under_the_ruled_forms',
            'test_engine_market_parity.MarketRuns.test_words_equal_the_record',
        ),
        'rest': (
            'test_engine_market_parity.PairWitness.test_optimized_batch_has_both_guardrail_branches',
            'test_engine_market_parity.PairedBatch.test_independent_full_batches_with_and_without_substitution',
            'test_engine_market_parity.PairedBatch.test_preflight_and_between_legs',
            'test_engine_market_parity.PythonSide.test_each_planted_defect_is_defined_against_the_modules_as_written',
            'test_engine_market_parity.PythonSide.test_the_constants_are_python_s_literals',
            'test_engine_market_parity.PythonSide.test_the_harness_holds_the_field_digests_and_codes',
            'test_engine_market_parity.PythonSide.test_the_paths_hold_python_s_places_codes_and_counts',
            'test_engine_market_parity.PythonSide.test_the_review_edges_hold_what_their_names_say',
            'test_engine_market_parity.PythonSide.test_the_workbook_rank_position_agrees_with_python_ranks',
            'test_engine_market_parity.RankedAudit.test_fresh_ranked_funding_rows',
            'test_engine_market_parity.RankedAudit.test_ranked_audit_failure_recovery',
            'test_engine_market_parity.ReferenceBatch.test_actual_run_and_reruns_without_reuse',
            'test_engine_market_parity.ReferenceBatch.test_batch_diagnostics_and_reloads',
        ),
    },
}


def require(condition: bool, message: str) -> None:
    """Refuse malformed, ambiguous or incomplete evidence even under optimized Python."""
    if not condition:
        raise ValueError(message)


def flags(task: str, part: str) -> None:
    """Allow only the complete parent population and one of its fixed parts."""
    require(task in GROUPS and part in GROUPS[task], 'Unknown task or part.')
    require(parity.calc_required() and os.environ.get('FM_FOCUSED', '0') == '0',
            'Require Calc with no focus selector.')
    if task == 'cp3-k7a':
        require(os.environ.get('ENGINE_MARKET_MUTANTS') == '1', 'Enable market mutants before import.')


def select(task: str, part: str) -> RequiredSuite:
    """Load each module once and preserve unittest fixture grouping and exact order."""
    flags(task, part)
    loader = unittest.TestLoader()
    inventory = list(cases(loader.loadTestsFromNames(MODULES[task])))
    require(not loader.errors, f'Loader errors: {loader.errors}')
    if task == 'cp3-k7a':
        import test_engine_market_parity as market
        require(market.MUTANTS_WANTED and len(market.MUTANTS) == 18, 'Wrong market mutation inventory.')
    groups = GROUPS[task]
    require(tuple(case.id() for case in inventory) == sum(groups.values(), ()),
            'The full unittest inventory changed.')
    selected, omitted = choose(inventory, groups[part])
    complement = tuple(name for key, names in groups.items() if key != part for name in names)
    require(tuple(omitted) == complement, 'Wrong complement.')
    return RequiredSuite(selected)


def encode(value: Any) -> bytes:
    """Produce one unambiguous ASCII record, including exact types and no NaN."""
    return (json.dumps(value, sort_keys=True, separators=(',', ':'), allow_nan=False) + '\n').encode('ascii')


def digest(path: Path) -> str:
    """Identify the bytes actually read."""
    with path.open('rb') as src:
        return file_digest(src, 'sha256').hexdigest()


def calc_files(launcher: Path) -> dict[str, str]:
    """On Mac bind both the Homebrew launch script and the application it executes."""
    host = launcher
    if sys.platform == 'darwin':
        with launcher.open('rb') as src:
            header = src.read(4096)
        if header.startswith(b'#!'):
            target = re.fullmatch(rb'#!/bin/bash\nexec "(/[^"$`\\\r\n]+/soffice)" +"\$@"\n?', header)
            if target is None or len(header) == 4096:
                raise ValueError('Unknown Mac launcher. Set SOFFICE_BIN to the application executable.')
            host = Path(os.fsdecode(target[1])).resolve(strict=True)
        libs = host.parent.parent / 'Frameworks'
        files = (launcher, host, libs / 'libmergedlo.dylib', libs / 'libsclo.dylib')
        return {str(p): digest(p) for p in files}
    files = (host, host.with_name('soffice.bin'), host.with_name('libmergedlo.so'), host.with_name('libsclo.so'))
    return {str(p): digest(p) for p in files}


def identity() -> Record:
    """Bind both attempts and replay to the same clean checkout, producer and executable files."""
    def git(*args: str) -> str:
        """Read the revision and check for untracked, modified and staged changes."""
        return subprocess.check_output(['git', *args], cwd=ROOT, text=True).strip()

    require(sys.executable == PYTHON and sys.version_info[:2] == (3, 12), 'Use the main 3.12 venv.')
    require(Path.cwd() == ROOT and git('rev-parse', '--show-toplevel') == str(ROOT), 'Wrong working directory.')
    require(not git('status', '--porcelain', '--untracked-files=all'), 'Dirty producer checkout.')
    commit, tree = git('rev-parse', 'HEAD', 'HEAD^{tree}').splitlines()
    files = ('tests/devloop_partition.py', 'tests/devloop_selection.py', 'tests/engine_parity.py',
             '.devloop/tasks.json', *(f'tests/{m}.py' for names in MODULES.values() for m in names))
    producer = {name: digest(ROOT / name) for name in files}
    for name, stamp in producer.items():
        raw = subprocess.check_output(['git', 'show', f'HEAD:{name}'], cwd=ROOT)
        require(sha256(raw).hexdigest() == stamp, f'Unexpected producer bytes in {name}.')
    executable = which(parity.SOFFICE) if parity.SOFFICE else None
    if not executable:
        raise ValueError('Missing Calc executable.')
    binaries = calc_files(Path(executable).resolve(strict=True))
    return dict(commit=commit, tree=tree, producer=producer, calc=binaries, machine=platform.machine(),
                python=digest(Path(sys.executable)), version=sys.version, os=platform.platform(),
                loader=sha256(encode(parity.loader_sources())).hexdigest())


class Tracked(unittest.TextTestResult):
    """Record actual transitions, independent of the preselected ID list."""

    def startTest(self, test: unittest.TestCase) -> None:
        """Record entry before any test setup."""
        super().startTest(test)
        print('\n@case start', test.id(), flush=True)

    def addSuccess(self, test: unittest.TestCase) -> None:
        """Only the successful result callback may report a pass."""
        super().addSuccess(test)
        print('\n@case success', test.id(), flush=True)

    def stopTest(self, test: unittest.TestCase) -> None:
        """Record exit even for a failing test."""
        super().stopTest(test)
        print('\n@case stop', test.id(), flush=True)


def worker(request: Record) -> None:
    """Run one cold suite. Emit completion only after the entire fixture lifecycle."""
    task, part = request['task'], request['part']
    require(identity() == request['identity'], 'Producer changed before execution.')
    suite = select(task, part)
    host = parity.soffice_version()
    require(host.startswith('LibreOffice ') and len(host.splitlines()) == 1, 'Missing Calc version.')
    print('@case run', sha256(encode(request)).hexdigest(), host, flush=True)
    result = unittest.TextTestRunner(stream=sys.stdout, verbosity=0, resultclass=Tracked).run(suite)
    require(result.wasSuccessful() and not result.skipped and not result.expectedFailures and
            result.testsRun == len(GROUPS[task][part]), 'Incomplete or failed suite.')
    require(identity() == request['identity'], 'Producer changed during execution.')
    print('@case complete', result.testsRun, flush=True)


def launch(path: Path, request: Record) -> int:
    """Capture a fresh worker's stdout, stderr and real process exit status."""
    with path.open('xb') as raw:
        completed = subprocess.run([PYTHON, '-I', '-B', '-u', __file__, '_worker'], cwd=ROOT,
                                   input=encode(request), stdout=raw, stderr=subprocess.STDOUT)
        raw.flush()
        os.fsync(raw.fileno())
    return completed.returncode


def check_log(data: bytes, request: Record, elapsed_ns: int) -> str:
    """Reconstruct all expected result callbacks in order and require final cleanup."""
    lines = data.decode('utf8').splitlines()
    events = [line for line in lines if line.startswith('@case ')]
    expected = GROUPS[request['task']][request['part']]
    prefix = '@case run ' + sha256(encode(request)).hexdigest() + ' '
    require(bool(events) and events[0].startswith(prefix), 'Wrong request.')
    host = events[0][len(prefix):]
    require(re.fullmatch(r'LibreOffice [0-9]+(?:\.[0-9]+){3} [0-9a-f]{40}', host) is not None,
            'Missing or malformed Calc build.')
    noun = 'test' if len(expected) == 1 else 'tests'
    summaries = [line for line in lines if line.startswith(('Ran ', 'OK', 'FAILED', 'ERROR:', 'FAIL:'))]
    require(len(summaries) == 2 and summaries[-1] == 'OK' and
            re.fullmatch(rf'Ran {len(expected)} {noun} in [0-9]+\.[0-9]{{3}}s', summaries[0]) is not None,
            'Unexpected unittest summary.')
    transitions = [f'@case {event} {name}' for name in expected for event in ('start', 'success', 'stop')]
    trailer = [f'@case complete {len(expected)}', f'@case exit 0 elapsed_ns {elapsed_ns}']
    require(events[1:] == transitions + trailer and lines[-5:] == [summaries[0], '', 'OK', *trailer],
            'Incomplete, reordered or duplicate test results.')
    return host


def inventory(folder: Path, names: set[str]) -> None:
    """Reject stray attempts, symbolic links and absent files."""
    require(folder.is_dir() and not folder.is_symlink(), f'Wrong directory: {folder}')
    children = list(folder.iterdir())
    require({p.name for p in children} == names and not any(p.is_symlink() for p in children),
            f'Unexpected inventory at {folder}.')


def request_for(task: str, part: str, source: Record, token: str, prior: str, gate: bool) -> Record:
    """Bind each part to a unique round and its immediate predecessor."""
    require(isinstance(token, str) and re.fullmatch('[0-9a-f]{32}', token) is not None, 'Bad round ID.')
    return dict(task=task, part=part, identity=source, token=token, prior=prior, gate=gate, schema=3)


def receipt(path: Path, request: Record, elapsed_ns: int) -> Record:
    """Rebuild a receipt from the worker transcript and the independent inventory."""
    require(type(elapsed_ns) is int and elapsed_ns > 0, 'Invalid duration.')
    log = path / 'raw.log'
    require(log.is_file() and not log.is_symlink(), 'Missing raw output.')
    raw = log.read_bytes()
    host = check_log(raw, request, elapsed_ns)
    if request['gate']:
        # Check the same bytes we are hashing, on the current run and every subsequent replay.
        from devloop_partition_gate import HOST, population
        require(host == HOST, 'Wrong host build.')
        population(request['task'], request['part'], raw.decode('utf8').splitlines())
    return dict(request=request, host=host, raw=sha256(raw).hexdigest(), elapsed_ns=elapsed_ns,
                ids=GROUPS[request['task']][request['part']], exit=0)


def pin(record: Record) -> str:
    """Preflight binds workers. A gate additionally binds successful wrapper checks and timing."""
    data = record['complete'] if record['request']['gate'] else record
    return sha256(encode(data)).hexdigest()


def replay(folder: Path, task: str, source: Record, parts: tuple[str, ...], gate: bool) -> list[Record]:
    """Only finalized predecessors may seed a later worker or enter verification."""
    return _read(folder, task, source, parts, gate, pending=False)


def _read(folder: Path, task: str, source: Record, parts: tuple[str, ...], gate: bool, *,
          pending: bool) -> list[Record]:
    """Only the worker just run by this process may still lack its enclosing wrapper's approval."""
    require(parts == tuple(GROUPS[task])[:len(parts)], 'Out-of-order partition.')
    inventory(folder, set(parts))
    previous = ''
    records: list[Record] = []
    for part in parts:
        path = folder / part
        finalized = gate and not (pending and part == parts[-1])
        inventory(path, {'raw.log', 'receipt.json'} | ({'complete.json'} if finalized else set()))
        data = (path / 'receipt.json').read_bytes()
        saved = json.loads(data)
        token = (records[0] if records else saved)['request']['token']
        request = request_for(task, part, source, token, previous, gate)
        rebuilt = receipt(path, request, saved['elapsed_ns'])
        require(encode(rebuilt) == data, 'Receipt or raw transcript changed.')
        require(not records or records[0]['host'] == rebuilt['host'], 'Changed Calc version.')
        if finalized:
            from devloop_partition_gate import complete
            marker = path / 'complete.json'
            require(marker.is_file() and not marker.is_symlink(), 'Missing gate completion.')
            payload = marker.read_bytes()
            verified = complete(rebuilt, json.loads(payload)['elapsed_ns'])
            require(encode(verified) == payload, 'Invalid gate completion.')
            rebuilt['complete'] = verified
        records.append(rebuilt)
        if finalized or not gate:
            previous = pin(rebuilt)
    return records


def run(task: str, folder: Path, part: str, *, previous: str | None = None) -> Record:
    """Claim a fresh slot. Never reuse a stopped attempt or a prior successful result."""
    require(task in GROUPS and part in GROUPS[task], 'Unknown task or part.')
    require(folder.is_absolute() and ROOT not in (folder.resolve(), *folder.resolve().parents),
            'Choose an absolute directory outside the checkout.')
    start = time.monotonic_ns()
    source = identity()
    gate = previous is not None
    parts = tuple(GROUPS[task])
    prefix = parts[:parts.index(part)]
    if not prefix:
        require(not previous, 'Unexpected prior pin.')
        folder.mkdir()
    records = replay(folder, task, source, prefix, gate)
    token = records[0]['request']['token'] if records else uuid.uuid4().hex
    prior = pin(records[-1]) if records else ''
    require(not gate or prior == previous, 'Missing or incorrect predecessor pin.')
    request = request_for(task, part, source, token, prior, gate)
    path = folder / part
    path.mkdir()
    log = path / 'raw.log'
    status = launch(log, request)
    require(status == 0, f'Worker failed with exit {status}. See {log}.')
    require(identity() == source, 'Changed checkout or runner.')
    elapsed = time.monotonic_ns() - start
    require(log.is_file() and not log.is_symlink(), 'Missing worker log.')
    with log.open('ab') as raw:
        raw.write(f'@case exit {status} elapsed_ns {elapsed}\n'.encode('ascii'))
        raw.flush()
        os.fsync(raw.fileno())
    recorded = receipt(path, request, elapsed)
    require(not records or records[0]['host'] == recorded['host'], 'Changed Calc version.')
    with (path / 'receipt.json').open('xb') as dst:
        dst.write(encode(recorded))
        dst.flush()
        os.fsync(dst.fileno())
    checked = _read(folder, task, source, (*prefix, part), gate, pending=gate)
    require(checked[-1] == recorded, 'Changed worker during verification.')
    if gate:
        return dict(records=checked, acceptance=False)
    return dict(part=part, tests=len(recorded['ids']), receipt=pin(recorded), elapsed_ns=elapsed, acceptance=False)


def verify(task: str, folder: Path, *, gate: bool = False, final: str | None = None) -> Record:
    """Check exact ordered coverage against the complete round. Never start or retry a host."""
    require(task in GROUPS, 'Unknown task.')
    source = identity()
    records = replay(folder, task, source, tuple(GROUPS[task]), gate)
    require(final == (pin(records[-1]) if gate else None), 'Need the final approved digest for gate replay only.')
    require(identity() == source, 'Changed checkout or runner.')
    return summary(task, source, records)


def summary(task: str, source: Record, records: list[Record]) -> Record:
    """Require the complete population and report wrapper timing on the acceptance route."""
    ids = [name for record in records for name in record['ids']]
    require(len(set(ids)) == len(ids) == (14 if task == 'cp3-k6b' else 34), 'Incomplete coverage.')
    seconds = [r['complete']['need_s'] if r['request']['gate']
               else (3 * r['elapsed_ns'] + 1_999_999_999) // 2_000_000_000 for r in records]
    return dict(task=task, commit=source['commit'], tests=len(ids), timeout_s=seconds,
                split_again=max(seconds) > 3600, host=records[0]['host'], acceptance=False,
                receipts=[pin(r) for r in records])


def main() -> None:
    """Accept task keys and part keys only. Never accept arbitrary unittest names."""
    require(sys.flags.isolated and sys.dont_write_bytecode and not sys.flags.optimize, 'Use python -I -B.')
    if sys.argv[1:] == ['_worker']:
        worker(json.load(sys.stdin))
        return
    parser = argparse.ArgumentParser(description=__doc__, allow_abbrev=False)
    parser.add_argument('action', choices=('run', 'verify'))
    parser.add_argument('task', choices=tuple(GROUPS))
    parser.add_argument('folder', type=Path)
    parser.add_argument('part', nargs='?', choices=sorted({p for parts in GROUPS.values() for p in parts}))
    args = parser.parse_args()
    if (args.action == 'run') != bool(args.part):
        parser.error('Only run requires a part.')
    if args.part:
        flags(args.task, args.part)
    result = run(args.task, args.folder, args.part) if args.part else verify(args.task, args.folder)
    print(json.dumps(result, sort_keys=True))


if __name__ == '__main__':
    main()
