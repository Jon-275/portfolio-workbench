"""Acceptance of complete cold runs on the registered ledger and generator routes.

Set ENGINE_PARTITION_TASK to the Devloop ID and ENGINE_PARTITION_ROOT to an existing
external directory for this attempt. On each subsequent invocation supply the
previous successful Devloop log's receipt digest in ENGINE_PARTITION_PREVIOUS.
That pin covers complete.json. A worker receipt.json alone is never sufficient.
Preserve the original logs and receipts independently of the writable round folder.
"""
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import shlex
import time
import unittest

import devloop_partition as dp
from devloop_partition import require

ROUTES = {
    ('cp3-k6b', 'first'): ('cp3-k6b-base', 'test_devloop_k6b_base'),
    ('cp3-k6b', 'audit'): ('cp3-k6b-audit', 'test_devloop_k6b_audit'),
    ('cp3-k6b', 'rest'): ('cp3-k6b', 'test_devloop_k6b_rest'),
    ('cp3-k7a', 'first'): ('cp3-k7a-generator', 'test_devloop_k7a_generator'),
    ('cp3-k7a', 'mutants'): ('cp3-k7a-mutants', 'test_devloop_k7a_mutants'),
    ('cp3-k7a', 'paths'): ('cp3-k7a-paths', 'test_devloop_k7a_paths'),
    ('cp3-k7a', 'rest'): ('cp3-k7a', 'test_devloop_k7a_rest'),
}
HOST = 'LibreOffice 26.8.3.1 082986e0cae7a351ff1aec9515dba3c453aec5c0'


def budget(elapsed_ns: int, limit: int) -> int:
    """Require room for the entire invocation at 1.5 times cold elapsed time."""
    require(type(limit) is int and 0 < limit <= 3600 and type(elapsed_ns) is int and elapsed_ns > 0,
            'Invalid task clock.')
    need = (3 * elapsed_ns + 1_999_999_999) // 2_000_000_000
    require(need <= limit, f'Need {need} s with headroom, registered {limit} s. Review the partition.')
    return need


def mutants() -> list[str]:
    """Rebuild all expected outcomes, including the mathematically equivalent change."""
    import test_engine_market_parity as market

    key = sha256(''.join(name + '\n' for name in market.MUTANTS).encode()).hexdigest()
    require(key == '0e3a2c287b8167a62645f68d0a660dc190f0cdf8e35532e9d75cf96489cf9b20',
            'Unexpected mutation table.')
    outcomes = [f'mutant {name!r}: ' + ('caught by ' + ', '.join(sorted(result)) if result else
                                      'equivalent: ' + market.EQUIVALENT[name])
                for name, (_, _, _, result) in market.MUTANTS.items()]
    digest = sha256(('\n'.join(outcomes) + '\n').encode()).hexdigest()
    require(digest == '37a9f1d3ea27fb9c37a1d80a0adefeecafbded7e3fef2a9bed3322aad070361d',
            'Unexpected mutation outcomes.')
    table = [[name, module, old, new, sorted(expected), market.EQUIVALENT.get(name)]
             for name, (module, old, new, expected) in market.MUTANTS.items()]
    require(sha256(dp.encode(table)).hexdigest() == 'fc0bb81568cd090781451c0cc6c5e4f3c3f62609304fcfe3512b874f8502c477',
            'Unexpected mutation definitions.')
    return outcomes


def population(task: str, part: str, lines: list[str]) -> None:
    """Check subcase output as well as the outer method transitions."""
    if task == 'cp3-k7a' and part == 'mutants':
        require([line for line in lines if line.startswith('mutant ')] == mutants(), 'Incomplete mutation table.')
    if task == 'cp3-k6b' and part == 'first':
        matched = [line for line in lines if line.endswith(' written values matched.')]
        require(len(matched) == 71 and len({line.split(':')[0] for line in matched}) == 71 and
                sum(int(line.split(': ')[1].split()[0]) for line in matched) == 1257544,
                'Incomplete base ledger comparison.')
    if task == 'cp3-k6b' and part == 'audit':
        rows = [m.groups() for line in lines if (m := re.fullmatch(r'(.+): (\d+) audit values matched on ([14]) paths\.', line))]
        require(len(rows) == len({name for name, _, _ in rows}) == 71 and
                sum(int(count) for _, count, _ in rows) == 138160 and
                {name for name, _, paths in rows if paths == '4'} ==
                {'texas-example', 'x-tx-single-retry', 'x-or-joint-retry'} and
                lines.count('facts: 71 plans, 3070 baseline years') == 1, 'Incomplete audit ledger comparison.')


def definition_for(task: str, part: str) -> dp.Record:
    """Check the registered command before launch, on completion and on every replay."""
    name, module = ROUTES[task, part]
    definitions = json.loads((dp.ROOT / '.devloop/tasks.json').read_bytes())['tasks']
    definition, = (row for row in definitions if row['id'] == name)
    flags = ['ENGINE_PARITY_REQUIRE_CALC=1']
    if task == 'cp3-k7a':
        flags.append('ENGINE_MARKET_MUTANTS=1')
    require(shlex.split(definition['acceptance']) ==
            [*flags, 'PYTHONPATH=tools:tests', dp.PYTHON, '-m', 'unittest', module], 'Wrong task definition.')
    return definition


def complete(worker: dp.Record, elapsed_ns: int) -> dp.Record:
    """Bind approval to this successful worker, its approved predecessor and the enclosing budget."""
    request = worker['request']
    definition = definition_for(request['task'], request['part'])
    need = budget(elapsed_ns, definition['timeout'])
    require(request['gate'] and worker['elapsed_ns'] <= elapsed_ns, 'Incorrect gate interval.')
    return dict(task=definition['id'], commit=request['identity']['commit'], tree=request['identity']['tree'],
                prior=request['prior'], worker=sha256(dp.encode(worker)).hexdigest(),
                elapsed_ns=elapsed_ns, need_s=need, timeout=definition['timeout'], status='passed')


def execute(task: str, part: str, start: int) -> None:
    """Publish a stage only after the worker, transcript, predecessor chain and budget have passed."""
    name = definition_for(task, part)['id']
    root = Path(os.environ['ENGINE_PARTITION_ROOT'])
    require(root.is_absolute() and root.is_dir() and root.resolve() == root, 'Need a canonical external folder.')
    folder = root / task
    previous = os.environ.get('ENGINE_PARTITION_PREVIOUS', '')
    require((part == 'first') == (previous == ''), 'Wrong predecessor for this part.')
    print('Selected', name, *dp.GROUPS[task][part], sep='\n', flush=True)
    records = dp.run(task, folder, part, previous=previous)['records']
    worker = records[-1]
    source = worker['request']['identity']
    require(dp.identity() == source, 'Producer drift after verification.')
    marker = complete(worker, time.monotonic_ns() - start)
    worker['complete'] = marker
    summary = dp.summary(task, source, records) if part == 'rest' else {}
    require(not summary.get('split_again'), 'Oversized round.')
    payload = dp.encode(marker)
    pending = folder / part / 'pending.json'
    with pending.open('xb') as out:
        out.write(payload)
        out.flush()
        os.fsync(out.fileno())
    dp.inventory(pending.parent, {'raw.log', 'receipt.json', 'pending.json'})
    pending.rename(pending.with_name('complete.json'))
    print(json.dumps(dict(task=name, commit=source['commit'], tree=source['tree'], receipt=dp.pin(worker),
                          elapsed_ns=marker['elapsed_ns'], need_s=marker['need_s'], summary=summary),
                     sort_keys=True), flush=True)


def load(loader: unittest.TestLoader, module: str, task: str, part: str, start: int) -> unittest.TestSuite:
    """Refuse filters or mismatched routes even before executing a worker."""
    dp.flags(task, part)
    require(not loader.testNamePatterns and (os.environ.get('ENGINE_PARTITION_TASK'), module) == ROUTES[task, part],
            'Wrong or filtered Devloop route.')
    return dp.RequiredSuite([unittest.FunctionTestCase(lambda: execute(task, part, start), description=module)])
