"""Offline selector inventory only. No tests, hosts, receipt loads or cutover.

Run from the repository root with the main venv and PyYAML installed:
    PYTHONPATH=tools:tests python -B tests/preview_crosswalk.py

The catalog covers ordinary tests/ discovery. Ownership below covers the CP2
boundary and CP3 K6-K8 tasks, the two receipt tasks, the candidate matrix and
the corresponding offline and published selectors. Deferred methods are
references to existing cases. Discovery cannot establish execution or parity.
"""
from __future__ import annotations

from collections import Counter
from contextlib import redirect_stdout
from hashlib import sha256
from importlib import import_module
from io import StringIO
import json
import os
from pathlib import Path
import re
import shlex
import subprocess
import sys
from types import ModuleType
from typing import Any
import unittest
from unittest.mock import patch

import ci_job_local as jobs
import ci_results_local as results
import devloop_partition as partition
import devloop_partition_gate as gate
import devloop_selection as selection
from test_devloop_tasks import ORIGINAL_MODULES, STAGES, ordered_digest

ROOT = Path(__file__).resolve().parents[1]
TASKS = ('cp2-boundaries', 'cp3-k6a', *STAGES, 'cp3-k6c', 'cp3-k6d', 'cp3-k6',
         'cp3-k7b', 'cp3-k7', 'cp3-k8a', 'cp3-k8b', 'cp3-market-matrix', 'cp3-state-matrix')
WRAPPERS = {'cp3-k7': 'test_devloop_market', 'cp3-k8b': 'test_devloop_comparison'}
LAUNCHERS = {*WRAPPERS.values(), *(stage.wrapper for stage in STAGES.values())}
STATE = 'test_engine_product_state'
KERNEL = 'test_engine_kernel_parity'
RECEIPTS = ('test_market_matrix_receipts.Acceptance.test_all_receipts',
            'test_product_state_receipts.ProductStateReceipts.test_reconcile')
REGISTER = '80132b560640e7a76e3e3473945907a61489e6d2540cb0095fdbd71904b9b2c6'
RISK = 'bafd22d70fd7818d2bab82a0cdc0cd40184bdf7449882328587a856ecb5cc319'
# Canonical JSON over the exact ordered selectors and their resolved test IDs.
OWNER_PIN = 'e8bd1a99a1ad0f2437644620c5ca77430b048ead33caf7fd40b1e0aa7c2e6118'
Row = dict[str, Any]


def digest(value: Any) -> str:
    """Compare ordered values with stable object keys."""
    return sha256(json.dumps(value, sort_keys=True, separators=(',', ':'), allow_nan=False).encode()).hexdigest()


def register() -> dict[str, Row]:
    """Read the live commands without interacting with Devloop."""
    tasks = json.loads((ROOT / '.devloop/tasks.json').read_text())['tasks']
    result = {task['id']: task for task in tasks}
    if len(result) != len(tasks):
        raise ValueError('Duplicate task name.')
    return result


def task_modules(tasks: dict[str, Row]) -> dict[str, list[str]]:
    """Pin exact acceptance commands and prerequisite order, including the boundary before K9."""
    names = (*TASKS, 'cp3-k9-0')
    selected = {key: [tasks[key]['acceptance'], tasks[key]['depends_on']] for key in names if key in tasks}
    if digest(selected) != REGISTER:
        raise ValueError('Unreviewed CP3 command or dependency.')
    return {key: shlex.split(tasks[key]['acceptance'].split(' -m unittest ')[1]) for key in TASKS}


class Catalog(unittest.TestLoader):
    """Discover underlying unittest cases once, keeping the native-only IDs visible."""

    def loadTestsFromModule(self, module: ModuleType, *, pattern: str | None = None) -> unittest.TestSuite:
        """Reserve alias expansion for the named task and retain ordinary module fixtures."""
        if module.__name__ in LAUNCHERS:
            if any(isinstance(t, type) and issubclass(t, unittest.TestCase) for t in vars(module).values()):
                raise ValueError('An alias module gained independent cases.')
            return unittest.TestSuite()
        if module.__name__ == STATE:
            suite = self.loadTestsFromTestCase(module.ProductState)
            full = list(selection.cases(suite))
            visible = list(selection.cases(module.load_tests(self, suite, pattern)))
            self.native = [c.id() for c in full if c.id() not in {v.id() for v in visible}]
            if (len(full) != 37 or set(self.native) !=
                    {f'{STATE}.ProductState.test_' + label.replace('-', '_') for label in results.NATIVE}
                    or [v.id() for v in visible] != [c.id() for c in full if c.id() not in self.native]):
                raise ValueError('Changed native-only exclusion.')
            return suite
        if hasattr(module, 'load_tests'):
            raise ValueError(f'Unreviewed discovery hook in {module.__name__}.')
        return super().loadTestsFromModule(module, pattern=pattern)


def discover() -> tuple[dict[str, unittest.TestCase], list[str]]:
    """Reject discovery errors, unreviewed load_tests hooks and duplicate IDs."""
    loader = Catalog()
    suite = loader.discover(str(ROOT / 'tests'))
    if loader.errors:
        raise ValueError(loader.errors)
    cases, _ = selection.choose(selection.cases(suite), None)
    return {case.id(): case for case in cases}, loader.native


def resolve(ids: list[str], selectors: list[str]) -> list[str]:
    """Expand exact module or class names in invocation order against the one catalog."""
    answer = []
    for selector in selectors:
        members = [name for name in ids if name.startswith(selector + '.')]
        if not members:
            raise ValueError(f'Empty selector {selector}.')
        answer.extend(members)
    if not answer or len(set(answer)) != len(answer):
        raise ValueError('Empty or duplicate invocation.')
    return answer


def registered_ids(suite: unittest.TestSuite, cases: dict[str, unittest.TestCase]) -> list[str]:
    """A delegated suite must keep the exact catalog objects and the no-skip guard."""
    selected = list(selection.cases(suite))
    if not isinstance(suite, selection.RequiredSuite) or any(cases.get(t.id()) is not t for t in selected):
        raise ValueError('Unregistered alias target or missing execution guard.')
    return [t.id() for t in selected]


def product_workers(suite: unittest.TestSuite, cases: dict[str, unittest.TestCase], full: list[str]) -> Row:
    """Follow the product launcher to the real worker constructors without running its callback."""
    import devloop_product_union as union
    import test_devloop_comparison as wrapper

    entries = list(selection.cases(suite))
    if (not isinstance(suite, selection.RequiredSuite) or len(entries) != 1
            or not isinstance(entries[0], unittest.FunctionTestCase) or entries[0]._testFunc is not wrapper.run_focused):
        raise ValueError('Wrong focused product launcher.')
    groups = union.plan()
    if tuple(groups) != ('focus', 'faults', 'context', 'review', 'native', 'reader', 'offline'):
        raise ValueError('Unexpected product roles.')
    workers = {}
    for role, expected in groups.items():
        ids = registered_ids(union.suite(role), cases)
        if tuple(ids) != expected:
            raise ValueError(f'Unexpected product worker selection for {role}.')
        workers[role] = ids
    if Counter(i for row in workers.values() for i in row) != Counter(full):
        raise ValueError('Incomplete or repeated product ownership.')
    return workers


def alias(task: str, cases: dict[str, unittest.TestCase]) -> Row:
    """Exercise the actual wrapper over registered objects with discovery-only prerequisites."""
    modules = selection.MODULES[task]
    ordered = resolve(list(cases), list(modules))
    expected = [m + '.ProductState' if m == STATE else m for m in modules]
    views: Row = {}
    cached = [cases[name] for name in ordered]

    def catalog(names: list[str] | tuple[str, ...]) -> unittest.TestSuite:
        """The wrapper and each worker load the same full module or explicit class inventory."""
        if list(names) != expected:
            raise ValueError(f'Changed selector for {task}: {names}')
        return unittest.TestSuite(cached)

    for key in ('full', 'focused'):
        loader = unittest.TestLoader()
        # No attempt to judge host or evidence availability. No test can execute here.
        env = dict(ENGINE_PARITY_REQUIRE_CALC='1', ENGINE_MARKET_MUTANTS='1', FM_FOCUSED=str(int(key == 'focused')),
                   ENGINE_NATIVE_EVIDENCE='inventory-only', ENGINE_READER_EVIDENCE='inventory-only')
        with patch.dict(os.environ, env), patch.object(selection.engine_parity, 'SOFFICE', 'inventory-only'), \
                patch.object(selection, 'which', return_value='inventory-only'), \
                patch.object(unittest.TestLoader, 'loadTestsFromNames', side_effect=catalog) as load:
            suite = loader.loadTestsFromName(WRAPPERS[task])
            if loader.errors or not load.called or (task == 'cp3-k7' and load.call_count != 1):
                raise ValueError(f'Unexpected discovery through {task}: {loader.errors}')
            if task == 'cp3-k8b' and key == 'focused':
                views['workers'] = product_workers(suite, cases, ordered)
                views[key] = views['workers']['focus']
            else:
                views[key] = registered_ids(suite, cases)
    if views['full'] != ordered:
        raise ValueError(f'Exhaustive selector drift for {task}.')
    _, views['deferred'] = selection.choose([cases[k] for k in ordered], views['focused'])
    return views


def stages(ids: list[str], modules: dict[str, list[str]]) -> tuple[dict[str, list[str]], dict[str, list[str]]]:
    """Resolve the seven worker routes against one catalog. Cold imports remain a separate gate."""
    routes = {(s.parent, s.part): (key, s.wrapper) for key, s in STAGES.items()}
    if (gate.ROUTES != routes or partition.MODULES != ORIGINAL_MODULES or
            partition.GROUPS.keys() != ORIGINAL_MODULES.keys()):
        raise ValueError('Unreviewed worker routes or modules.')
    selected, chains = {}, {}
    for parent, original in ORIGINAL_MODULES.items():
        keys = [key for key, stage in STAGES.items() if stage.parent == parent]
        groups = partition.GROUPS[parent]
        if list(groups) != [STAGES[key].part for key in keys]:
            raise ValueError(f'Changed worker order for {parent}.')
        for key in keys:
            stage = STAGES[key]
            wrapper = import_module(stage.wrapper)
            if (modules[key] != [stage.wrapper] or (wrapper.TASK, wrapper.PART) != (parent, stage.part)
                    or Path(wrapper.__file__).resolve() != ROOT / 'tests' / (stage.wrapper + '.py')):
                raise ValueError(f'Changed wrapper for {key}.')
            loader = unittest.TestLoader()
            env = dict(ENGINE_PARITY_REQUIRE_CALC='1', ENGINE_PARTITION_TASK=key, FM_FOCUSED='0',
                       ENGINE_MARKET_MUTANTS=str(int(parent == 'cp3-k7a')))
            with patch.dict(os.environ, env):
                suite = loader.loadTestsFromModule(wrapper)
            cases = list(selection.cases(suite))
            if (loader.errors or not isinstance(suite, partition.RequiredSuite) or len(cases) != 1
                    or not isinstance(cases[0], unittest.FunctionTestCase)
                    or cases[0].shortDescription() != stage.wrapper):
                raise ValueError(f'Wrong worker entry for {key}.')
            names = list(groups[stage.part])
            if len(names) != stage.count or ordered_digest(names) != stage.digest:
                raise ValueError(f'Unexpected worker cases for {key}.')
            selected[key] = names
        if [name for key in keys for name in selected[key]] != resolve(ids, list(original)):
            raise ValueError(f'Incomplete worker chain for {parent}.')
        chains[parent] = keys
    return selected, chains


def commands(workflow: Row) -> dict[str, list[tuple[str, int]]]:
    """Use the B4 planner and its reviewed shell bodies, with no shell or guest execution."""
    scope = jobs.Scope('1' * 40, '2' * 40, 'full')  # structural expansion only, never a checkout or pin
    selected = jobs.plan(workflow, scope, [jobs.ENGINE, results.STRUCTURE, results.PUBLISHED])
    found: dict[str, list[tuple[str, int]]] = {}
    for job in selected:
        for step in job.steps:
            if step.get('name') == results.DISPATCH or (job.job, step.get('name')) in results.STEPS:
                found.setdefault(job.part or job.job, []).extend(results._commands(job.job, job.part, step))
    if set(found) != {*jobs.PARTS, results.STRUCTURE, results.PUBLISHED}:
        raise ValueError('Missing workbook owner.')
    if digest(workflow['jobs']['risk_tests']) != RISK:
        raise ValueError('Changed risk discovery.')
    return found


def expand(command: str, expected: int, ids: list[str]) -> list[str]:
    """Resolve only the exact unittest forms of the pinned shell commands."""
    tokens = shlex.split(command.split(' -m unittest ')[1])
    if tokens[0] == 'discover':
        if (tokens[:4] != ['discover', '-s', 'tests', '-p'] or len(tokens) not in (5, 7)
                or not re.fullmatch(r'test_\w+\.py', tokens[4]) or len(tokens) == 7 and tokens[5] != '-k'):
            raise ValueError(f'Unsupported discovery: {command}')
        names = resolve(ids, [tokens[4][:-3]])
        if len(tokens) == 7:
            names = [name for name in names if tokens[6] in name]
    else:
        names = resolve(ids, tokens)
    if len(names) != expected:
        raise ValueError(f'{command}: {len(names)} IDs, expected {expected}.')
    return names


def ownership(ids: list[str], tasks: dict[str, list[str]], native: list[str]) -> Row:
    """Identify real invocations, intentional sharding and gaps outside native and receipt gates."""
    import conversion_matrix
    import test_product_reader_groups as readers

    visible = [name for name in ids if name not in native]
    selected = commands(jobs.read())
    matrix = {part: [i for cmd, count in selected[part] for i in expand(cmd, count, visible)] for part in jobs.PARTS}
    partitions = {f'reader-{k}': [p.name for p in readers.probes(str(k))] for k in range(4)}
    partitions.update({f'grid-{k}': conversion_matrix.owners(k, 4) for k in range(4)})
    covered = [name for names in matrix.values() for name in names]
    wanted = {name.split('.')[0] for names in tasks.values() for name in names}
    wanted.update(name.split('.')[0] for name in covered)
    wanted.update((KERNEL, 'test_devloop_tasks', 'test_devloop_partition', 'test_devloop_product_union'))
    wanted.update(('test_market_b3_pilot', 'test_cutover_market_preview'))
    primary = resolve(ids, sorted(wanted))
    offline = [name for cmd, count in selected[results.STRUCTURE]
               if any(m in wanted for m in re.findall(r'\btest_\w+', cmd)) for name in expand(cmd, count, visible)]
    kernel = [name for cmd, count in selected[results.PUBLISHED] if KERNEL in cmd
              for name in expand(cmd, count, visible)]
    risk = [name for name in primary if name.startswith('test_risk_')]
    counts = Counter([*covered, *offline, *kernel, *risk])
    repeated = {name: n for name, n in counts.items() if n > 1}
    if (len(repeated) != 3 or set(repeated.values()) != {4} or
            set(repeated) != {i for i in matrix['reader-0'] + matrix['grid-1']}):
        raise ValueError(f'Unexpected repeat owners: {repeated}')
    gaps = sorted(set(primary) - counts.keys() - set(native) - set(RECEIPTS))
    if gaps:
        raise ValueError(f'Missing CI coverage: {gaps}')
    return dict(matrix=matrix, partitions=partitions, kernel=kernel, offline=offline, risk=risk, ci_gaps=gaps)


def owned(data: Row) -> set[str]:
    """Include every conditional or independently verified ID in the scoped population."""
    names = {name for key in ('tasks', 'matrix') for batch in data[key].values() for name in batch}
    for group in data['aliases'].values():
        names.update(group['full'])
    for key in ('kernel', 'native', 'offline', 'risk'):
        names.update(data[key])
    return names


def check(data: Row) -> None:
    """Hold the reviewed selector map independently of out-of-scope ordinary discovery."""
    ids = data['ids']
    if (not ids or len(ids) != len(set(ids)) or data['acceptance'] is not False or
            digest({k: v for k, v in data.items() if k != 'ids'}) != OWNER_PIN):
        raise ValueError('Changed selector crosswalk. Review every changed ID, owner and uncovered case.')
    expected = owned(data)
    modules = {name.split('.')[0] for name in expected}
    if {i for i in ids if i.split('.')[0] in modules} != expected:
        raise ValueError('Missing or unowned catalog case.')


def inventory() -> Row:
    """Index names only and explicitly block subprocesses and unittest execution."""
    from nightly_parity import REGISTRY

    modules = task_modules(register())
    tracked = str(ROOT / 'workbook/portfolioworkbench-model.xlsm')
    discovery_env = {'RISK_FRESH_WORKBOOK': tracked, 'RISK_FRESH_FORMULA_WORKBOOK': tracked}
    with patch.object(sys, 'path', list(sys.path)), patch.dict(os.environ, discovery_env), redirect_stdout(StringIO()), \
            patch('subprocess.Popen', side_effect=RuntimeError('Discovery cannot launch a process')), \
            patch.object(unittest.TestCase, 'run', side_effect=RuntimeError('Discovery cannot run tests')), \
            patch.object(unittest.TestSuite, 'run', side_effect=RuntimeError('Discovery cannot run suites')):
        os.environ.pop('ENGINE_NATIVE_EVIDENCE', None)
        cases, native = discover()
        ids = list(cases)
        aliases = {key: alias(key, cases) for key in WRAPPERS}
        tasks, chains = stages(ids, modules)
        for key, names in modules.items():
            if key not in tasks:
                tasks[key] = aliases[key]['focused'] if key in aliases else resolve(ids, names)
        if any(not suite.built or suite.known_failures for suite in REGISTRY):
            raise ValueError('Pending or red nightly adapter.')
        nightly = [suite.id for suite in REGISTRY]
        data = dict(acceptance=False, ids=ids, tasks=tasks, aliases=aliases, native=native, nightly=nightly,
                    chains=chains, **ownership(ids, tasks, native))
    check(data)
    for name in owned(data):
        case = cases[name]
        for target in (type(case), getattr(case, case._testMethodName)):
            if getattr(target, '__unittest_skip__', False) or getattr(target, '__unittest_expecting_failure__', False):
                raise ValueError(f'Skipped or expected failure: {name}.')
    return data


def main() -> None:
    """Emit a local inspection report. Never update the register or accept a task."""
    def source() -> list[str]:
        """Name the actual checkout, refusing partial or dirty snapshots."""
        if subprocess.check_output(['git', 'status', '--porcelain', '--untracked-files=all'], cwd=ROOT):
            raise ValueError('Use a clean checkout.')
        return subprocess.check_output(['git', 'rev-parse', 'HEAD', 'HEAD^{tree}'], cwd=ROOT, text=True).splitlines()

    before = source()
    report = inventory()
    if source() != before:
        raise ValueError('Checkout changed during discovery.')
    print(json.dumps(dict(commit=before[0], tree=before[1], status='inventory only', **report), sort_keys=True, indent=2))


if __name__ == '__main__':
    main()
