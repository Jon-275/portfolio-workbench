"""Check the nightly parity runner, its receipts and verdict, its summary and its workflow file.

The states, identities and invariants are in ``tests/nightly_parity.py``. Every test but one
runs on stand-in suites and needs no LibreOffice. ``PlantedChange`` runs the codec suite in
headless LibreOffice with a stub that is wrong by one unit in the last place: without
``soffice`` it is skipped by name, and ``NIGHTLY_REQUIRE=1`` makes that a failure.
All numbers are fictional.
"""

from __future__ import annotations

import copy
import io
import json
import math
import os
import re
import subprocess
import sys
from collections import Counter
from collections.abc import Callable
from contextlib import redirect_stderr, redirect_stdout
from dataclasses import dataclass, replace
from functools import partial
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from typing import Any
from unittest import TestCase, main
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tools'))

import engine_parity as parity
import nightly_parity as nightly
from nightly_parity import Measured, Receipt, Suite

WORKFLOW = ROOT / '.github' / 'workflows' / 'nightly-parity.yml'
PULL_REQUESTS = ROOT / '.github' / 'workflows' / 'workbook-checks.yml'
TASKS = ROOT / '.devloop' / 'tasks.json'
NAMED = {'commit': 'c' * 40, 'tree': 'd' * 40, 'clean': True}
ON = {'libreoffice': 'LibreOffice 24.2.7.2 420(Build:2)', 'os': 'Linux-6.8.0-x86_64', 'arch': 'x86_64',
      'python': '3.12.8', 'image': '20261219.1'}
PYTHON_ONLY = dict(ON, libreoffice='not used')
BUILT = ('codec', 'facts', 'run-states', 'kernel', 'quote', 'seeded-python', 'seeded-vba', 'words', 'ledger',
         'base-plan', 'product-states', 'shown-verdict', 'full', 'pairs', 'conversion')

KEY = 'path 7 year 31 pass 2 request 5'


def values(shard: int, of: int, limit: float) -> Measured:
    """A stand-in suite of six values in two fields; each shard compares every ``of``-th one."""
    count = len(nightly.block(range(6), shard, of))
    return Measured(compared=count, counts={'compared': count}, compared_by_field={'Stub!echo': count},
                    near_zero_vba=[KEY] * (shard == 1), near_zero_python=[KEY] * (shard == 1),
                    refused_vba={'InputAboveCap': 1}, refused_python={'InputAboveCap': 1}, between_dollars={'OR': 3})


def sheet(shard: int, of: int, limit: float) -> Measured:
    """A stand-in suite that reads through the sheet and has two pinned known failures."""
    return Measured(compared=4, counts={'compared': 4, 'cases': 2}, compared_by_field={'cells': 4},
                    changed_on_read=['-0 -> 0'], failures=['one|field|path', 'two|field|path'])


REGISTRY = (
    Suite('alpha', 'ops-nightly-parity', 'stand-in values', 'transport', run=values, shards=2, pins={'compared': 6},
          limit_s=60.0, needs_calc=False, measures=frozenset(nightly.MEASURES)),
    Suite('beta', 'ops-nightly-parity', 'stand-in sheet', 'sheet', run=sheet, pins={'compared': 4, 'cases': 2},
          known_failures=('one|field|path', 'two|field|path'), read_changes=('-0 -> 0',), limit_s=60.0,
          needs_calc=False),
    Suite('gamma', 'cp3-k4', 'a stand-in that is not built', 'transport', shards=3),
)


def receipts(folder: Path) -> list[Receipt]:
    """Run every built stand-in shard into a folder and load the receipts."""
    for suite in REGISTRY:
        for shard in range(1, suite.shards + 1 if suite.built else 1):
            nightly.run_shard(suite, shard, folder, registry=REGISTRY, named=NAMED, on=PYTHON_ONLY)
    return nightly.load(folder)


def verdict(found: list[Receipt]) -> nightly.Run:
    """The verdict on stand-in receipts against the stand-in target."""
    return nightly.verify(found, REGISTRY, commit=NAMED['commit'], tree=NAMED['tree'])


def differ(receipt: Receipt, name: str = 'Stub!echo', expected: float = 1.0, actual: float = 2.0) -> None:
    """Plant one difference in a receipt, counted as the runner counts it."""
    impact = nightly.impact_class(name, expected.hex(), actual.hex())
    receipt['differing'] += 1
    receipt['by_field'][name] = receipt['by_field'].get(name, 0) + 1
    receipt['by_impact'][impact] = receipt['by_impact'].get(impact, 0) + 1
    receipt['first'].append({'path': 'household path 1', 'year': '3', 'field': name, 'impact': impact,
                             'expected': expected.hex(), 'actual': actual.hex()})


def short(receipt: Receipt) -> None:
    """One value fewer was compared, and it is not counted as missing."""
    receipt['compared'] -= 1
    receipt['counts']['compared'] -= 1
    receipt['compared_by_field']['Stub!echo'] -= 1


def empty(receipt: Receipt) -> None:
    """Nothing was compared."""
    receipt.update(compared=0, counts={'compared': 0, 'cases': 2}, compared_by_field={})


# Test 1: one change to a green set of receipts, the suite it is made in, the run's state and a word of the reason.
CHANGES: dict[str, tuple[str, Callable[[Receipt], object], str, str]] = {
    'one value differs': ('alpha', differ, 'red', 'values differing'),
    'one count is short by one': ('alpha', short, 'red', 'pinned 6'),
    'one extra value': ('alpha', lambda r: r.update(extra=1), 'red', 'values extra'),
    'one repeated value': ('alpha', lambda r: r.update(repeated=1), 'red', 'values repeated'),
    'one missing value': ('alpha', lambda r: r.update(missing=1), 'red', 'values missing'),
    'a difference with no field': ('alpha', lambda r: r.update(differing=1), 'red', 'do not add up'),
    'refusal counts differ for one code': ('alpha', lambda r: r['refused_vba'].update(InputAboveCap=2), 'red',
                                           'InputAboveCap'),
    'near-zero counts differ': ('alpha', lambda r: r['near_zero_vba'].append('path 8 year 2 pass 1 request 1'), 'red',
                                'path 8 year 2'),
    'near-zero counts equal but the year keys differ': ('alpha', lambda r: r.update(near_zero_vba=['path 9 year 1']),
                                                        'red', 'path 9 year 1'),
    'a near-zero key repeated in one engine': ('alpha', lambda r: r['near_zero_vba'].append(KEY), 'red', 'a repeated key'),
    'a refusal code in Python only': ('alpha', lambda r: r['refused_python'].update(MoneyAboveCap=1), 'red',
                                      'MoneyAboveCap'),
    'one known failure replaced by another': ('beta', lambda r: r['failures'].__setitem__(0, 'three|field|path'),
                                              'red', 'not pinned: three'),
    'one known failure passes': ('beta', lambda r: r['failures'].pop(), 'red', 'did not fail: two'),
    'an unnamed input changed on read': ('beta', lambda r: r['changed_on_read'].append('1.5 -> 1'), 'red',
                                         'beta: read-changed'),
    'a pinned change on read did not happen': ('beta', lambda r: r['changed_on_read'].clear(), 'red', 'did not happen'),
    'a field left out of the gate': ('alpha', lambda r: r.update(not_gated_fields=['Stub!log']), 'red', 'Stub!log'),
    'one timeout': ('alpha', lambda r: r.update(state='timeout'), 'red', 'alpha: timeout'),
    'one missing host': ('beta', lambda r: r.update(state='missing-host'), 'red', 'beta: missing-host'),
    'one error': ('beta', lambda r: r.update(state='error'), 'red', 'beta: error'),
    'a state nobody defined': ('beta', lambda r: r.update(state='fine'), 'red', 'beta: error'),
    'an empty comparison': ('beta', empty, 'red', 'beta: differ'),
    'one receipt names another tree': ('alpha', lambda r: r.update(tree='e' * 40), 'incomplete', 'tree is eeee'),
    'one receipt names another commit': ('alpha', lambda r: r.update(commit='f' * 40), 'incomplete', 'commit is ffff'),
    'one receipt names another registry': ('alpha', lambda r: r.update(registry='0'), 'incomplete', 'registry is 0'),
    'one receipt from a tree with uncommitted changes': ('alpha', lambda r: r.update(clean=False), 'incomplete',
                                                         'clean is False'),
    'a Python-only job claims a Calc run': ('alpha', lambda r: r.update(host=ON), 'incomplete', 'libreoffice'),
    'one receipt names another schema version': ('alpha', lambda r: r.update(schema=2), 'incomplete', 'schema is 2'),
    'one shard of another split': ('alpha', lambda r: r.update(of=3), 'incomplete', 'alpha: shards'),
    'one suite not in the registry': ('beta', lambda r: r.update(suite='delta'), 'incomplete', 'delta: a receipt'),
    'a receipt for a suite that is not built': ('beta', lambda r: r.update(suite='gamma'), 'incomplete', 'gamma: a'),
}


class Verdict(TestCase):
    """N1 and N2: green is earned, and each way to lose it ends in its named state with its reason."""

    @classmethod
    def setUpClass(cls) -> None:
        scratch = TemporaryDirectory(prefix='nightly-verdict-')
        cls.addClassCleanup(scratch.cleanup)
        cls.green = receipts(Path(scratch.name))

    def test_a_run_is_green_only_when_every_built_shard_passes_with_its_pinned_count(self) -> None:
        run = verdict(self.green)
        self.assertEqual((run.state, run.reasons), ('green', []))
        self.assertEqual(run.suites, {'alpha': ('pass', []), 'beta': ('pass', [])})
        self.assertEqual([receipt['state'] for receipt in self.green], ['pass'] * 3)
        for name, (suite, change, state, reason) in CHANGES.items():
            with self.subTest(name):
                changed = copy.deepcopy(self.green)
                change(next(receipt for receipt in changed if receipt['suite'] == suite))
                run = verdict(changed)
                told = '\n'.join([*run.reasons, *(text for _, reasons in run.suites.values() for text in reasons)])
                self.assertEqual(run.state, state, told)
                self.assertIn(reason, told)
        for name, kept in (('one shard is missing', self.green[1:]), ('one shard twice', [*self.green, self.green[0]]),
                           ('no receipt at all', [])):
            with self.subTest(name):
                run = verdict(copy.deepcopy(kept))
                self.assertEqual(run.state, 'incomplete', run.reasons)
                self.assertEqual(run.suites['alpha'][0], 'absent')

    def test_a_red_shard_beside_an_absent_one_is_red_not_incomplete(self) -> None:
        changed = copy.deepcopy(self.green[1:])
        changed[0].update(state='timeout')
        self.assertEqual((verdict(changed).state, verdict(changed).suites['alpha'][0]), ('red', 'timeout'))

    def test_the_state_a_shard_records_is_judged_again_from_its_counts(self) -> None:
        changed = copy.deepcopy(self.green)
        differ(changed[2])
        self.assertEqual(changed[2]['state'], 'pass')
        self.assertEqual(verdict(changed).suites['beta'][0], 'differ')

    def test_the_local_run_and_the_merged_shards_give_the_same_receipt(self) -> None:
        """N6: ``--all`` writes what the shards write one by one, in any order, under the command's own identity."""
        with TemporaryDirectory(prefix='nightly-all-') as scratch, patch.object(nightly, 'REGISTRY', REGISTRY), \
                patch.object(nightly, 'identity', return_value=NAMED), \
                patch.object(nightly, 'host', return_value=PYTHON_ONLY), redirect_stdout(io.StringIO()) as printed:
            one, other = Path(scratch) / 'all', Path(scratch) / 'shards'
            self.assertEqual(nightly.main(['--all', '--out', str(one)]), 0)
            for shard in ('beta/1/1', 'alpha/2/2', 'alpha/1/2'):
                self.assertEqual(nightly.main(['--shard', shard, '--out', str(other / shard.replace('/', '-'))]), 0)
            self.assertEqual(nightly.main(['--verify', str(other)]), 0)
            for stamp, clean, why in (({}, True, 'host'), (PYTHON_ONLY, 1, 'clean'), (PYTHON_ONLY, False, 'clean')):
                with (self.subTest(stamp=stamp, clean=clean), patch.object(nightly, 'host', return_value=stamp),
                      patch.object(nightly, 'identity', return_value=dict(NAMED, clean=clean)),
                      redirect_stdout(io.StringIO()) as stopped):
                    self.assertEqual(nightly.main(['--shard', 'beta/1/1', '--out', str(Path(scratch) / 'bad')]), 1)
                    self.assertIn('beta/1/1: incomplete', stopped.getvalue())
                    self.assertIn(why, stopped.getvalue())
            with self.assertRaises(SystemExit), redirect_stderr(io.StringIO()):
                nightly.main(['--all', '--out', str(one)])     # a folder that holds receipts is never run into again
            timed = [{**receipt, 'seconds': 0} for receipt in nightly.load(one)]
            self.assertEqual(timed, [{**receipt, 'seconds': 0} for receipt in nightly.load(other)])
            self.assertEqual(len(timed), 3)
            self.assertEqual((one / 'summary.md').read_text().count('# Nightly parity: green with 2 known differences'), 1)
            self.assertEqual(nightly.main(['--all', '--suite', 'beta', '--out', str(Path(scratch) / 'part')]), 1)
        self.assertIn('alpha: shards none of 2 arrived', printed.getvalue())


class NoSilentSkip(TestCase):
    """N2: a host that does not answer, or is not there, fails the shard and is never a skip that passes."""

    def test_a_timeout_or_missing_libreoffice_fails_and_is_never_a_skip(self) -> None:
        with TemporaryDirectory(prefix='nightly-skip-') as scratch:
            base = Path(scratch).resolve()
            sleeper = base / 'soffice'
            sleeper.write_text('#!/bin/sh\nsleep 30\n', encoding='ascii')
            sleeper.chmod(0o755)

            def asleep(shard: int, of: int, limit: float) -> Measured:
                """A suite whose host never writes its done-file."""
                return nightly.from_outcome(parity.run_macro(base / 'profile', 'Standard.None.Run', {},
                                                             done=base / 'done.txt', limit=1.0, soffice=str(sleeper)))

            slow = replace(REGISTRY[1], run=asleep)
            with patch.object(parity, 'SOFFICE', str(sleeper)):
                receipt = nightly.run_shard(slow, 1, base / 'out', registry=REGISTRY, named=NAMED, on=ON)
            self.assertEqual(receipt['state'], 'timeout')
            self.assertIn('No done-file after 1 s', receipt['detail'])
            self.assertEqual(parity.holders(base / 'profile'), [])
            raising = replace(REGISTRY[1], run=lambda shard, of, limit: 1 // 0)
            raised = nightly.run_shard(raising, 1, base / 'out', registry=REGISTRY, named=NAMED, on=ON)
            self.assertEqual((raised['state'], raised['detail'][:19]), ('error', 'ZeroDivisionError: '))
            late = replace(REGISTRY[1], limit_s=-1.0)
            self.assertEqual(nightly.run_shard(late, 1, base / 'out', registry=REGISTRY, named=NAMED, on=ON)['state'],
                             'timeout')
            needs_calc = (REGISTRY[0], replace(REGISTRY[1], needs_calc=True), REGISTRY[2])
            for setting, code in (('1', 1), ('0', 0)):
                with self.subTest(required=setting), patch.object(parity, 'SOFFICE', None), \
                        patch.object(nightly, 'REGISTRY', needs_calc), patch.object(nightly, 'identity', return_value=NAMED), \
                        patch.object(nightly, 'host', return_value=ON), patch.dict(os.environ, {nightly.REQUIRE: setting}), \
                        redirect_stdout(io.StringIO()) as printed:
                    folder = base / f'missing-{setting}'
                    self.assertEqual(nightly.main(['--shard', 'beta/1/1', '--out', str(folder)]), code)
                    self.assertEqual(nightly.load(folder)[0]['state'], 'missing-host')
                    self.assertEqual('skipped (soffice was not found' in printed.getvalue(), setting == '0')
                    self.assertEqual(nightly.main(['--verify', str(folder)]), 1)
                    self.assertIn('# Nightly parity: red', printed.getvalue())

    def test_a_suite_that_is_not_built_cannot_be_run(self) -> None:
        with self.assertRaisesRegex(ValueError, 'gamma is not built: unit cp3-k4'), TemporaryDirectory() as scratch:
            nightly.run_shard(REGISTRY[2], 1, Path(scratch))


class Target(TestCase):
    """N10: the branch tested is the highest integration version, and its runner must write this schema version."""

    def test_the_target_is_the_highest_integration_version_and_has_a_matching_runner(self) -> None:
        heads = {'main': 'a', 'integration/1.9.0': 'b', 'integration/1.10.0': 'c', 'integration/foo': 'd',
                 'feat/integration/2.0.0': 'e'}
        listing = ''.join(f'{sha * 40}\trefs/heads/{name}\n' for name, sha in heads.items())
        self.assertEqual(nightly.resolve_target(listing), ('integration/1.10.0', 'c' * 40, ['integration/foo']))
        self.assertEqual(nightly.resolve_target(listing, 'main'), ('main', 'a' * 40, []))
        self.assertEqual(nightly.resolve_target(listing, 'gone'), ('', '', ['gone']))
        self.assertEqual(nightly.resolve_target('a\trefs/heads/main\nb\trefs/heads/integration/foo\n'),
                         ('', '', ['integration/foo']))
        with patch.object(sys, 'stdin', io.StringIO(listing)), redirect_stdout(io.StringIO()) as printed:
            self.assertEqual(nightly.main(['--resolve-target']), 0)
        self.assertEqual(printed.getvalue(), f'state=run\nbranch=integration/1.10.0\nsha={"c" * 40}\n'
                         'reason=ignored: integration/foo\n')
        with patch.object(sys, 'stdin', io.StringIO('')), redirect_stdout(io.StringIO()) as printed:
            self.assertEqual(nightly.main(['--resolve-target']), 0)
        self.assertEqual(printed.getvalue(), f'state=no-target\nbranch=\nsha=\nreason={nightly.NO_TARGET}\n')
        # A branch asked for by name that does not exist is a failed run, not a night with nothing to test.
        with patch.object(sys, 'stdin', io.StringIO(listing)), redirect_stdout(io.StringIO()) as printed:
            self.assertEqual(nightly.main(['--resolve-target', '--branch', 'gone']), 0)
        self.assertEqual(printed.getvalue(), 'state=incomplete\nbranch=\nsha=\n'
                         'reason=the requested branch \'gone\' does not exist, 0 suites run\n')
        self.assertEqual(nightly.check_runner(ROOT), '')
        self.assertIn('schema version 1, and the workflow expects 2', nightly.check_runner(ROOT, 2))
        with TemporaryDirectory() as scratch:
            self.assertEqual(nightly.check_runner(Path(scratch)), 'the target has no tests/nightly_parity.py')
            with redirect_stdout(io.StringIO()) as printed:
                self.assertEqual(nightly.main(['--check-runner', scratch]), 0)
        self.assertEqual(printed.getvalue(), 'state=incomplete\nreason=the target has no tests/nightly_parity.py\n')


class Workflow(TestCase):
    """N5 and N9: the workflow reads the repository, runs on a schedule or by hand, and passes receipts only."""

    text = WORKFLOW.read_text(encoding='utf-8')

    def job(self, name: str) -> str:
        """The text of one job."""
        found = re.search(rf'^  {name}:\n(.*?)(?=^  \w+:\n|\Z)', self.text, re.MULTILINE | re.DOTALL)
        assert found is not None, name
        return found.group(1)

    def test_the_workflow_targets_the_integration_branch_read_only(self) -> None:
        triggers = re.search(r'^on:\n(.*?)^(?=\S)', self.text, re.MULTILINE | re.DOTALL)
        assert triggers is not None
        self.assertEqual(re.findall(r'^  (\w+):', triggers.group(1), re.MULTILINE), ['schedule', 'workflow_dispatch'])
        self.assertEqual(re.findall(r'^      (\w+):', triggers.group(1), re.MULTILINE), ['branch'])
        self.assertRegex(triggers.group(1), r"- cron: '41 9 \* \* \*'")
        self.assertEqual(re.findall(r'^permissions:\n((?:  .*\n)+)', self.text, re.MULTILINE), ['  contents: read\n'])
        self.assertEqual(self.text.count('permissions:'), 1)
        uses = re.findall(r'uses: (\S+)', self.text)
        self.assertEqual(len(uses), 9)
        for action in uses:
            self.assertRegex(action, r'^actions/[\w-]+@[0-9a-f]{40}$')
        # Each pinned action is one the pull-request workflow already pins, at the same commit.
        self.assertLessEqual(set(uses), set(re.findall(r'uses: (\S+)', PULL_REQUESTS.read_text(encoding='utf-8'))))
        for word in ('actions/cache', 'pull_request', 'push:', 'secrets.', 'continue-on-error', 'contents: write'):
            self.assertNotIn(word, self.text)
        self.assertEqual(re.findall(r'pip install.*', self.text),
                         ['pip install --require-hashes -r tools/requirements-test.txt'])
        self.assertEqual(set(re.findall(r'runs-on: (\S+)', self.text)), {'ubuntu-24.04'})
        self.assertRegex(self.text, r"concurrency:\n  group: nightly-parity\n  cancel-in-progress: false\n")
        for setting in ("ENGINE_PARITY_REQUIRE_CALC: '1'", "NIGHTLY_REQUIRE: '1'",
                        f"NIGHTLY_SCHEMA: '{nightly.SCHEMA_VERSION}'"):
            self.assertRegex(self.text, rf'(?m)^env:\n(  .*\n)*  {setting}\n')
        self.assertEqual(self.job('shards').count('run: python tests/prepare_history.py'), 1)
        self.assertEqual(self.job('verify').count('run: python tests/prepare_history.py'), 1)
        shards = self.job('shards')
        self.assertIn('      fail-fast: false\n      max-parallel: 10\n'
                      '      matrix: ${{ fromJSON(needs.target.outputs.matrix) }}\n', shards)
        self.assertIn('timeout-minutes: ${{ matrix.timeout }}\n', shards)
        self.assertIn('python target/tests/nightly_parity.py --list-shards', self.job('target'))
        self.assertIn("if: always() && needs.target.result != 'skipped'\n", self.job('verify'))
        # A run with no runner at the target, another schema version or a failed target job is a failed run.
        first = self.job('verify').split('      - ')[1]
        for row in ("if: needs.target.outputs.state != 'run'\n", "STATE: ${{ needs.target.outputs.state || 'incomplete' }}\n"):
            self.assertIn(row, first)
        self.assertTrue(first.endswith('\n          [ "$STATE" = no-target ]\n'), first)
        self.assertIn('retention-days: 14', shards)

    def test_each_job_may_run_for_its_shard_limit_and_the_setup(self) -> None:
        matrix = nightly.list_shards()['include']
        suites = {suite.id: suite for suite in nightly.REGISTRY}
        expected = [(name, shard, suites[name].shards) for name in BUILT for shard in range(1, suites[name].shards + 1)]
        self.assertEqual([entry['suite'] for entry in matrix], [name for name, _, _ in expected])
        for entry, (name, shard, of) in zip(matrix, expected, strict=True):
            suite = suites[name]
            self.assertEqual(entry, {'suite': suite.id, 'shard': f'{suite.id}/{shard}/{of}',
                                     'name': f'{suite.id}-{shard}-{of}', 'needs_calc': name != 'seeded-python',
                                     'timeout': entry['timeout']})
            self.assertGreaterEqual(entry['timeout'] * 60, suite.limit_s + nightly.SETUP_MINUTES * 60)
            self.assertLessEqual(suite.limit_s, 5400)
        # Set from the emulated container run, an upper bound: the codec passed 600 s there and the facts took 1,340 s.
        self.assertEqual([suites[name].limit_s for name in ('codec', 'facts', 'run-states')], [3600, 3600, 1800])
        # Allow both 300-second ledgers, the five-path review (900 s) and 300 s of setup and comparison.
        self.assertEqual(suites['kernel'].limit_s, 1800)
        # A seeded-vba shard: the longest measured shard of the first batch (1,795 s on a Mac with three other
        # LibreOffice runs going) times 1.7 hosted, plus half.
        self.assertEqual(suites['seeded-vba'].limit_s, 4600.0)
        self.assertEqual([entry['shard'] for entry in nightly.list_shards(REGISTRY)['include']],
                         ['alpha/1/2', 'alpha/2/2', 'beta/1/1'])
        with redirect_stdout(io.StringIO()) as printed:
            self.assertEqual(nightly.main(['--list-shards']), 0)
        self.assertEqual(json.loads(printed.getvalue()), nightly.list_shards())

    def test_expected_and_actual_values_are_made_in_the_same_job(self) -> None:
        """N3 and N11: only receipts and difference lists leave a job, and nothing is handed to a suite."""
        shards, verify = self.job('shards'), self.job('verify')
        self.assertEqual(re.findall(r'^            receipts/(\S+)$', shards, re.MULTILINE),
                         ['receipt-*.json', 'differences-*.txt'])
        self.assertEqual(self.text.count('upload-artifact@'), 1)
        self.assertNotIn('download-artifact', shards + self.job('target'))
        self.assertEqual(re.findall(r'pattern: (\S+)', verify), ['receipt-*'])
        self.assertIn('python tests/nightly_parity.py --shard "$SHARD" --out receipts', shards)
        # A suite's function takes the shard, the split and the limit: no file of expected values can be passed in.
        for suite in nightly.REGISTRY:
            if suite.run is not None:
                self.assertEqual(suite.run.__code__.co_varnames[:suite.run.__code__.co_argcount], ('shard', 'of', 'limit'))
        self.assertEqual(sorted(path.name for path in (ROOT / 'tests').rglob('expected*.txt')), [])
        routes = {suite.id: suite.input_route for suite in nightly.REGISTRY}
        self.assertEqual({name: routes[name] for name in ('quote', 'kernel', 'seeded-vba', 'conversion', 'full', 'pairs')},
                         dict.fromkeys(('quote', 'kernel', 'seeded-vba', 'conversion', 'full', 'pairs'), 'transport'))
        self.assertEqual({route for route in routes.values()}, {'transport', 'sheet', 'python'})
        sheet_suites = [suite for suite in nightly.REGISTRY if suite.input_route == 'sheet']
        self.assertEqual([(suite.id, len(suite.read_changes)) for suite in sheet_suites], [('run-states', 2), ('base-plan', 0), ('product-states', 1), ('shown-verdict', 0)])

    def test_sheet_adapters_have_offline_controls_in_the_pull_request_checks(self) -> None:
        workflow = PULL_REQUESTS.read_text(encoding='utf-8')
        for adapter in ('product_states', 'reports'):
            command = f"python -m unittest discover -s tests -p 'test_nightly_{adapter}.py'"
            self.assertEqual(workflow.count(command + '\n'), 1)
            self.assertNotIn(command, self.text)

    def test_the_pull_request_workflow_runs_this_module_once(self) -> None:
        self.assertEqual(PULL_REQUESTS.read_text(encoding='utf-8').count(
            "python -m unittest discover -s tests -p 'test_nightly_parity_workflow.py'\n"), 1)
        self.assertIn("python -m unittest discover -s tests -p 'test_nightly_parity_workflow.py'", self.job('shards'))


class Registry(TestCase):
    """The suites: which are built, what each pins, and that one not built is named and counted."""

    def test_the_built_suites_hold_the_pins_their_tests_hold(self) -> None:
        import engine_market_export as export
        import engine_state_calc as calc
        import test_engine_facts_export as facts
        import test_engine_kernel_parity as kernel
        from engine_fixture_workbook import SAMPLE_ROWS
        from engine_state_cases import CASES

        suites = {suite.id: suite for suite in nightly.REGISTRY}
        self.assertEqual(len(suites), len(nightly.REGISTRY))
        self.assertEqual(tuple(name for name, suite in suites.items() if suite.built), BUILT)
        self.assertEqual(suites['codec'].pins['doubles'], nightly.CODEC_DOUBLES)
        self.assertEqual(suites['codec'].pins['compared'],
                         len(parity.transform_expected(parity.sample_values(nightly.CODEC_DOUBLES))))
        self.assertEqual(dict(suites['facts'].pins), {'compared': facts.VALUES, 'households': facts.HOUSEHOLDS,
                                                      'refusal_cases': facts.REFUSALS})
        self.assertEqual({suite.id: sorted(suite.measures) for suite in nightly.REGISTRY if suite.built},
                         {**dict.fromkeys(BUILT, []), 'quote': ['refusals'], 'product-states': ['refusals'],
                          'seeded-python': ['years between two dollars']})
        self.assertEqual(suites['quote'].pins['compared'], 4129145)
        self.assertEqual(suites['seeded-python'].pins['seeds'], 10000)
        self.assertFalse(suites['seeded-python'].needs_calc)
        self.assertEqual(suites['base-plan'].pins['compared'], 782314)
        self.assertEqual((suites['run-states'].pins['cases'], suites['run-states'].pins['read']),
                         (len(CASES), SAMPLE_ROWS))
        self.assertEqual(suites['run-states'].read_changes, tuple(' -> '.join(pair) for pair in calc.VALUE2_CHANGES))
        self.assertFalse(suites['kernel'].known_failures)
        self.assertEqual(suites['kernel'].pins, {'compared': 3})
        self.assertEqual(len(set(nightly.LEDGER_TESTS)), 3)
        self.assertIn('test_the_kernel_a_path_that_cannot_post_returns_needs_review', nightly.LEDGER_TESTS)
        for name in nightly.LEDGER_TESTS:
            self.assertFalse(getattr(getattr(kernel.KernelInLibreOffice, name), '__unittest_expecting_failure__', False))
        # The nightly seed batch: Python's counts of seeds 10,000 to 19,999 (the compared values hold each shard's
        # ten constants), measured by tests/engine_funding_years.py; test_engine_funding_years pins the first batch.
        self.assertEqual((nightly.SEEDED_FIRST, nightly.SEEDED_COUNT, suites['seeded-vba'].shards), (10_000, 10_000, 4))
        self.assertEqual(dict(suites['seeded-vba'].pins), {
            'compared': 2021888, 'seeds': 10000, 'built': 9689, 'unbuilt': 311,
            'funded': 7336, 'unfunded': 2353, 'review': 0, 'refused': 0,
            'fault': 0, 'second_passes': 318, 'allowance': 133})
        recorded, digests, _ = export.golden_words()
        self.assertEqual(dict(suites['words'].pins), {
            'compared': len(recorded) + len(digests), 'trials': len(set(recorded) | {
                (seed, trial) for seed in digests for trial in range(1, 1001)}),
            'words': nightly.WORD_TRIALS * 750})
        self.assertNotEqual(nightly.registry_digest(), nightly.registry_digest(REGISTRY))
        self.assertNotEqual(nightly.registry_digest(), nightly.registry_digest(
            [replace(suites['codec'], pins={**suites['codec'].pins, 'compared': 362_744}), *nightly.REGISTRY[1:]]))

    def test_kernel_requires_both_ledgers_and_the_real_path_mode(self) -> None:
        import test_engine_kernel_parity as kernel
        from unittest import expectedFailure, SkipTest

        suite = next(item for item in nightly.REGISTRY if item.id == 'kernel')
        for defect in ('none', 'audit', 'base', 'skip', 'paths', 'old-stub', 'masked', 'unexpected'):
            visited = []

            class StandIn(TestCase):
                def test_the_kernel_base_plan_equals_python(self):
                    visited.append('base')
                    self.assertNotEqual(defect, 'base')

                def test_the_kernel_every_year_posts_one_transaction_and_balances_close(self):
                    visited.append('audit')
                    if defect == 'skip':
                        raise SkipTest('timeout')
                    self.assertNotEqual(defect, 'audit')

                def test_the_kernel_a_path_that_cannot_post_returns_needs_review(self):
                    visited.append('paths')
                    if defect == 'old-stub':
                        self.fail('Error 20702: Parity mode paths is not built yet.')
                    self.assertNotIn(defect, ('paths', 'masked'))

            if defect in ('masked', 'unexpected'):
                expectedFailure(StandIn.test_the_kernel_a_path_that_cannot_post_returns_needs_review)

            with self.subTest(defect=defect), patch.object(kernel, 'KernelInLibreOffice', StandIn), \
                    patch.object(parity, 'SOFFICE', 'stand-in'), TemporaryDirectory() as temp:
                receipt = nightly.run_shard(suite, 1, Path(temp), named=NAMED, on=ON)
                self.assertCountEqual(visited, ['base', 'audit', 'paths'])
                self.assertEqual(receipt['counts'], {'compared': 3})
                self.assertEqual(receipt['state'], {'none': 'pass', 'skip': 'timeout'}.get(
                    defect, 'error'), receipt['reasons'])

    def test_all_fifteen_suites_are_runnable_and_listed(self) -> None:
        self.assertEqual(len(nightly.REGISTRY), 15)
        self.assertEqual([s.id for s in nightly.REGISTRY if not s.built], [])
        jobs = nightly.list_shards()['include']
        self.assertEqual((len(jobs), sum(job['needs_calc'] for job in jobs)), (62, 58))
        with TemporaryDirectory() as scratch:
            found = receipts(Path(scratch))
        text = nightly.summary_markdown(verdict(found), found, nightly.REGISTRY)
        self.assertIn('## Not built: 0 suites, 0 planned shards\n', text)

    def test_every_unit_is_a_task_of_the_plan(self) -> None:
        if not TASKS.is_file():
            self.skipTest(f'{TASKS.relative_to(ROOT)} is not on this branch: it arrives with the integration branch')
        tasks = {task['id'] for task in json.loads(TASKS.read_text(encoding='utf-8'))['tasks']}
        self.assertEqual(sorted({suite.unit for suite in nightly.REGISTRY} - tasks), [])

    def test_the_commands_that_need_no_calc_start_without_the_engine_modules(self) -> None:
        self.assertNotRegex(Path(nightly.__file__).read_text(encoding='utf-8'), r'(?m)^(import|from) (engine|test)_')


class ProductNightly(TestCase):
    """Require evidence across all six workers, with no workbook libraries on the verification job."""

    def test_sheet_routes(self) -> None:
        import nightly_product_states as states
        import nightly_reports as reports

        suites = {suite.id: suite for suite in nightly.REGISTRY}
        for name, run, shards, pins, changes, seconds in (
                ('product-states', states.run, 6, states.PINS, states.READ_CHANGES, 3600.),
                ('shown-verdict', reports.verdict, 1, reports.VERDICT_PINS, (), 1800.)):
            suite = suites[name]
            self.assertEqual((suite.run, suite.shards, suite.pins, suite.read_changes, suite.limit_s),
                             (run, shards, pins, changes, seconds))
            self.assertEqual((suite.unit, suite.needs_calc, suite.input_route), ('cp3-k6', True, 'sheet'))
        self.assertEqual(states.READ_CHANGES, ('context Plan!R38C1: n 1 0 0 0 -> n 0 0 0 0',))

    def test_discovery_and_candidate_join_with_standard_library_only(self) -> None:
        from test_nightly_product_states import ProductShards

        matrix = subprocess.run([sys.executable, '-S', nightly.__file__, '--list-shards'], check=True,
                                capture_output=True, text=True)
        self.assertEqual(json.loads(matrix.stdout), nightly.list_shards())
        registry = [suite for suite in nightly.REGISTRY if suite.id == 'product-states']
        rows = [dict(row, schema=nightly.SCHEMA_VERSION, registry=nightly.registry_digest(registry), host=ON, **NAMED)
                for row in ProductShards().receipts()]

        def verdict(data: list[Receipt]) -> nightly.Run:
            return nightly.verify(data, registry, commit=NAMED['commit'], tree=NAMED['tree'])

        self.assertEqual(verdict(rows).state, 'green')
        program = '''import sys, json, nightly_parity as n
r = [suite for suite in n.REGISTRY if suite.id == 'product-states']
result = n.verify(json.load(sys.stdin), r, commit='c' * 40, tree='d' * 40)
if result.state != 'green':
    raise ValueError(result)
'''
        subprocess.run([sys.executable, '-S', '-c', program], input=json.dumps(rows), cwd=ROOT / 'tests',
                       text=True, check=True)
        self.assertEqual(verdict(rows[:-1]).state, 'incomplete')
        rows[1]['state'] = 'timeout'
        self.assertEqual(verdict(rows).suites['product-states'][0], 'timeout')
        rows[1]['state'] = 'pass'
        rows[1]['changed_on_read'].append('unexpected')
        self.assertEqual(verdict(rows).suites['product-states'][0], 'read-changed')
        rows[1]['changed_on_read'].pop()
        record = json.loads(rows[5]['named'][0])
        rows[5]['named'] = [json.dumps(dict(record, parts='e' * 64), sort_keys=True)]
        self.assertEqual(nightly.suite_state(registry[0], rows), ('pass', []))
        self.assertEqual(verdict(rows).state, 'red')
        self.assertIn('parts digest', str(verdict(rows).suites['product-states']))


class ConversionNightly(TestCase):
    """Exercise the routes offline. Only real Calc receipts can pass the scheduled suite."""

    def setUp(self):
        import conversion_challenge as challenge
        import conversion_matrix as matrix
        import engine_conversion_fixture as fixture

        self.suite = next(s for s in nightly.REGISTRY if s.id == 'conversion')
        self.create = self.enterContext(patch.object(parity, 'create_profile', return_value=parity.Outcome('done', .1)))
        self.enterContext(patch.object(parity, 'install_profile'))
        self.host = self.enterContext(patch.object(parity, 'run_macro', side_effect=AssertionError('unexpected host')))
        self.tree = self.enterContext(patch.object(fixture.quote, 'tools_tree', return_value='a' * 40))
        self.recorded = self.enterContext(patch.object(fixture, 'run'))
        self.recorded_active = {name: 'allowance differs' if name in fixture.APART else 'matched'
                                for name in fixture.controls.names()}
        self.recorded.return_value = range(197801), self.recorded_active
        names = ['texas-example', *(f'{s}-{p}' for s in ('ca', 'fl', 'tx', 'ks', 'or', 'mo') for p in ('single', 'joint'))]
        self.plans = {name: {'default': 0, 'mandatory': 75, 'last': 95} for name in names}
        for status in ('single', 'joint'):
            self.plans['ks-' + status] = {'default': 0, 'last': 68}
            self.plans['or-' + status] = {'default': 0, 'marketplace': 63, 'mandatory': 75, 'last': 98}
        self.active = {f'{name}/{selector}': 'matched' if selector == 'default' and name not in fixture.APART
                       else 'allowance differs' for name, years in self.plans.items() for selector in years}
        self.enterContext(patch.object(matrix, 'population', return_value=self.plans))
        self.run_limit = matrix.run_limit
        self.matrix = self.enterContext(patch.object(matrix, 'run_limit'))
        self.decimal = self.enterContext(patch.object(fixture, 'probes', return_value=range(855)))
        self.challenge = self.enterContext(patch.object(challenge, 'run', return_value=range(959)))

    def test_five_groups_and_every_verified_value(self):
        self.assertEqual((self.suite.unit, self.suite.shards, self.suite.limit_s), ('cp3-k8b', 5, 1800.))
        self.matrix.side_effect = [(range(n), self.active) for n in (856488, 122904, 107928)]
        runs = [self.suite.run(i, 5, 1800.) for i in range(1, 6)]
        self.assertEqual([m.compared for m in runs], [197801, 856488, 122904, 107928, 1814])
        self.assertEqual([c.args[3] for c in self.matrix.call_args_list], [250000., .49, 0.])
        for call in (self.recorded, self.decimal, self.challenge):
            call.assert_called_once()
            self.assertTrue(0. < call.call_args.kwargs['limit'] <= 1800.)
        self.assertNotEqual(self.decimal.call_args.args[2], self.challenge.call_args.args[2])
        counted = Counter()
        for m in runs:
            self.assertEqual(m.state, 'pass')
            self.assertEqual(m.compared, sum(m.compared_by_field.values()))
            counted.update(m.counts)
        self.assertEqual(dict(counted), self.suite.pins)
        self.assertEqual(dict(counted), {'compared': 1286935, 'recorded': 197801, 'matrix-250000': 856488,
                                         'matrix-0.49': 122904, 'matrix-0': 107928, 'decimal': 855, 'challenge': 959,
                                         'I9f matched': 75, 'I9f allowance differs': 94})

        # Pass genuine adapter outputs through the normal serializer and verifier.
        registry = [self.suite]

        def verdict_of(rows):
            checked = nightly.verify(rows, registry, commit=NAMED['commit'], tree=NAMED['tree'])
            self.assertIn('Nightly parity: ' + checked.state, nightly.summary_markdown(checked, rows, registry))
            return checked.state

        clock = iter([1., 1801.] * 5)
        with (TemporaryDirectory() as scratch, patch.object(parity, 'SOFFICE', 'stand-in'),
              patch.object(nightly, 'time', SimpleNamespace(monotonic=clock.__next__))):
            for i in range(1, 6):
                runner = replace(self.suite, run=lambda index, *_: runs[index - 1])
                nightly.run_shard(runner, i, Path(scratch), registry=registry, named=NAMED, on=ON)
            rows = nightly.load(Path(scratch))
            for i in range(1, 6):
                clock = iter([0., math.nextafter(1800., math.inf)])
                with self.subTest(shard=i), patch.object(nightly, 'time', SimpleNamespace(monotonic=clock.__next__)):
                    late = replace(self.suite, run=lambda index, *_: copy.deepcopy(runs[index - 1]))
                    stopped = nightly.run_shard(late, i, Path(scratch) / 'late', registry=registry, named=NAMED, on=ON)
                    self.assertEqual((stopped['seconds'], stopped['state']), (1800., 'timeout'))
        self.assertEqual(verdict_of(rows[::-1]), 'green')
        mac = dict(ON, os='macOS-15.2-arm64', arch='arm64', python='3.13.2', image='not named',
                   libreoffice='LibreOffice 26.8.3.1 ' + 'a' * 40)
        self.assertEqual(verdict_of([dict(rows[0], host=mac), *rows[1:]]), 'green')
        bad_hosts = [None, [], {}, dict(ON, python='none'), dict(ON, os='unknown'), dict(ON, arch='none')]
        bad_hosts.extend(dict(ON, libreoffice=value) for value in (
            'missing', 'unknown (exit 1)', 'not used', 'LibreOffice stand-in', 'LibreOffice 24x2', '24.2.7.2'))
        for key in ON:
            bad_hosts.append({k: v for k, v in ON.items() if k != key})
            bad_hosts.extend(dict(ON, **{key: bad}) for bad in (' ', False))
        for bad in bad_hosts:
            with self.subTest(host=bad):
                self.assertEqual(verdict_of([*rows[:2], dict(rows[2], host=bad), *rows[3:]]), 'incomplete')
        for bad in (1, 1., 'true', None):
            with self.subTest(clean=bad):
                self.assertEqual(verdict_of([dict(rows[0], clean=bad), *rows[1:]]), 'incomplete')
        for bad in (None, [{'foreign': 'missing'}], [{'path': 'x', 'year': '0', 'field': 'x', 'impact': nightly.IMPACTS[0],
                                                     'expected': 'a', 'actual': 'b'}]):
            with self.subTest(first=bad):
                self.assertEqual(verdict_of([dict(rows[0], first=bad), *rows[1:]]), 'red')
        self.assertEqual(verdict_of(rows[:-1]), 'incomplete')
        self.assertEqual(verdict_of([*rows, rows[0]]), 'incomplete')
        self.assertEqual(verdict_of([*rows[:4], dict(rows[4], state='timeout')]), 'red')
        for i in range(5):
            for field, bad in [('seconds', n) for n in (True, '1', None, 0, -1, 1800.01, float('nan'), float('inf'))] + [
                    ('limit_s', 0), ('limit_s', 1801), ('of', 5.), ('shard', True), ('named', ['foreign']),
                    ('compared', float(rows[i]['compared']))]:
                with self.subTest(shard=i + 1, field=field, bad=bad):
                    edited = copy.deepcopy(rows)
                    edited[i][field] = bad
                    self.assertEqual(verdict_of(edited), 'red')
        for change in ('swap', 'active', 'foreign', 'counts', 'field', 'combined'):
            with self.subTest(change=change):
                edited = copy.deepcopy(rows)
                first, second, last = edited[1], edited[2], edited[4]
                if change == 'swap':
                    first['shard'], second['shard'] = 3, 2
                if change == 'active':
                    first['counts']['I9f matched'] += 1
                    second['counts']['I9f matched'] -= 1
                if change == 'foreign':
                    first['counts']['extra'] = 0
                if change == 'counts':
                    first['counts']['matrix-250000'] = 856488.
                if change == 'field':
                    first['compared_by_field'] = {'unrelated': first['compared']}
                if change == 'combined':
                    last['compared_by_field'] = {'decimal': 1814}
                self.assertEqual(verdict_of(edited), 'red')
                self.assertEqual(nightly.suite_state(self.suite, edited)[0], 'differ')

    def test_incomplete_capture_or_changed_allowance_split_is_red(self):
        for shard, total in ((0, 5), (6, 5), (1, 4), (True, 5), (1., 5), (1, 5.)):
            with self.assertRaises(ValueError):
                self.suite.run(shard, total, 1800.)
        self.recorded.return_value = range(197240), self.recorded_active
        self.matrix.return_value = range(856488), {**self.active, 'texas-example/last': 'matched'}
        self.challenge.return_value = range(942)
        for shard in (1, 2, 5):
            with self.subTest(shard=shard), self.assertRaises(AssertionError):
                self.suite.run(shard, 5, 1800.)

        for index, count, data, call in ((1, 197801, self.recorded_active, self.recorded),
                                          (2, 856488, self.active, self.matrix)):
            for change in ('exchange', 'order', 'foreign'):
                with self.subTest(shard=index, change=change):
                    changed = dict(data)
                    good = next(k for k in data if data[k] == 'matched')
                    bad = next(k for k in data if data[k] != 'matched')
                    if change == 'exchange':
                        changed[bad], changed[good] = changed[good], changed[bad]
                    elif change == 'order':
                        changed = dict(reversed(list(changed.items())))
                    else:
                        changed['foreign'] = changed.pop(good)
                    call.return_value = range(count), changed
                    with self.assertRaisesRegex(AssertionError, 'I9f'):
                        self.suite.run(index, 5, 1800.)

    def test_host_stops_do_not_credit_an_earlier_success(self):
        import engine_conversion_fixture as fixture

        for bad in (True, 0., -1., math.nan, math.inf):
            with self.subTest(limit=bad), self.assertRaises(ValueError):
                self.suite.run(1, 5, bad)
        self.create.assert_not_called()
        for duration, expected in ((120., 'pass'), (math.nextafter(120., math.inf), 'timeout'),
                                   (True, 'error'), (0., 'error'), (math.nan, 'error'), (math.inf, 'error')):
            with self.subTest(duration=duration):
                self.create.return_value = parity.Outcome('done', duration)
                self.recorded.reset_mock()
                self.assertEqual(self.suite.run(1, 5, 1800.).state, expected)
                self.assertEqual(self.recorded.call_count, int(expected == 'pass'))
        self.create.return_value = parity.Outcome('failed', 121., 'profile fault')
        self.assertIn('profile fault', self.suite.run(1, 5, 1800.).detail)
        self.create.return_value = parity.Outcome('done', .1)

        # The subprocess duration omits the setup before launch. Check the entire call.
        for job_limit, elapsed, status in ((1800., 120., 'pass'), (1800., 120.01, 'timeout'),
                                           (10., 11., 'timeout')):
            now = 0.

            def delayed_profile(profile: Path, *, limit: float) -> parity.Outcome:
                """Report a timely subprocess despite a possible late return to its caller."""
                nonlocal now
                now += elapsed
                return parity.Outcome('done', limit - .01)

            with (self.subTest(job_limit=job_limit, elapsed=elapsed),
                  patch.object(nightly.time, 'monotonic', side_effect=lambda: now),
                  patch.object(parity, 'create_profile', side_effect=delayed_profile),
                  patch.object(parity, 'install_profile') as install):
                self.assertEqual(self.suite.run(1, 5, job_limit).state, status)
                self.assertEqual(install.call_count, int(status == 'pass'))

        for status, state in (('timeout', 'timeout'), ('failed', 'error'), ('missing', 'missing-host')):
            self.challenge.side_effect = fixture.HostStopped(parity.Outcome(status, 1., 'challenge stopped'))
            measured = self.suite.run(5, 5, 1800.)
            self.assertEqual((measured.state, measured.compared), (state, 0))
            self.assertIn('challenge stopped', measured.detail)

        self.challenge.side_effect = None
        now = 0.

        def prepare(test: TestCase, profile: Path, folder: Path, **kwargs: Any) -> fixture.Ledger:
            """Charge request generation separately from the checks in the adapter and in transport."""
            nonlocal now
            folder.mkdir()
            now += elapsed
            return fixture.execute(test, profile, folder, {(3, 0, 53, 1): -0.}, 'conversion', 1, **kwargs)

        def tree() -> str:
            """Consume one fake second for every source check."""
            nonlocal now
            now += 1.
            return 'a' * 40

        self.tree.side_effect = tree
        self.host.side_effect = None
        self.host.return_value = parity.Outcome('timeout', 1., 'simulated stop')
        with patch.object(nightly.time, 'monotonic', side_effect=lambda: now):
            for shard, worker in ((1, self.recorded), (5, self.decimal), (5, self.challenge)):
                worker.side_effect = prepare
                for elapsed in (7., 17., 20.):
                    with self.subTest(shard=shard, worker=worker, elapsed=elapsed):
                        self.host.reset_mock()
                        before = now
                        result = self.suite.run(shard, 5, 20.)
                        self.assertEqual((result.state, result.compared), ('timeout', 0))
                        if elapsed == 7.:
                            self.host.assert_called_once()
                            # Three pre-launch tree reads. A fourth check runs during cleanup.
                            self.assertEqual(now - before, 11.)
                            self.assertEqual(self.host.call_args.kwargs['limit'], 10.)
                        else:
                            self.host.assert_not_called()
                        self.assertEqual(self.create.call_args.kwargs['limit'], 19.)
                worker.side_effect = None
        self.tree.side_effect = None
        self.host.side_effect = AssertionError('unexpected host')
        for shard, call in ((1, self.recorded), (2, self.matrix), (5, self.decimal)):
            with self.subTest(shard=shard):
                call.reset_mock()
                self.create.reset_mock()
                with patch.object(nightly.time, 'monotonic', side_effect=[0., 1800.]):
                    self.assertEqual(self.suite.run(shard, 5, 1800.).state, 'timeout')
                call.assert_not_called()
                self.create.assert_not_called()
        self.matrix.return_value = range(122904), self.active
        for shard, call, key in ((1, self.recorded, 'limit'), (3, self.matrix, 'timeout')):
            with self.subTest(shard=shard), patch.object(nightly.time, 'monotonic', side_effect=[3., 5., 6., 7., 10.]):
                self.assertEqual(self.suite.run(shard, 5, 1800.).state, 'pass')
                self.assertEqual(call.call_args.kwargs[key], 1793.)
                self.assertEqual(call.call_args.kwargs['deadline'], 1803.)
        self.challenge.reset_mock()
        with patch.object(nightly.time, 'monotonic', side_effect=[17., 19., 20., 21., 26., 1817.]):
            self.assertEqual(self.suite.run(5, 5, 1800.).state, 'timeout')
        self.assertEqual(self.decimal.call_args.kwargs['limit'], 1791.)
        self.challenge.assert_not_called()

    def test_equal_active_counts_do_not_excuse_exchanging_years(self):
        import conversion_matrix as matrix
        import engine_conversion_fixture as fixture

        def capture(test, profile, target, inputs, expected, *args):
            target.mkdir(parents=True)
            return expected

        expected = {(i, 1, 1, 1): 0. for i in range(1, 235)}
        labels = list(self.active.values())
        for exchanged in (False, True):
            if exchanged:
                labels[0], labels[1] = labels[1], labels[0]
            self.assertEqual(Counter(labels), {'matched': 9, 'allowance differs': 30})
            with (self.subTest(exchanged=exchanged), TemporaryDirectory() as tmp,
                  patch.object(matrix, 'export', return_value=expected), patch.object(matrix, 'verify_population'),
                  patch.object(matrix.conversion_capture, 'capture', side_effect=capture),
                  patch.object(fixture, 'classify', side_effect=labels) as classify):
                args = self, Path('profile'), Path(tmp), 0., self.plans
                if exchanged:
                    with self.assertRaisesRegex(AssertionError, 'texas-example/default'):
                        self.run_limit(*args)
                    self.assertEqual(classify.call_count, 1)
                    self.assertEqual(classify.call_args.args[1], 6)
                else:
                    self.assertEqual(self.run_limit(*args), (expected, self.active))
                    self.assertEqual([c.args[1] for c in classify.call_args_list], list(range(6, 235, 6)))

    def test_tools_changed_after_installation_voids_a_checked_answer(self):
        self.tree.side_effect = ['a' * 40, 'b' * 40]
        with self.assertRaisesRegex(ValueError, 'tools tree'):
            self.suite.run(1, 5, 1800.)
        self.recorded.assert_called_once()

    def test_signed_zero_regression_is_a_difference_with_exact_coordinates(self):
        import engine_conversion_fixture as fixture

        def corrupt(test: TestCase, profile: Path, folder: Path, *, limit: float, deadline: float) -> fixture.Ledger:
            """Simulate a one-cell signed zero ledger."""
            folder.mkdir()
            return fixture.execute(test, profile, folder, {(3, 0, 53, 1): -0.}, 'conversion', 1,
                                   limit=limit, deadline=deadline)

        def capture(profile, entry, env, *, done, started, limit):
            started.write_text('started')
            done.write_text('done')
            fixture.io.write_ledger(done.parent / 'actual.txt', {(3, 0, 53, 1): 0.})
            return parity.Outcome('done', 1.)

        before = parity.FIRST_DIFFERENCES
        self.recorded.side_effect = corrupt
        self.host.side_effect = capture
        with TemporaryDirectory() as scratch, patch.object(parity, 'SOFFICE', 'stand-in'):
            receipt = nightly.run_shard(self.suite, 1, Path(scratch), named=NAMED, on=ON)
        self.assertEqual(parity.FIRST_DIFFERENCES, before)
        self.assertEqual((receipt['state'], receipt['differing']), ('differ', 1))
        self.assertEqual(receipt['first'], [{'path': 'conversion request 3 group 0', 'year': '53',
                                            'field': 'requested', 'impact': nightly.IMPACTS[0],
                                            'expected': (-0.).hex(), 'actual': (0.).hex()}])

    def test_transport_rejects_stale_partial_or_sign_changed_capture(self):
        import engine_conversion_fixture as fixture

        key = (1, 0, 53, 1)

        seconds = 1.

        def substitute(profile, entry, env, *, done, started, limit):
            self.assertEqual((entry, limit), (fixture.ENTRY, 77.))
            if change != 'no start':
                started.write_text('started')
            done.write_text('failed' if change == 'failed' else 'done')
            if change == 'error':
                (done.parent / 'error.txt').write_text('fault')
            if change == 'manifest':
                (done.parent / 'manifest.txt').write_text('changed')
            if change != 'stale':
                fixture.io.write_ledger(done.parent / 'actual.txt', {key: 0. if change == 'sign' else -0.})
            return parity.Outcome('done', seconds)

        self.host.side_effect = substitute
        for change in ('ok', 'failed', 'no start', 'stale', 'error', 'manifest', 'sign'):
            with self.subTest(change=change), TemporaryDirectory() as tmp:
                folder = Path(tmp)
                fixture.io.write_ledger(folder / 'actual.txt', {key: -0.})
                execute = partial(fixture.execute, self, folder / 'profile', folder, {key: -0.}, 'conversion', 1,
                                  limit=77.)
                if change == 'ok':
                    self.assertEqual(execute()[key].hex(), (-0.).hex())
                else:
                    with self.assertRaises((AssertionError, FileNotFoundError)):
                        execute()

        change = 'ok'
        for seconds in (77., math.nextafter(77., math.inf), True, -1., 0., math.inf, math.nan):
            with self.subTest(seconds=seconds), TemporaryDirectory() as tmp:
                folder = Path(tmp)
                execute = partial(fixture.execute, self, folder / 'profile', folder, {key: -0.}, 'conversion', 1,
                                  limit=77.)
                if seconds == 77.:
                    self.assertEqual(execute()[key].hex(), (-0.).hex())
                else:
                    with self.assertRaises(fixture.HostStopped) as stopped:
                        execute()
                    state = 'timeout' if math.isfinite(seconds) and seconds > 77. else 'failed'
                    self.assertEqual(stopped.exception.outcome.status, state)

        seconds = 76.99
        for elapsed in (77., math.nextafter(77., math.inf)):
            with (self.subTest(elapsed=elapsed), TemporaryDirectory() as tmp,
                  patch.object(fixture.time, 'monotonic', side_effect=[0., elapsed])):
                folder = Path(tmp)
                execute = partial(fixture.execute, self, folder / 'profile', folder, {key: -0.}, 'conversion', 1,
                                  limit=77.)
                if elapsed == 77.:
                    self.assertEqual(execute()[key].hex(), (-0.).hex())
                else:
                    with self.assertRaisesRegex(fixture.HostStopped, 'timeout'):
                        execute()


class PairNightly(TestCase):
    """The 20 scheduled groups must use fresh record captures and cover every ranked replay."""

    def setUp(self):
        import market_thousand as runs

        self.runs = runs
        self.suite = next(s for s in nightly.REGISTRY if s.id == 'pairs')
        self.plan = object()
        self.enterContext(patch.object(runs, 'texas', return_value=self.plan))
        self.enterContext(patch.object(runs, 'invoke', side_effect=AssertionError('unexpected host')))
        self.capture = self.enterContext(patch.object(runs, 'capture'))

    def test_twenty_fresh_shards_and_the_complete_population(self):
        seen = []

        def answer(folder, plan, block, limit, *, replay):
            self.assertIs(plan, self.plan)
            self.assertFalse(replay)
            self.assertFalse(folder.exists())
            self.assertEqual(limit, self.suite.limit_s)
            seen.append(block)
            return self.runs.block_counts(block), 12.

        self.assertEqual(self.suite.shards, 20)
        self.capture.side_effect = answer
        results = [self.suite.run(i, 20, self.suite.limit_s) for i in range(1, 21)]
        self.assertEqual(seen, list(range(1, 21)))
        combined = Counter()
        for result in results:
            self.assertEqual(result.state, 'pass')
            self.assertEqual(result.compared, sum(result.compared_by_field.values()))
            combined.update(result.counts)
        self.assertEqual(dict(combined), self.suite.pins)
        self.assertEqual(dict(combined), dict(compared=5160407, paths=2033, pairs=1000, stresses=33, rows=2036,
                                              ranked=3, years=122185, trial=273007, audit=4887400, blanks=303181,
                                              metadata=4072, negative_zeros=0))

    def test_wrong_shard_missing_replay_and_stopped_host(self):
        for i, count in ((0, 20), (21, 20), (1, 19)):
            with self.assertRaises(ValueError):
                self.suite.run(i, count, 600.)
        self.capture.return_value = (dict(self.runs.block_counts(4), ranked=0), 12.)
        with self.assertRaises(ValueError):
            self.suite.run(4, 20, 600.)
        for status, state in (('missing', 'missing-host'), ('failed', 'error'), ('timeout', 'timeout')):
            self.capture.side_effect = self.runs.HostStopped(parity.Outcome(status, 1., 'rank replay stopped'))
            measured = self.suite.run(4, 20, 600.)
            self.assertEqual((measured.state, measured.compared), (state, 0))
            self.assertIn('rank replay stopped', measured.detail)


class MarketNightly(TestCase):
    """Only a complete normal five-pair run can satisfy one recorded household."""

    def setUp(self):
        self.suite = next(s for s in nightly.REGISTRY if s.id == 'full')

    def test_distinct_recorded_households_and_separate_large_batch(self):
        import python_baseline as baseline
        names = tuple(h.name for h in baseline.households() if h.kind in ('state', 'example'))
        self.assertEqual(nightly.MARKET_CASES, names)
        self.assertEqual((len(set(names)), self.suite.shards, self.suite.limit_s), (13, 13, 900))
        self.assertEqual(self.suite.pins, {'compared': 13 * 595823, 'rank_ids': 39, 'pairs': 65, 'paths': 13 * 43,
                                          **{name: 1 for name in names}})
        pairs = next(s for s in nightly.REGISTRY if s.id == 'pairs')
        self.assertTrue(pairs.built)
        self.assertIn('1,000', pairs.what)

    def test_market_carries_plan_identity_and_counts_only_after_verification(self):
        import engine_year_opening as opening
        import python_baseline as baseline
        import python_baseline_model
        import saved_ledger

        @dataclass
        class Risk:
            seed: int
            vary_inflation: bool
            pairs: int = 1000

        @dataclass
        class Plan:
            risk: Risk

        seen = []
        ok = parity.Outcome('done', 1.)

        def write(folder, household, mode='normal'):
            name, plan = household
            self.assertEqual(mode, 'normal')
            seen.append((name, plan))
            folder.mkdir()
            (folder / 'manifest.txt').write_bytes(b'count_strategy 1' if fault == 'strategy' else b'count_strategy 0')

        def read(folder, plan):
            self.assertEqual(plan, seen[-1][1])
            self.assertEqual((folder / 'done.txt').read_text(), 'done')
            if fault == 'difference':
                raise ValueError('changed market text')
            return 595820 if fault == 'short' else 595823

        def run(profile, entry, env, *, done, limit, started):
            self.assertEqual((entry, limit), ('Standard.ParityMarket.ParityMarket_Run', 900))
            self.assertEqual((done.parent, started), (Path(env[parity.FOLDER_VARIABLE]), done.parent / 'started.txt'))
            if fault == 'changed':
                (done.parent / 'manifest.txt').write_bytes(b'other')
            done.write_text('done')
            return parity.Outcome('timeout', 1.) if fault == 'timeout' else ok

        fake = SimpleNamespace(sources=lambda: {'EngineMarketRows': 'source'}, write_request=write, read_answer=read)

        def load(overrides):
            index = nightly.MARKET_CASES.index(overrides['name'])
            return Plan(Risk(100 + index, bool(index % 2)))

        def recorded(name):
            return {'entered': {'overrides': {'name': name}}}

        with TemporaryDirectory() as tmp, patch.dict(sys.modules, market_full=fake), \
                patch.object(parity, 'SOFFICE', 'stand-in'), patch.object(parity, 'create_profile', return_value=ok), \
                patch.object(parity, 'install_profile') as install, patch.object(parity, 'run_macro', run), \
                patch.object(opening, 'run_household', lambda name, plan: (name, plan)), \
                patch.object(baseline, 'read', recorded), patch.object(python_baseline_model, 'entered', load), \
                patch.object(saved_ledger, 'entries', lambda record: record['entered']['overrides']):
            fault = ''
            receipts = [nightly.run_shard(self.suite, i, Path(tmp), named=NAMED, on=ON) for i in range(1, 14)]
            self.assertEqual(nightly.suite_state(self.suite, receipts), ('pass', []))
            self.assertEqual(seen, [(name, Plan(Risk(100 + i, bool(i % 2), 5)))
                                    for i, name in enumerate(nightly.MARKET_CASES)])
            self.assertEqual([call.args[1] for call in install.call_args_list], [fake.sources()] * 13)
            self.assertEqual(nightly.suite_state(self.suite, receipts[:-1] + receipts[:1])[0], 'differ')
            for fault in ('timeout', 'difference', 'short', 'changed', 'strategy'):
                with self.subTest(fault=fault):
                    receipt = nightly.run_shard(self.suite, 1, Path(tmp), named=NAMED, on=ON)
                    self.assertEqual(receipt['state'], 'timeout' if fault == 'timeout' else 'error')
                    self.assertEqual(receipt['compared'], 0)
            with self.assertRaises(ValueError):
                self.suite.run(1, 12, 900)


class Summary(TestCase):
    """N7: every count is printed, each from the receipt, and a difference is labelled by what a household sees."""

    def test_a_difference_is_classed_by_what_a_household_would_see(self) -> None:
        cases = (('Year!status', 1.0, 2.0, 0), ('Funding!request', 1.0, 1.0000000000000002, 0),
                 ('Year!shortfall_age', 70.0, 71.0, 1), ('Trial!failing', 0.0, 1.0, 1),
                 ('Year!wages', 100.49, 100.5, 3), ('Year!wages', 100.5, 100.50999, 4), ('Year!wages', 100.004, 100.005, 4),
                 ('Year!wages', -0.0, 0.0, 5), ('Year!wages', 1.0, 1.0000000000000002, 5), ('Year!wages', 2.5, 3.5, 3),
                 ('Year!wages', -0.5, -0.49999, 3), ('Year!wages', 1e300, float('inf'), 3), ('Year!wages', 0.125, 0.135, 4),
                 # A rate, an index, a divisor, an age, a share or a law cell feeds every later figure, whatever its size.
                 ('Year!cpi', 1.03, 1.0301, 2), ('Policy!niit_rate', 0.038, 0.0381, 2),
                 ('Assume!returns_retired_taxable', 0.05, 0.054, 2), ('Year!rmd_divisor', 26.5, 26.500000000000004, 2),
                 ('Year!age', 64.0, 65.0, 2), ('Policy!aca_band_1_low', 0.021, 0.0211, 2), ('Law!D144', 0.1, 0.11, 2),
                 # A field the registry holds no unit for is not taken to be a dollar amount.
                 ('Kernel!unknown', 1.0, 1.0000000000000002, 2),
                 # A whole number of cents shows another cent, or another dollar.
                 ('Pay!fixed_employer_cents_by_owner_primary', 12348.0, 12349.0, 4),
                 ('Pay!fixed_employer_cents_by_owner_primary', 12349.0, 12351.0, 3),
                 # The stub kernel echoes doubles; each is read as a dollar amount, by face value.
                 ('Stub!echo', 1.0, 1.0000000000000002, 5))
        for name, expected, actual, index in cases:
            with self.subTest(name, expected=expected, actual=actual):
                self.assertEqual(nightly.impact_class(name, expected.hex(), actual.hex()), nightly.IMPACTS[index])
        # Every facts field has the unit the facts contract gives it: 92 of the 207 are money.
        units = Counter(nightly.field_unit(name) for name in parity.FACT_FIELDS)
        self.assertEqual(units, Counter({'usd_nominal': 90, 'rate': 64, 'share': 25, 'flag': 8, 'count': 5, 'year': 4,
                                         'age': 3, 'index': 3, 'code': 2, 'usd_cents': 2, 'years': 1}))
        self.assertEqual(sum(units[unit] for unit in nightly.MONEY), 92)
        self.assertEqual((nightly.shown(2.5, 0), nightly.shown(-2.5, 0), nightly.shown(-0.001, 2), nightly.shown(1.005, 2)),
                         ('3', '-3', '0.00', '1.01'))

    def test_the_differences_kept_are_the_highest_classes_first(self) -> None:
        found = Measured()
        for year in range(25):
            found.differ('household a', year, 'Year!wages', (1.0).hex(), (1.0000000000000002).hex())
        found.differ('household a', 30, 'Run!status', (1.0).hex(), (2.0).hex())
        found.differ('household a', 31, 'Year!cpi', (1.0).hex(), (1.0000000000000002).hex())
        self.assertEqual(found.by_impact, {'less than a cent': 25, 'status or request': 1, nightly.IMPACTS[2]: 1})
        self.assertEqual(len(found.first), nightly.FIRST)
        self.assertEqual([(one['field'], one['year']) for one in found.first[:3]],
                         [('Run!status', '30'), ('Year!cpi', '31'), ('Year!wages', '0')])
        self.assertEqual(found.first[-1]['year'], str(nightly.FIRST - 3))

    def test_a_measure_a_suite_does_not_fill_is_named_not_shown_as_zero(self) -> None:
        with TemporaryDirectory() as scratch:
            found = receipts(Path(scratch))
        text = nightly.summary_markdown(verdict(found), found, REGISTRY)
        beta = text.split('## beta: pass\n')[1].split('\n## ')[0]
        for row in ('- near-zero years: not measured by this suite', '- refusals: not measured by this suite',
                    '- years between two dollars, by state: not measured by this suite'):
            self.assertIn(row + '\n', beta)
        self.assertNotIn('not measured', text.split('## alpha: pass\n')[1].split('\n## ')[0])
        self.assertIn('- impact classes: money fields by the displayed dollar and cent;', text)

    def test_the_summary_prints_every_count(self) -> None:
        with TemporaryDirectory() as scratch:
            found = receipts(Path(scratch))
        planted = (('Year!status', 1.0, 2.0), ('Year!shortfall_age', 70.0, 71.0), ('Year!wages', 100.49, 100.5),
                   ('Year!wages', 100.004, 100.005), ('Year!wages', 1.0, 1.0000000000000002))
        for name, expected, actual in planted:
            differ(found[2], name, expected, actual)
        found[2]['seconds'] = 55.5
        run = verdict(found)
        text = nightly.summary_markdown(run, found, REGISTRY)
        self.assertTrue(text.startswith('# Nightly parity: red\n'))
        self.assertEqual(text.count(nightly.LIBREOFFICE_ONLY), 1)
        beta = text.split('## beta: differ\n')[1].split('\n## ')[0]
        for row in ('- values: compared 4, differing 5, missing 0, extra 0, repeated 0',
                    '- pinned counts: compared 4, cases 2',
                    '- differing by field: Year!status 1, Year!shortfall_age 1, Year!wages 3',
                    f'- differing by impact: status or request 1, shortfall age or failing trial 1, {nightly.IMPACTS[2]} 0, '
                    'a displayed dollar 1, a displayed cent 1, less than a cent 1',
                    '- changed on read: 1; -0 -> 0', '- known failures: 2; one|field|path; two|field|path',
                    '- seconds: 55.5 against a limit of 60 a shard, 1 shards', '- reason: shard 1: 5 values differing',
                    '    - household path 1 year 3 Year!wages (less than a cent): expected 0x1.0000000000000p+0, '
                    'got 0x1.0000000000001p+0'):
            self.assertIn(row + '\n', beta)
        alpha = text.split('## alpha: pass\n')[1].split('\n## ')[0]
        for row in ('- values: compared 6, differing 0', '- near-zero years: 1 in VBA, 1 in Python',
                    '- refusals in VBA: InputAboveCap 2; in Python: InputAboveCap 2',
                    '- years between two dollars, by state: OR 6', '- seconds: 0.0 against a limit of 60 a shard, 2 shards'):
            self.assertIn(row, alpha)
        self.assertIn('## Near limit: beta\n', text)
        self.assertIn('## Not built: 1 suites, 3 planned shards\n\n- gamma (unit cp3-k4, 3 shards)', text)
        # Every figure a suite's rows print is a figure of its receipt (or a sum over its shards); none is made up.
        held = {str(number) for number in re.findall(r'\d+(?:\.\d+)?', json.dumps(found[2]))} | {'60'}
        rows = [row for row in beta.splitlines() if not row.startswith(('    - ', '- stand-in'))]
        self.assertEqual(sorted(set(re.findall(r'\d+(?:\.\d+)?', ' '.join(rows))) - held), [])
        self.assertEqual(sum(found[2]['by_impact'].values()), 5)
        calm = [*found[:2], dict(found[2], seconds=1.0)]
        self.assertIn('## Near limit: none\n', nightly.summary_markdown(verdict(calm), calm, REGISTRY))


class Adapters(TestCase):
    """Each built suite's function carries what the engines' comparison found into its receipt (stand-ins, no Calc)."""

    def reasons(self, run: Callable[..., Measured], **pins: int) -> list[str]:
        """Why one shard of a suite with this function and these pins ends ``differ``."""
        suite = Suite('delta', 'ops-nightly-parity', 'a stand-in', 'transport', run=run, pins=pins, needs_calc=False)
        with TemporaryDirectory() as scratch:
            receipt = nightly.run_shard(suite, 1, Path(scratch), named=NAMED, on=ON)
        self.assertEqual((receipt['state'], receipt['detail']), ('differ', ''))
        return receipt['reasons']

    def test_each_suite_carries_what_the_engines_found_into_the_receipt(self) -> None:
        import engine_fixture as fixture
        import engine_fixture_workbook as workbook
        import engine_state_calc as calc
        # Load all generated case methods before replacing fixture inputs for the adapter.
        import test_engine_state_calc as reader_suite
        import engine_state_cases as cases

        def report(**counts: object) -> parity.ParityReport:
            """A stand-in comparison of one value, with the counts given."""
            return parity.ParityReport(**{'compared': 1, 'compared_by_field': {'Stub!echo': 1}, **counts})

        for name in ('missing', 'extra', 'repeated'):
            one = partial(lambda *_, name: nightly.from_reports({'part': report(**{name: 1})}), name=name)
            self.assertEqual(self.reasons(one, compared=1), [f'shard 1: 1 values {name}'])
        self.assertIn('without a decision: Stub!log', self.reasons(
            lambda *_: nightly.from_reports({'part': report(not_gated_fields=('Stub!log',))}), compared=1)[0])
        done = parity.Outcome('done', 0.0)
        found = SimpleNamespace(households={'a': report(), 'b': report(missing=1)}, unlisted=['stray'], absent=['b'],
                                refusal_cases=29, refusals=['case 7: VBA accepted, Python refused'])
        with patch.multiple(parity, create_profile=lambda *_: done, install_profile=lambda *_: None,
                            run_facts=lambda *_, **__: (done, found), run_codec=lambda *_, **__: (done, 1),
                            run_transform=lambda *_, **__: (done, report())), \
                patch.multiple(fixture, fixture_households=dict, export_facts=lambda *_: None), \
                patch.object(workbook, 'build_fixture'), patch.object(calc, 'install'), \
                patch.object(calc, 'run_case', return_value=(None, object())), \
                patch.object(cases, 'judge', return_value=SimpleNamespace(cells_compared=1, failures=('B2',), result='no')):
            self.assertEqual(self.reasons(nightly.facts, compared=2, households=2, refusal_cases=28), [
                'shard 1: 1 values missing', 'shard 1: 1 values extra', 'count households is 1, pinned 2',
                'count refusal_cases is 29, pinned 28',
                'a failure that is not pinned: refusal case 7: VBA accepted, Python refused'])
            self.assertEqual(self.reasons(partial(nightly.codec, count=3), compared=1, doubles=3, doubles_changed=0),
                             ['count doubles_changed is 1, pinned 0'])
            self.assertEqual(self.reasons(lambda *_: nightly.run_states(2, 2, 60.0), compared=9, cases=9),
                             ['shard 1: 9 values differing'])

        # The shard above excludes the sheet sample. Exercise the actual writer and readers here.
        from xml.etree import ElementTree
        from zipfile import ZipFile
        from openpyxl import Workbook
        from xlsx_values import X, sheet_parts

        def sample_book(folder: Path, *, variant: str) -> Path:
            """Supply a blank input sheet without loading any macro package."""
            folder.mkdir()
            path = folder / 'fixture.xlsx'
            book = Workbook()
            book.active.title = workbook.ENTRY_SHEET
            book.save(path)
            return path

        sent = parity.sample_values(2001)

        def inspect(profile: Path, path: Path, folder: Path, commands: list[str]) -> SimpleNamespace:
            """Read the sheet bytes before simulating the two documented Value2 changes."""
            self.assertEqual(commands, ['cells Engine_Inputs 5 2 2002 cells.txt', 'inputs inputs.txt'])
            with ZipFile(path) as archive:
                sheet = ElementTree.fromstring(archive.read(sheet_parts(archive)['Engine_Inputs']))
            cells = {cell.attrib['r']: float(cell.findtext(X + 'v')) for cell in sheet.iter(X + 'c')}
            self.assertEqual(len(cells), 2001)
            held = [cells[f'E{i}'] for i in range(2, 2003)]
            self.assertEqual(list(map(fixture.bits, held)), list(map(fixture.bits, sent)))
            fixture.write_values(folder / 'cells.txt', held)
            held[1], held[27] = 0.0, 1.0
            fixture.write_blocks(folder / 'inputs.txt', {'Samples': [[value] for value in held]})
            return SimpleNamespace(outcome=done)

        with patch.object(parity, 'create_profile', return_value=done), patch.object(calc, 'install'), \
                patch.object(workbook, 'build_fixture', sample_book), patch.object(cases, 'CASES', ()), \
                patch.object(calc, 'run_commands', inspect):
            measured = nightly.run_states(1, 1, 60.0)
            with patch.object(fixture, 'read_values', return_value=[0.0] * 2001), self.assertRaises(ValueError):
                nightly.run_states(1, 1, 60.0)
            for row in (['0.0'], [False], [0.0, 0.0]):
                with self.subTest(row=row), patch.object(fixture, 'read_blocks', return_value={'Samples': [row] * 2001}), \
                        self.assertRaisesRegex(ValueError, 'single numeric sample'):
                    nightly.run_states(1, 1, 60.0)
        self.assertIs(reader_suite.CASES, cases.CASES)
        self.assertIs(reader_suite.build_fixture, workbook.build_fixture)
        self.assertEqual(sum(name.startswith('test_case_') for name in vars(reader_suite.EngineStatesInCalc)), 18)
        self.assertEqual(measured.counts['read'], 2001)
        self.assertEqual(measured.changed_on_read, [' -> '.join(pair) for pair in calc.VALUE2_CHANGES])

    def test_the_seeded_vba_suite_carries_the_year_receipt_and_the_unbuilt_seeds(self) -> None:
        import engine_funding_years as years

        def written(folder: Path, found: object) -> None:
            """Stand in for the export and the run: VBA's receipt counts one fault Python's does not."""
            folder.mkdir(parents=True, exist_ok=True)
            (folder / 'receipt.txt').write_text('funded 1\nunfunded 0\nreview 0\nrefused 0\nfault 1\n'
                                                'second_passes 0\nallowance 0\n', encoding='ascii')
            (folder / 'receipt_expected.txt').write_text('funded 1\nunfunded 0\nreview 0\nrefused 0\nfault 0\n'
                                                         'second_passes 0\nallowance 0\n', encoding='ascii')

        done = parity.Outcome('done', 0.0)
        report = parity.ParityReport(compared=1, compared_by_field={'Solve!margin': 1})
        with patch.multiple(parity, create_profile=lambda *_: done, install_profile=lambda *_: None,
                            run_macro=lambda *_, **__: done, compare=lambda *_, **__: report), \
                patch.object(years, 'seeded', lambda seed, count: ([], Counter({'no aim point': 1}))), \
                patch.object(years, 'write_years', written):
            self.assertEqual(self.reasons(partial(nightly.seeded_vba, first=0, count=2), compared=1, seeds=2,
                                          built=0, unbuilt=2, funded=1, fault=0), [
                'count fault is 1, pinned 0',
                "a failure that is not pinned: receipt {'funded': '1', 'unfunded': '0', 'review': '0', 'refused': "
                "'0', 'fault': '1', 'second_passes': '0', 'allowance': '0'} is not Python's {'funded': '1', "
                "'unfunded': '0', 'review': '0', 'refused': '0', 'fault': '0', 'second_passes': '0', "
                "'allowance': '0'}"])

    def test_the_words_suite_passes_its_own_receipt_check_when_every_word_is_right(self) -> None:
        # The words runner, with the macro run stood in by Python's own words (no Calc), through run_shard and the
        # receipt check with the suite's real pins: a run with every word right is a pass, and its compared count
        # is the sum of its counts by field (the check found 29 compared and none by field before the fix).
        import engine_market_export as export

        def run_macro(_: Path, __: str, variables: dict[str, str], **___: object) -> parity.Outcome:
            """Write words.txt as the harness does, from Python's generator, for every trial asked."""
            folder = Path(variables[parity.FOLDER_VARIABLE])
            rows = (folder / 'trials.txt').read_text(encoding='ascii').splitlines()[1:]
            lines = [f'{seed} {trial} ' + ' '.join(f'{word:08X}' for word in export.stream_words(
                int(seed), int(trial), int(years))) for seed, trial, years in (row.split(' ') for row in rows)]
            (folder / 'words.txt').write_text('\n'.join(lines) + '\n', encoding='ascii')
            return parity.Outcome('done', 0.0)

        suite = {suite.id: suite for suite in nightly.REGISTRY}['words']
        done = parity.Outcome('done', 0.0)
        with TemporaryDirectory() as scratch, patch.multiple(
                parity, SOFFICE='soffice', create_profile=lambda *_: done, install_profile=lambda *_: None,
                run_macro=run_macro):
            receipt = nightly.run_shard(suite, 1, Path(scratch), named=NAMED, on=ON)
        self.assertEqual((receipt['state'], receipt['reasons']), ('pass', []))
        self.assertEqual((receipt['compared'], receipt['compared_by_field']), (29, {'Words!word': 29}))


class Identity(TestCase):
    """A receipt names the checkout's commit and tree, and a tree with an untracked file is not clean."""

    def test_an_untracked_or_changed_file_makes_the_checkout_not_clean(self) -> None:
        with TemporaryDirectory(prefix='nightly-identity-') as scratch:
            root = Path(scratch)

            def git(*arguments: str) -> str:
                """Run git in the scratch repository with a fictional identity."""
                return subprocess.run(['git', '-C', str(root), '-c', 'user.name=Pat Example', '-c',
                                       'user.email=pat@example.com', *arguments], capture_output=True, text=True,
                                      check=True).stdout.strip()

            git('init', '-q')
            (root / 'plan.txt').write_text('one\n', encoding='ascii')
            git('add', 'plan.txt')
            git('commit', '-q', '-m', 'one')
            named = nightly.identity(root)
            self.assertEqual(named, {'commit': git('rev-parse', 'HEAD'), 'tree': git('rev-parse', 'HEAD^{tree}'),
                                     'clean': True})
            for change in (lambda: (root / 'stray.txt').write_text('two\n', encoding='ascii'),
                           lambda: ((root / 'stray.txt').unlink(), (root / 'plan.txt').write_text('two\n'))):
                change()
                self.assertFalse(nightly.identity(root)['clean'])
                with TemporaryDirectory() as out:
                    for suite in REGISTRY[:2]:
                        for shard in range(1, suite.shards + 1):
                            nightly.run_shard(suite, shard, Path(out), registry=REGISTRY,
                                              named=nightly.identity(root), on=PYTHON_ONLY)
                    run = nightly.verify(nightly.load(Path(out)), REGISTRY, commit=named['commit'], tree=named['tree'])
                self.assertEqual(run.state, 'incomplete')
                self.assertIn('clean is False, not True', '\n'.join(run.reasons))


class PlantedChange(TestCase):
    """The codec suite in headless LibreOffice with a stub wrong by one unit in the last place (needs Calc)."""

    def test_a_planted_one_ulp_change_fails_by_field(self) -> None:
        from test_engine_parity import STUB_ENTRY, WRONG_BODY, stub

        count = 2001
        wrong = replace(nightly.REGISTRY[0], limit_s=300.0, pins={
            'compared': len(parity.transform_expected(parity.sample_values(count))), 'doubles': count, 'doubles_changed': 0},
            run=partial(nightly.codec, count=count, extra={'ParityStub': stub(WRONG_BODY)}, entry=STUB_ENTRY))
        with TemporaryDirectory(prefix='nightly-planted-') as scratch:
            receipt = nightly.run_shard(wrong, 1, Path(scratch), named=NAMED, on=ON)
            listed = (Path(scratch) / 'differences-codec-1-1.txt').read_text(encoding='ascii')
        if receipt['state'] in ('missing-host', 'timeout'):
            if nightly.required():
                self.fail(f'{nightly.REQUIRE}=1 and the planted change did not run: {receipt["detail"]}')
            self.skipTest(f'planted change skipped ({receipt["detail"]}); {nightly.REQUIRE}=1 makes this a failure')
        self.assertEqual((receipt['state'], receipt['detail']), ('differ', ''))
        self.assertEqual((receipt['by_field'], receipt['by_impact']), ({'Stub!echo': 2}, {'less than a cent': 2}))
        self.assertEqual(receipt['reasons'], ['shard 1: 2 values differing'])
        run = nightly.verify([receipt], [wrong], commit=NAMED['commit'], tree=NAMED['tree'])
        text = nightly.summary_markdown(run, [receipt], [wrong])
        self.assertEqual(run.state, 'red')
        for row in (' Stub!echo (less than a cent): expected -0x0.0p+0, got 0x0.0p+0',
                    ' Stub!echo (less than a cent): expected 0x1.0000000000000p+0, got 0x1.0000000000001p+0'):
            self.assertIn(row, text)
            self.assertIn(row, listed)
        print(f'\nplanted change in LibreOffice: {receipt["compared"]} values compared, {receipt["differing"]} differing, '
              f'both in Stub!echo and less than a cent, in {receipt["seconds"]} s')


class LedgerNightly(TestCase):
    def test_registry_and_bad_partitions(self) -> None:
        suite = next(s for s in nightly.REGISTRY if s.id == 'ledger')
        self.assertTrue(suite.built)
        self.assertEqual(suite.pins['compared'], 1424779)
        self.assertEqual(suite.pins['years'], 3070)
        self.assertEqual(suite.pins['plans'], 71)
        self.assertEqual(suite.pins['negative_zeros'], 61)
        self.assertEqual(suite.pins['subnormals'], 129)
        for shard, of in ((0, 1), (1, 2), (2, 1)):
            with self.assertRaises(ValueError):
                suite.run(shard, of, 120.)

    def test_controls_must_run_and_pass(self) -> None:
        from unittest import TestResult
        self.assertEqual(len(set(nightly.LEDGER_CONTROLS)), 7)
        self.assertEqual(len(nightly.LEDGER_CONTROLS), 7)
        for defect in ('omission', 'skipped', 'expectedFailures', 'failures', 'errors', 'unexpectedSuccesses'):
            result = TestResult()
            result.testsRun = 6 if defect == 'omission' else 7
            if defect != 'omission':
                setattr(result, defect, [('ledger', 'wrong')])
            with self.subTest(defect=defect), self.assertRaises(ValueError):
                nightly.check_ledger_controls(result)

    def test_host_failures_and_exact_written_view(self) -> None:
        import engine_fixture
        import engine_parity as parity
        import engine_year_opening as opening
        import test_written_rows as rows
        from types import SimpleNamespace

        key = (1, 1, 8, 1)
        def check(defect: str) -> Measured:
            def run(_profile, _entry, env, **options):
                folder = Path(env[parity.FOLDER_VARIABLE])
                self.assertTrue(0 < options['limit'] <= 60)
                if defect == 'timeout':
                    return parity.Outcome('timeout', 60.)
                data = {key: 0. if defect == 'sign' else -0.}
                if defect == 'different key':
                    data = {(1, 1, 9, 1): -0.}
                file = folder / 'actual_ledger.txt'
                engine_fixture.write_ledger(file, data)
                if defect == 'repeated':
                    file.write_bytes(file.read_bytes() * 2)
                (folder / 'answered.txt').write_text('2' if defect == 'posted' else '1')
                return parity.Outcome('done', .1)

            with (patch.object(opening, 'opening_households', return_value={'tiny': object()}),
                  patch.object(opening, 'cohorts', return_value={'facts': ['tiny']}),
                  patch.object(nightly, 'ledger_controls', return_value={'controls': 7}),
                  patch.object(opening, 'run_household', return_value=SimpleNamespace(opened=[1])),
                  patch.object(opening, 'write_supplied'),
                  patch.object(rows, 'expected', return_value={key: -0.}),
                  patch.object(parity, 'create_profile', return_value=parity.Outcome('done', 0.)),
                  patch.object(parity, 'install_profile'), patch.object(parity, 'run_macro', side_effect=run)):
                return nightly.ledger(1, 1, 60.)

        exact = check('')
        self.assertEqual((exact.compared, exact.counts['negative_zeros']), (1, 1))
        self.assertEqual(exact.compared_by_field, {rows.NAMES[0]: 1})
        self.assertEqual(check('timeout').state, 'timeout')
        self.assertEqual(check('sign').differing, 1)
        keys = check('different key')
        self.assertEqual((keys.missing, keys.extra), (1, 1))
        self.assertEqual(check('repeated').repeated, 1)
        with self.assertRaises(ValueError):
            check('posted')


class ZPhaseNightly(TestCase):
    """The historical B3 comparison needs the ordinary nightly plus every original and observed market run."""

    def test_phase_requires_both_populations(self) -> None:
        """An opt-in phase never falls back to ordinary green or accepts a partial replay."""
        import hashlib
        from contextlib import ExitStack
        from unittest.mock import Mock
        import nightly_b3 as b

        with TemporaryDirectory() as tmp, ExitStack() as guards:
            root = Path(tmp).resolve()
            folder, captures, spec = root / 'raw', root / 'pilot', root / 'phase.json'
            folder.mkdir()
            captures.mkdir()
            source = {key: NAMED[key] for key in ('commit', 'tree')}
            plan = dict(schema='B3-nightly-1', phase='P1', source=source, nightly=str(folder),
                        pilot=str(captures), archive_sha256=b.archive_digest(captures), prior=None)
            spec.write_text(json.dumps(plan))
            digest = hashlib.sha256(spec.read_bytes()).hexdigest()
            common = ['--b3-phase', str(spec), '--b3-sha256', digest]
            collect = ['--all', '--out', str(folder), *common]
            verify = ['--verify', str(folder), *common]
            host = dict(ON, os='macOS-test', arch='arm64', libreoffice=b.pilot.receipts.HOST)
            guards.enter_context(patch.object(b, 'mac_host', return_value=dict(host, build='26A1')))
            guards.enter_context(patch.object(nightly, 'identity', return_value=NAMED))
            guards.enter_context(patch.object(b.pilot, 'authorize'))
            pin = dict(source=source, plans={})
            replay = guards.enter_context(patch.object(b, 'verify_pilot', return_value=pin))
            for extra in [['--shard', 'full/1/13'], ['--suite', 'full'], ['--all'], common,
                          ['--verify', str(folder)], ['--list-shards'], ['--b3-result-sha256', digest]]:
                with self.subTest(extra=extra), redirect_stderr(io.StringIO()), self.assertRaises(SystemExit):
                    nightly.main(collect + extra)
            with redirect_stderr(io.StringIO()), self.assertRaises(SystemExit):
                nightly.main(verify)
            runner = Mock(return_value=1)
            self.assertEqual(b.run_phase(collect, runner), 1)
            replay.assert_not_called()
            self.assertFalse((root / 'phase.result.json').exists())

            def simulate(args: list[str]) -> int:
                """Simulate an already judged nightly, leaving all phase checks real."""
                if '--all' in args:
                    (folder / 'summary.md').write_text('# Nightly parity: green\n')
                    for suite in nightly.REGISTRY:
                        for i in range(1, suite.shards + 1):
                            stem = f'{suite.id}-{i}-{suite.shards}'
                            receipt = dict(**NAMED, suite=suite.id, shard=i, of=suite.shards, schema=1,
                                           registry=nightly.registry_digest(), limit_s=suite.limit_s, seconds=1,
                                           state='pass', reasons=[], host=host if suite.needs_calc else
                                           dict(host, libreoffice='not used'))
                            if suite.id == 'full':
                                receipt['counts'] = {'compared': 595823, 'rank_ids': 3, 'pairs': 5,
                                                     'paths': 43, nightly.MARKET_CASES[i-1]: 1}
                            if suite.id == 'pairs':
                                counts = b.pilot.runs.block_counts(i)
                                receipt['counts'] = dict(counts, compared=counts['trial'] + counts['audit'])
                            (folder / f'receipt-{stem}.json').write_text(json.dumps(receipt))
                            (folder / f'differences-{stem}.txt').write_text(f'{suite.id} shard {i} of {suite.shards}: pass\n')
                if '--summary' in args:
                    Path(args[args.index('--summary') + 1]).write_text('# Nightly parity: green\n')
                return 0

            with self.assertRaises(ValueError):
                b.run_phase([*collect[:-1], '0' * 64], simulate)
            self.assertEqual(b.run_phase(collect, simulate), 0)
            result = root / 'phase.result.json'
            verify.extend(['--b3-result-sha256', hashlib.sha256(result.read_bytes()).hexdigest()])
            output = root / 'judge.md'
            checked = verify + ['--expect-tree', source['tree'], '--expect-commit', source['commit'],
                                '--expect-schema', '1', '--summary', str(output)]
            self.assertEqual(b.run_phase(checked, simulate), 0)
            self.assertEqual(output.read_bytes(), (folder / 'summary.md').read_bytes())
            self.assertEqual(replay.call_count, 2)
            with patch.object(b, 'mac_host', return_value=dict(host, build='26B1')), self.assertRaises(ValueError):
                b.run_phase(verify, simulate)
            for key, wrong in (('--expect-tree', 'd' * 39), ('--expect-schema', '2'), ('--expect-commit', 'd' * 40)):
                with self.subTest(key=key), self.assertRaises(ValueError):
                    b.run_phase(verify + [key, wrong], simulate)
            with self.assertRaises(ValueError):
                b.run_phase(collect, simulate)
            file = folder / 'receipt-full-1-13.json'
            raw = file.read_bytes()
            original = json.loads(raw)
            for delta in [dict(seconds=float('nan')), dict(seconds=901), dict(state='differ'), dict(host=ON),
                          dict(counts=dict(original['counts'], pairs=4)), dict(shard=True), dict(clean=1)]:
                file.write_text(json.dumps(original | delta))
                with self.subTest(delta=delta), self.assertRaises(ValueError):
                    b.run_phase(verify, simulate)
                file.write_bytes(raw)
            with patch.object(b, 'verify_pilot', side_effect=ValueError('Missing leg')), self.assertRaises(ValueError):
                b.run_phase(verify, simulate)
            guard = captures / 'unreviewed'
            guard.touch()
            with self.assertRaises(ValueError):
                b.run_phase(verify, simulate)
            guard.unlink()
            # P6 consumes the externally reviewed P1 result and the P1 financial pin.
            other = dict(commit='e' * 40, tree='f' * 40)
            between = dict(plan, phase='P6', source=other, prior=dict(
                result=str(result), sha256=verify[-1], commit=source['commit']))
            with patch.object(nightly, 'identity', return_value=dict(other, clean=True)), \
                    patch.object(b.pilot, 'check_pin') as compare:
                b.phase_source(between, pin)
                compare.assert_called_once()
                guard.touch()
                with self.assertRaises(ValueError):
                    b.phase_source(between, pin)
                guard.unlink()
                file.write_bytes(raw + b' ')
                with self.assertRaises(ValueError):
                    b.phase_source(between, pin)
                file.write_bytes(raw)
                with self.assertRaises(ValueError):
                    b.phase_source(dict(between, prior=None), pin)
                with self.assertRaises(ValueError):
                    b.phase_source(between, pin, outputs=(captures / 'summary.md',))
            result.unlink()
            with self.assertRaises((OSError, ValueError)):
                b.run_phase(verify, simulate)


class ZPilotEvidence(TestCase):
    """Exercise phase replay with disposable inputs, real pilot locks and no host."""

    def test_all_pilot_legs(self) -> None:
        """All 26 sessions reprice, and even rejected attempts remain in the archive."""
        import platform
        from contextlib import ExitStack
        from hashlib import sha256

        import market_b3_pilot as pilot
        import nightly_b3_pilot as evidence

        source = dict(commit='a' * 40, tree='b' * 40)
        identity = dict(source, platform='macOS-26.7.3-arm64-arm-64bit', python='3.12.16')
        records = {}
        with TemporaryDirectory() as tmp, ExitStack() as stack:
            root = Path(tmp).resolve() / 'raw'
            for name, (numbers, ranks, reuse, years) in pilot.PINS.items():
                for leg in pilot.LEGS:
                    folder = root / name / leg
                    folder.mkdir(parents=True)
                    (folder / '.lock').touch()
                    common = dict(host=pilot.receipts.HOST, limit_s=21600.,
                                  binding=dict(case=name, leg=leg, source=identity))
                    number = 1
                    if (name, leg) == ('ks-single', 'original'):
                        number = 2
                        prior = folder / 'attempt-0001'
                        prior.mkdir()
                        failed = dict(common, status='failed', attempt=1, total_s=21602., error='timeout')
                        (prior / 'receipt.json').write_text(json.dumps(failed))
                    attempt = folder / f'attempt-{number:04}'
                    raw = attempt / 'capture'
                    raw.mkdir(parents=True)
                    (raw / 'control').write_bytes(b'disposable')
                    counts = dict(cells=595823, rank_ids=3, paths=2033, ranked=3, contexts=4073, stresses=33,
                                  numbers=numbers, texts=4075, blanks=595823-numbers-4075, negative_zeros=0,
                                  reusable=reuse, ranks=list(ranks), inputs={'plan': 'a' * 64},
                                  tape_values=6*(2036*years+{4: 106, 36: 16, 60: 25}[years]),
                                  financial_values='b' * 64, ordered_tape='c' * 64)
                    record = dict(common, attempt=number, status='passed', counts=counts, files=pilot.runs.files(raw),
                                  macro_s=21600., total_s=21603.)
                    records[name, leg] = record
                    (attempt / 'receipt.json').write_text(json.dumps(record))
            for key, value in [('system', 'Darwin'), ('machine', 'arm64'), ('platform', identity['platform']),
                               ('python_version', identity['python'])]:
                stack.enter_context(patch.object(platform, key, return_value=value))
            stack.enter_context(patch.object(pilot.runs, 'identity', return_value=identity))
            stack.enter_context(patch.object(pilot, 'identity', side_effect=lambda n, l: records[n, l]['binding']))
            stack.enter_context(patch.object(pilot, 'plan_for', side_effect=lambda n: n))
            for owner, method in [(pilot, 'launch'), (pilot, 'write_pin'), (pilot.parity, 'soffice_version')]:
                stack.enter_context(patch.object(owner, method, side_effect=AssertionError('read only')))
            compare = stack.enter_context(patch.object(
                pilot, 'compare', side_effect=lambda path, n, l, plan: records[n, l]['counts']))
            session = stack.enter_context(patch.object(pilot, 'session', wraps=pilot.session))
            pin = evidence.archive_digest(root)
            self.assertEqual(evidence.verify_pilot(root, source, pin), pilot.phase_pin(records))
            self.assertEqual(compare.call_count, 26)
            self.assertEqual(session.call_count, 26)
            self.assertTrue(all(c.kwargs['verify'] and not c.kwargs['resume'] for c in session.call_args_list))
            self.assertEqual(evidence.archive_digest(root), pin)
            for wrong in ('0' * 64, pin.upper()):
                with self.subTest(pin=wrong), self.assertRaises(ValueError):
                    evidence.verify_pilot(root, source, wrong)
            with self.assertRaises(ValueError):
                evidence.verify_pilot(root, dict(source, tree='d' * 40), pin)
            with patch.object(platform, 'system', return_value='Linux'), self.assertRaises(ValueError):
                evidence.verify_pilot(root, source, pin)
            old = root / 'ks-single/original/attempt-0001/receipt.json'
            final = old.parent.parent / 'attempt-0002/receipt.json'
            for path, change in [(old, {'limit_s': 21599}), (old, {'host': 'other'}), (final, {'macro_s': 21601}),
                                 (final, {'limit_s': 21601}), (final, {'host': 'other'})]:
                saved = path.read_bytes()
                path.write_text(json.dumps(json.loads(saved) | change))
                with self.subTest(change=change, path=path), self.assertRaises(ValueError):
                    evidence.verify_pilot(root, source, evidence.archive_digest(root))
                path.write_bytes(saved)
            extra = root / 'unknown'
            extra.mkdir()
            with self.assertRaises(ValueError):
                evidence.verify_pilot(root, source, evidence.archive_digest(root))
            extra.rmdir()
            extra.hardlink_to(old)
            with self.assertRaises(ValueError):
                evidence.archive_digest(root)
            extra.unlink()
            extra.symlink_to(old)
            with self.assertRaises(ValueError):
                evidence.archive_digest(root)
            extra.unlink()
            with patch.object(evidence, 'archive_digest', side_effect=[pin, sha256(b'changed').hexdigest()]), \
                    self.assertRaises(ValueError):
                evidence.verify_pilot(root, source, pin)


if __name__ == '__main__':
    main()
