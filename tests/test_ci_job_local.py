"""Offline controls for the five scoped workflow jobs. No Docker, network or workbook host."""
from __future__ import annotations

from copy import deepcopy
from importlib.metadata import packages_distributions
from pathlib import Path
from tempfile import TemporaryDirectory
import re
import shutil
import subprocess
import sys
import unittest
from unittest.mock import patch
import json

import ci_job_local as local
from ci_container_local import NODE_PIN, PACKAGES
from test_ci_artifacts_local import examples

# Load each named file in a fresh interpreter where only the packages a job installs can be imported.
LOAD = '''
import sys
from pathlib import Path
import unittest

blocked, *files = sys.argv[1:]
sys.modules.update(dict.fromkeys(blocked.split(',')))
sys.path[:0] = ['tools', 'tests']
failed = []
for file in files:
    loader = unittest.TestLoader()
    loader.discover(str(Path(file).parent), Path(file).name)
    if loader.errors:
        failed.append(f'{file}: {loader.errors[0].strip().splitlines()[-1]}')
    elif Path(file).stem not in sys.modules:
        failed.append(f'{file}: not loaded')
sys.exit('\\n'.join(failed) or 0)
'''


def unavailable() -> list[str]:
    """The modules of this host's environment that no job installs, such as the workflow reader's own PyYAML."""
    def name(owner: str) -> str:
        """Spell a distribution as the locked list does."""
        return re.sub('[-_.]+', '-', owner).lower()
    return sorted(top for top, owners in packages_distributions().items() if not set(map(name, owners)) & set(PACKAGES))


class JobTests(unittest.TestCase):
    def setUp(self) -> None:
        self.workflow = local.read()
        self.scope = local.Scope("a" * 40, "b" * 40, "full")

    def test_exact_pair_and_rejections(self) -> None:
        """Retain all six run bodies, setup, transfers, clocks and exclusions from the two individual plans."""
        pair = (
            ('structure_and_reports', 'Lint the VBA port rules and test the engine packaging, skeleton and parity harness'),
            ('engine_base_calc', 'package'),
        )
        jobs = [j for j, _ in pair]
        result = local.plan(self.workflow, self.scope, jobs, pair)
        first, second = [local.plan(self.workflow, self.scope, [job], step) for job, step in pair]
        self.assertEqual(first[0], second[0])
        self.assertEqual(result, [*first, second[1]])
        self.assertEqual([(x.job, x.part, x.timeout, len(x.steps)) for x in result], [
            ('fresh_workbooks', '', 2700, 9), ('structure_and_reports', '', 5400, 7),
            ('engine_base_calc', 'package', 9000, 7)])
        self.assertEqual([(s['uses'], s['with']['name']) for x in result for s in x.steps
                          if s.get('uses') in (local.UPLOAD, local.DOWNLOAD)],
                         [(local.UPLOAD, 'fresh-workbooks'), (local.UPLOAD, 'engine-candidate'),
                          (local.DOWNLOAD, 'fresh-workbooks'), (local.DOWNLOAD, 'engine-candidate')])
        local.require_runtime(result, {'node': None})
        for wrong in (pair[:1], pair[::-1], pair + pair, pair[:1] * 2,
                      (local.EARLY_NODE, pair[1]), (pair[0], (local.ENGINE, 'base'))):
            with self.subTest(target=wrong), self.assertRaises(ValueError):
                local.plan(self.workflow, self.scope, jobs, wrong)
        for wrong in (jobs[:1], jobs[::-1], jobs + jobs, [local.FRESH, *jobs]):
            with self.subTest(jobs=wrong), self.assertRaises(ValueError):
                local.plan(self.workflow, self.scope, wrong, pair)
        with self.assertRaises(ValueError):
            local.plan(self.workflow, local.Scope('a' * 40, 'b' * 40, 'integration'), jobs, pair)

        # A changed second prerequisite can never be discarded in favor of a matching first plan.
        good = [first, second]
        second[0].steps[4]['run'] += ' false'
        plan_pair = local.plan
        with patch.object(local, 'plan', side_effect=good), self.assertRaisesRegex(ValueError, 'prerequisite'):
            plan_pair(self.workflow, self.scope, jobs, pair)

        # Re-pinning an ordinary job alone must not silently reapprove the paired subset.
        for name in (local.FRESH, *jobs):
            data = deepcopy(self.workflow)
            job = data['jobs'][name]
            command = next(s for s in reversed(job['steps']) if 'run' in s)
            command['run'] += '  '
            digest = local.sha256(json.dumps(job, sort_keys=True, separators=(',', ':')).encode()).hexdigest()
            with (self.subTest(job=name), patch.dict(local.JOB_PINS, {name: digest}),
                  patch.object(local, 'ENGINE_DISPATCH', local.sha256(command['run'].encode()).hexdigest()
                               if name == local.ENGINE else local.ENGINE_DISPATCH), self.assertRaises(ValueError)):
                local.plan(data, self.scope, jobs, pair)

    def test_pair_failed_build_stops_consumers(self) -> None:
        """A failed producer cannot leave a completion record or start either consumer."""
        with TemporaryDirectory() as tmp:
            argv = ['ci_job_local.py', '--out', tmp, '--sha', self.scope.sha, '--tree', self.scope.tree,
                    '--route', 'full', '--two-routes']
            with (patch('sys.argv', argv), patch.object(local.ci_container_local, 'require_preflight', return_value={}),
                  patch.object(local, 'run_job', side_effect=local.ChildError('incomplete')) as run,
                  self.assertRaises(local.ChildError)):
                local.main()
            run.assert_called_once()
            self.assertEqual(run.call_args.args[0].job, local.FRESH)
            root = Path(tmp) / 'local-jobs'
            self.assertFalse((root / 'finished.json').exists())
            plan = json.loads((root / 'plan.json').read_text())
            self.assertEqual(plan['target'], [list(row) for row in local.ci_container_local.TWO_ROUTES])

    def test_real_three_job_chain_and_all_matrix_instances(self) -> None:
        history = 'python tests/prepare_history.py'
        readers = {'structure_and_reports', 'risk_tests', 'published_workbook_calc', 'engine_facts_calc',
                   'engine_funding', 'engine_base_calc', 'release_workbook'}
        for name, job in self.workflow['jobs'].items():
            steps = [step.get('run') for step in job['steps']]
            self.assertEqual(steps.count(history), int(name in readers), name)
            if name in readers:
                self.assertTrue(steps[steps.index(history) - 1].startswith('python -m pip install'), name)
        jobs = local.plan(self.workflow, self.scope, ['published_workbook_calc', 'release_workbook'])
        self.assertEqual([x.job for x in jobs], ['fresh_workbooks', 'published_workbook_calc', 'release_workbook'])
        matrix = local.plan(self.workflow, self.scope, ['engine_base_calc'])
        self.assertEqual([x.part for x in matrix[1:]], list(local.PARTS))
        self.assertEqual(len(matrix), 18)
        narrow = local.plan(self.workflow, self.scope, ['engine_base_calc'], 'grid-3')
        self.assertEqual([x.part for x in narrow], ['', 'grid-3'])
        self.assertEqual(narrow[-1].steps[-1]['env']['PART'], 'grid-3')
        cutover = local.plan(self.workflow, self.scope, [local.ENGINE], 'cutover')
        self.assertEqual([x.part for x in cutover], ['', 'cutover'])
        self.assertEqual(cutover[1].steps[-1]['env']['PART'], 'cutover')
        self.assertNotIn((local.ENGINE, 'cutover'), local.ci_container_local.TWO_ROUTES)
        with self.assertRaises(ValueError):
            local.plan(self.workflow, self.scope, [local.ENGINE], 'cutover-future')

        # Every file a command of any job names must load with the job's own packages alone.
        root = Path(__file__).resolve().parents[1]
        text = '\n'.join(step.get('run', '') for job in self.workflow['jobs'].values() for step in job['steps'])
        found = re.findall(r"-s (\S+)\s+(?:\\\s+)?-p '([^']+)'", text)
        files = {str(path.relative_to(root)) for folder, pattern in found for path in (root / folder).glob(pattern)}
        files.update(re.findall(r'\b(?:tests|tools)/\w+\.py', text))
        named = {f'tests/{name}.py' for name in re.findall(r'\btest_\w+', text)}
        files.update(name for name in named if (root / name).is_file())
        self.assertIn('tests/test_cutover_phase_3m.py', files)
        self.assertIn('tests/cutover/check_registered_modes.py', files)
        self.assertIn('yaml', unavailable())
        command = [sys.executable, '-B', '-W', 'ignore', '-c', LOAD, ','.join(unavailable()), *sorted(files)]
        result = subprocess.run(command, cwd=root, capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stderr)

    def test_exact_market_parts_require_calc_and_the_measured_dispatch(self) -> None:
        """Hyphenated market names select exact arms. Only reader and grid dispatch by number."""
        for part in ('market', 'market-kernel', 'market-paths', 'cutover'):
            selected = local.plan(self.workflow, self.scope, [local.ENGINE], part)
            self.assertEqual([s.part for s in selected], ['', part])
            self.assertEqual(selected[-1].steps[-1]['env'], {
                'PART': part, 'ENGINE_PARITY_REQUIRE_CALC': '1', 'ENGINE_MARKET_MUTANTS': '1'})

        for before, after in (('market-kernel)', 'market-*)'), ('market-paths)', 'market-paths) exit 0'),
                              ('test_market_rows.MarketRowsInCalc', 'test_engine_fixture'),
                              ('cutover)', 'cutover) exit 0'), ('-k CandidateInCalc', '-k PreviewControls'),
                              ('market-kernel)', 'market-paths)')):
            data = deepcopy(self.workflow)
            step = data['jobs'][local.ENGINE]['steps'][-1]
            self.assertIn(before, step['run'])
            step['run'] = step['run'].replace(before, after)
            with self.subTest(change=after), self.assertRaises(ValueError):
                local.plan(data, self.scope, [local.ENGINE], 'market-kernel')
        for key in ('ENGINE_PARITY_REQUIRE_CALC', 'ENGINE_MARKET_MUTANTS'):
            data = deepcopy(self.workflow)
            data['jobs'][local.ENGINE]['steps'][-1]['env'][key] = '0'
            with self.subTest(variable=key), self.assertRaises(ValueError):
                local.plan(data, self.scope, [local.ENGINE])

    def test_selecting_node_requires_a_measured_runtime_before_the_job_chain(self) -> None:
        """A missing runtime blocks its checks but leaves the targeted Python step available."""
        full = local.plan(self.workflow, self.scope, ['structure_and_reports'])
        with self.assertRaisesRegex(ValueError, 'Node'):
            local.require_runtime(full, {'node': None})
        for mismatch in ('v22.17.0', 'v24.23.0', NODE_PIN | {'arch': 'x64'}, NODE_PIN | {'sha256': '0' * 64}):
            with self.subTest(node=mismatch), self.assertRaisesRegex(ValueError, 'Node'):
                local.require_runtime(full, {'node': mismatch})
        local.require_runtime(full, {'node': NODE_PIN})
        selected = local.plan(self.workflow, self.scope, ['structure_and_reports'],
                              'Lint the VBA port rules and test the engine packaging, skeleton and parity harness')
        local.require_runtime(selected, {'node': None})

    def test_early_node_target_keeps_the_required_upstream_job_only(self) -> None:
        """The selected command precedes the structure download and environment setup."""
        job, target = 'structure_and_reports', 'Test Gemini review outcomes'
        for route in ('full', 'integration'):
            scope = local.Scope(self.scope.sha, self.scope.tree, route)
            with self.subTest(route=route):
                plan = local.plan(self.workflow, scope, [job], target)
                self.assertEqual([item.job for item in plan], [local.FRESH, job])
                self.assertEqual(plan[0], local.plan(self.workflow, scope, [local.FRESH])[0])
                self.assertEqual(list(map(local.title, plan[1].steps)), [local.CHECKOUT, local.PYTHON, target])
                self.assertEqual(plan[1].steps[-1]['run'], 'node --test tests/gemini_review.test.mjs')
                with self.assertRaisesRegex(ValueError, 'Node'):
                    local.require_runtime(plan, {'node': None})
                local.require_runtime(plan, {'node': NODE_PIN})

    def test_downstream_structure_target_still_requires_download_and_exports(self) -> None:
        """A broken prerequisite selection must fail independently of the pinned YAML."""
        job, target = 'structure_and_reports', 'Test workbook content privacy'
        steps = self.workflow['jobs'][job]['steps']
        index = list(map(local.title, steps)).index(target)
        required = local.prerequisites(job, steps, index)
        download, = [i for i in required if steps[i].get('uses') == local.DOWNLOAD]
        provider, = [i for i in required if 'GITHUB_ENV' in steps[i].get('run', '')]
        for missing in (download, provider):
            with self.subTest(missing=missing), patch.object(local, 'prerequisites', return_value=required - {missing}):
                with self.assertRaisesRegex(ValueError, 'artifacts|environment provider'):
                    local.plan(self.workflow, self.scope, [job], target)

    def test_workflow_defaults_cannot_change_shell_or_directory(self) -> None:
        """A job digest would miss inherited shell or working directory changes."""
        target = 'Check the tracked workbook and its release receipt'
        self.assertEqual(len(local.plan(self.workflow, self.scope, ['release_workbook'], target)), 1)
        for run in ({'shell': 'sh'}, {'working-directory': 'tests'}):
            changed = dict(self.workflow, defaults={'run': run})
            with self.subTest(run=run), self.assertRaisesRegex(ValueError, 'workflow defaults'):
                local.plan(changed, self.scope, ['release_workbook'], target)

    def test_job_must_resolve_the_measured_node_before_execution(self) -> None:
        """Never substitute a different Node executable in the actual job PATH."""
        selected = local.plan(self.workflow, self.scope, ['structure_and_reports'], 'Test Gemini review outcomes')[-1]
        with (TemporaryDirectory() as tmp, patch.object(local, 'checkout'), patch.object(local, 'shell') as shell,
              patch.object(local, 'without_calc', return_value='/other'),
              patch('shutil.which', return_value='/other/node')):
            with self.assertRaisesRegex(local.ChildError, 'Node'):
                local.run_job(selected, self.scope, Path(tmp), {})
            shell.assert_not_called()

    def test_empty_node_transcript_fails_a_successful_child(self) -> None:
        """No tests is not a successful Node check regardless of the child exit code."""
        selected = local.plan(self.workflow, self.scope, ['structure_and_reports'], 'Test Gemini review outcomes')[-1]
        with (TemporaryDirectory() as tmp, patch.object(local, 'checkout'),
              patch.object(local, 'without_calc', return_value='/usr/local/bin'),
              patch('shutil.which', return_value=NODE_PIN['path']),
              patch.object(local, 'shell', side_effect=lambda step, cwd, env, log, timeout: log.touch())):
            with self.assertRaisesRegex(ValueError, 'Node'):
                local.run_job(selected, self.scope, Path(tmp), {})
            rows = json.loads((Path(tmp) / 'structure_and_reports/steps.json').read_text())
            self.assertEqual(rows[-1]['status'], 'failed')

    def test_structure_command_path_without_calc(self) -> None:
        """Keep shell tools available in jobs that have no LibreOffice setup step."""
        with TemporaryDirectory() as tmp:
            base = Path(tmp)
            tools = base / 'tools'
            tools.mkdir()
            for program in ('bash', 'git', 'soffice', 'libreoffice', 'python'):
                file = tools / program
                file.touch()
                file.chmod(0o700)
            path = local.without_calc(base / 'filtered', str(tools))
            for name in ('bash', 'git', 'python'):
                self.assertEqual(Path(shutil.which(name, path=path)).resolve(), (tools / name).resolve())
            self.assertIsNone(shutil.which('soffice', path=path))
            self.assertIsNone(shutil.which('libreoffice', path=path))

    def test_env_setup_steps_and_route_guards(self) -> None:
        jobs = local.plan(self.workflow, self.scope, ['structure_and_reports'],
                          'Lint the VBA port rules and test the engine packaging, skeleton and parity harness')
        names = [s.get('name') for s in jobs[-1].steps]
        self.assertIn('Use the current workbook builds in the standalone risk tests', names)
        self.assertNotIn('Test Gemini review outcomes', names)
        self.assertNotIn('Run financial, report and runner tests', names)
        self.assertIn('Prepare the published test record', names)
        self.assertEqual(len(jobs[-1].steps), 7)
        scope = local.Scope(self.scope.sha, self.scope.tree, 'integration')
        jobs = local.plan(self.workflow, scope, ['fresh_workbooks'])
        self.assertEqual(len(jobs[0].excluded), 2)
        with self.assertRaises(ValueError):
            local.plan(self.workflow, scope, ['engine_base_calc'])
        with self.assertRaises(ValueError):
            local.plan(self.workflow, scope, ['fresh_workbooks'], 'Build the engine candidate')

    def test_prerequisites_follow_the_requested_output(self) -> None:
        """Use only prior setup and exact data producers, never a later unrelated step."""
        for job, index, wanted in (
                (local.FRESH, 5, [0, 1, 2, 3, 4, 5]),
                (local.FRESH, 7, [0, 1, 2, 3, 7]),
                ('release_workbook', 2, [0, 1, 2]),
                ('release_workbook', 5, [0, 1, 3, 4, 5]),
                ('release_workbook', 9, [0, 1, 3, 4, 6, 7, 9]),
                ('release_workbook', 12, [0, 1, 3, 4, 6, 7, 10, 12]),
                ('release_workbook', 16, [0, 1, 3, 4, 6, 7, 10, 16]),
                ('release_workbook', 17, [0, 1, 3, 4, 6, 7, 10, 11, 17])):
            labels = list(map(local.title, self.workflow['jobs'][job]['steps']))
            with self.subTest(job=job, index=index):
                plan = local.plan(self.workflow, self.scope, [job], labels[index])
                self.assertEqual([labels.index(local.title(s)) for s in plan[-1].steps], wanted)
        for job, index in ((local.FRESH, 2), ('published_workbook_calc', 4), ('release_workbook', 10)):
            target = local.title(self.workflow['jobs'][job]['steps'][index])
            with self.subTest(target=target), self.assertRaises(ValueError):
                local.plan(self.workflow, self.scope, [job], target)

    def test_job_substitutions_and_lost_setup_cannot_earn_a_pass(self) -> None:
        """Reject command loss, switched dependency locks, missing exports and environment injection."""
        for job, index, command in (
                ('release_workbook', 3, 'true'), (local.FRESH, 5, 'echo no-op'),
                ('release_workbook', 4, 'python -m pip install --require-hashes -r tools/requirements.txt'),
                ('structure_and_reports', 9, "python -m unittest discover -s tests -p 'test_missing.py'"),
                ('published_workbook_calc', 5, None)):
            data = deepcopy(self.workflow)
            steps = data['jobs'][job]['steps']
            if command is None:
                steps.pop(index)
            else:
                steps[index]['run'] = command
            with self.subTest(job=job, index=index), self.assertRaises(ValueError):
                local.plan(data, self.scope, [job])
        data = deepcopy(self.workflow)
        data['env']['PATH'] = 'different'
        with self.assertRaises(ValueError):
            local.plan(data, self.scope, ['release_workbook'])

    def test_changed_workflow_refuses(self) -> None:
        for defect in ('guard', 'action', 'unknown', 'omission', 'transfer', 'duplicate', 'wrong-pin'):
            data = deepcopy(self.workflow)
            job = data['jobs']['engine_base_calc']
            steps = job['steps']
            if defect == 'guard':
                job['if'] = '${{ always() }}'
            if defect == 'action':
                steps[0]['uses'] = 'other/checkout@v1'
            if defect == 'unknown':
                steps[-1]['run'] += '\necho ${{ env.UNKNOWN }}'
            if defect == 'omission':
                job['strategy']['matrix']['part'].pop()
            if defect == 'transfer':
                data['jobs']['fresh_workbooks']['steps'].pop()
            if defect == 'duplicate':
                steps.append(steps[-1])
            if defect == 'wrong-pin':
                steps[0]['with']['ref'] = 'main'
            with self.subTest(defect=defect), self.assertRaises(ValueError):
                local.plan(data, self.scope, ['engine_base_calc'])

    def test_child_env_status_and_bash_pipefail(self) -> None:
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            updates = root / 'updates'
            env = {'GITHUB_ENV': str(updates), 'JOB': 'ready', 'STEP': 'yes'}
            local.shell({'run': 'echo "RELEASE_RUN=$JOB-$STEP" >> "$GITHUB_ENV"'}, root, env, root / 'one', 10)
            self.assertEqual(local.additions(updates), {'RELEASE_RUN': 'ready-yes'})
            for step in ({'run': 'exit 23'}, {'run': 'false | true', 'shell': 'bash'}):
                with self.assertRaises(local.ChildError):
                    local.shell(step, root, env, root / 'two', 10)
            updates.write_text('PATH=/tmp\n')
            with self.assertRaises(ValueError):
                local.additions(updates)

    def test_artifact_transfer_and_tampering(self) -> None:
        with TemporaryDirectory() as tmp:
            root = Path(tmp)
            original, sent = root / 'source', root / 'sent'
            original.mkdir()
            with self.assertRaises(ValueError):
                local.transfer(original, sent)
            (original / 'part').write_bytes(b'payload')
            hashes = local.transfer(original, sent)
            self.assertEqual(local.transfer(sent, root / 'received', hashes), hashes)
            (sent / 'part').write_bytes(b'changed')
            with self.assertRaises(ValueError):
                local.transfer(sent, root / 'wrong', hashes)
            (sent / 'link').symlink_to(original)
            with self.assertRaises(ValueError):
                local.transfer(sent, root / 'links')

    def test_an_incomplete_original_cannot_seed_a_matching_manifest(self) -> None:
        """An upload must fail before a partial artifact can become the reference."""
        with TemporaryDirectory() as tmp, patch.object(local, 'checkout', side_effect=lambda dest, scope: dest.mkdir()):
            root = Path(tmp)
            for key in ('engine-candidate', 'fresh-workbooks'):
                step = next(a for a in self.workflow['jobs'][local.FRESH]['steps']
                            if a.get('with', {}).get('name') == key)
                dest = 'scratch/engine-candidate' if key == 'engine-candidate' else '$RUNNER_TEMP/fresh-workbooks'
                job = local.Instance(key, '', 15, {}, [
                    {'name': 'incomplete', 'env': {}, 'run': f'mkdir -p "{dest}" && echo partial > "{dest}/part"'},
                    dict(step, env={})], [])
                with self.subTest(key=key), self.assertRaises(ValueError):
                    local.run_job(job, self.scope, root, {})
                self.assertFalse((root / 'artifacts' / key).exists())

    def test_local_steps_share_only_exports_and_approved_artifacts(self) -> None:
        with TemporaryDirectory() as tmp, patch.object(local, 'checkout', side_effect=lambda dest, scope: dest.mkdir()):
            root = Path(tmp)
            actions = self.workflow['jobs']['fresh_workbooks']['steps']
            upload = next(a for a in actions if a.get('with', {}).get('name') == 'fresh-workbooks')
            download = next(a for a in self.workflow['jobs']['published_workbook_calc']['steps']
                            if a.get('uses') == local.DOWNLOAD)
            fresh, _ = examples(root / 'mock', local.ROOT)
            publisher = local.Instance('fresh', '', 10, {'JOB': 'one', 'BOOKS': str(fresh)}, [
                {'name': 'publish', 'env': {'STEP': 'two'}, 'run':
                 'cp -R "$BOOKS" "$RUNNER_TEMP/fresh-workbooks"\ntouch sentinel\n'
                 'echo "RELEASE_RUN=$JOB-$STEP" >> "$GITHUB_ENV"'},
                {'name': 'carry', 'env': {}, 'run':
                 'test -z "$STEP" && test "$RELEASE_RUN" = one-two\n'
                 'test "$RELEASE_RUN" = one-two'},
                dict(upload, env={})], [])
            receiver = local.Instance('second', '', 10, {}, [
                dict(download, env={}),
                {'name': 'check', 'env': {}, 'run':
                 'test ! -e sentinel\ntest -z "$RELEASE_RUN"\n'
                 'test -s "$RUNNER_TEMP/fresh-workbooks/plain/portfolioworkbench-model.xlsm"'},
                {'name': 'fail', 'env': {}, 'run': 'exit 37'},
                {'name': 'never', 'env': {}, 'run': 'exit 0'}], [])
            artifacts = {}
            local.run_job(publisher, self.scope, root, artifacts)
            with self.assertRaisesRegex(local.ChildError, '37'):
                local.run_job(receiver, self.scope, root, artifacts)
            data = json.loads((root / 'second/steps.json').read_text())
            self.assertEqual([r['status'] for r in data], ['transferred', 'passed', 'failed'])
            self.assertEqual(data[1]['results']['kind'], 'shell')
            self.assertEqual(data[1]['results']['ran'], 0)
            self.assertEqual(data[1]['results']['log_sha256'], data[1]['log_sha256'])

    def test_successful_shell_requires_a_real_test_result(self) -> None:
        """A return code of zero cannot stand in for the registered matrix tests."""
        selected = local.plan(self.workflow, self.scope, [local.ENGINE], 'market-kernel')[-1]
        selected.steps = [selected.steps[-1]]
        with TemporaryDirectory() as tmp, patch.object(local, 'checkout', side_effect=lambda dest, scope: dest.mkdir()):
            root = Path(tmp)
            def noop(step: dict, cwd: Path, env: dict, log: Path, timeout: float) -> None:
                """Simulate a skipped suite with a successful shell exit."""
                log.write_text('s\nRan 1 test in 0.100s\n\nOK (skipped=1)\n')
            with patch.object(local, 'shell', side_effect=noop), self.assertRaises(ValueError):
                local.run_job(selected, self.scope, root, {})
            data = json.loads((root / 'engine_base_calc-market-kernel/steps.json').read_text())
            self.assertEqual(data[0]['status'], 'failed')

    def test_missing_required_branch_and_env_setup_rejected(self) -> None:
        for name, fragment in (('engine_base_calc', '              grid-*)'),
                               ('structure_and_reports', 'Use the current workbook builds')):
            doc = deepcopy(self.workflow)
            obj = doc['jobs'][name]
            for step in obj['steps']:
                if name == 'engine_base_calc' and fragment.strip() in step.get('run', ''):
                    step['run'] = step['run'].replace(fragment.strip(), 'missing-*)')
                elif step.get('name', '').startswith(fragment):
                    obj['steps'].remove(step)
            with self.subTest(job=name), self.assertRaises(ValueError):
                local.plan(doc, self.scope, [name])
