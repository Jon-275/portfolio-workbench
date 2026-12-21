"""Offline tests for the B4 wrapper. No Docker daemon, Calc or external repository required."""
from __future__ import annotations

from argparse import Namespace
from dataclasses import asdict
import json
import os
from pathlib import Path
import subprocess
from types import SimpleNamespace
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import ci_container_local as local
import ci_results_local as results


NODE = {
    'version': 'v24.23.0', 'platform': 'linux', 'arch': 'x64', 'path': '/usr/local/bin/node',
    'sha256': '20cde0b1c49e2e26eb1807a4db216f18b015dd4c94e7a04fcab6b1bbaed35ec7',
}


class LocalContainer(unittest.TestCase):
    """Verify independent identity checks and the exact offline entry command."""

    def setUp(self) -> None:
        scratch = TemporaryDirectory()
        self.addCleanup(scratch.cleanup)
        self.root = Path(scratch.name).resolve()
        self.source = self.root / 'source main'
        self.out = self.root / 'out'
        self.work = self.root / 'work'

    def prepare(self) -> None:
        """Construct a local topic ahead of main plus an unrelated working-tree edit."""
        subprocess.run(['git', 'init', '-q', '-b', 'main', str(self.source)], check=True)
        git = lambda *args: local.git(self.source, *args)
        git('config', 'user.email', 'test@example.org')
        git('config', 'user.name', 'B4 test')
        (self.source / 'tracked').write_text('baseline')
        git('add', 'tracked')
        git('commit', '-qm', 'baseline')
        git('tag', 'anchor')
        git('switch', '-qc', 'topic/merge')
        (self.source / 'tracked').write_text('topic')
        git('commit', '-qam', 'merge witness')
        self.sha, self.tree = git('rev-parse', 'HEAD'), git('rev-parse', 'HEAD^{tree}')
        git('switch', '-q', 'main')
        (self.source / 'tracked').write_text('dirty')
        (self.source / 'private').write_text('not tracked')

    def test_exact_disconnected_clone_and_nested_clone(self) -> None:
        self.prepare()
        local.clone(self.source, self.work, self.sha, self.tree)
        for checkout in (self.work, self.root / 'child'):
            if checkout != self.work:
                local.clone(self.work, checkout, self.sha, self.tree)
            self.assertEqual((checkout / 'tracked').read_text(), 'topic')
            self.assertFalse((checkout / 'private').exists())
            self.assertEqual(local.git(checkout, 'rev-parse', 'anchor'), local.git(self.source, 'rev-parse', 'main'))
            self.assertEqual(local.git(checkout, 'rev-parse', 'topic/merge'), self.sha)
            self.assertFalse((checkout / '.git/objects/info/alternates').exists())
            self.assertTrue(all(p.stat().st_nlink == 1 for p in (checkout / '.git/objects').rglob('*') if p.is_file()))
            local.clean(checkout, self.sha, self.tree)
        self.assertEqual((self.source / 'tracked').read_text(), 'dirty')
        (self.work / 'untracked').touch()
        with self.assertRaisesRegex(ValueError, 'clean'):
            local.clean(self.work, self.sha, self.tree)

    def test_missing_ref_wrong_sha_wrong_tree_attached_and_shallow(self) -> None:
        self.prepare()
        with self.assertRaisesRegex(ValueError, 'tree'):
            local.clone(self.source, self.work, self.sha, '0' * 40)
        with self.assertRaisesRegex(ValueError, 'HEAD'):
            local.clean(self.source, '0' * 40, self.tree)
        with self.assertRaisesRegex(ValueError, 'detached'):
            local.clean(self.source, local.git(self.source, 'rev-parse', 'HEAD'),
                        local.git(self.source, 'rev-parse', 'HEAD^{tree}'))
        local.git(self.source, 'branch', '-D', 'topic/merge')
        with self.assertRaisesRegex(ValueError, 'reachable'):
            local.clone(self.source, self.root / 'dangling', self.sha, self.tree)
        local.git(self.source, 'branch', 'retained', self.sha)
        (self.source / '.git/shallow').write_text(self.sha + '\n')
        with self.assertRaisesRegex(ValueError, 'shallow'):
            local.clone(self.source, self.root / 'partial', self.sha, self.tree)

    def test_target_names_and_fresh_output(self) -> None:
        self.prepare()
        for bad in ('', 'HEAD', self.sha[:8], self.sha + '0', 'G' * 40, self.sha + '\n'):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                local.validate(bad, self.tree, 'full')
            with self.assertRaises(ValueError):
                local.validate(self.sha, bad, 'full')
        with self.assertRaises(ValueError):
            local.validate(self.sha, self.tree, 'release')
        for out in (self.source / 'child', self.root, self.source.parent / 'other,bad'):
            with self.assertRaises(ValueError):
                local.paths(self.source, out)
        symlink = self.root / 'already'
        symlink.symlink_to(self.source)
        with self.assertRaises(ValueError):
            local.paths(self.source, symlink)
        (self.source / '.git').rename(self.source / 'actual')
        (self.source / '.git').write_text('gitdir: actual\n')
        with self.assertRaises(ValueError):
            local.paths(self.source, self.out)

    def test_image_network_mounts_and_step_selector(self) -> None:
        target = ['--sha', 'a' * 40, '--tree', 'b' * 40, '--route', 'full', '--step', 'Check a step', 'job']
        command = local.command(self.source, self.out, self.work, target)
        for flag in ('--platform=linux/amd64', '--pull=never', '--network=none', '--rm'):
            self.assertIn(flag, command)
        self.assertIn(f'type=bind,src={self.source},dst=/src,readonly', command)
        self.assertIn(f'type=bind,src={self.work},dst=/yaml,readonly', command)
        self.assertIn(f'type=bind,src={self.out},dst=/out', command)
        self.assertRegex(local.IMAGE, '^sha256:[0-9a-f]{64}$')
        self.assertIn(local.IMAGE, command)
        self.assertEqual(command[-len(target):], target)

    def test_external_node_is_an_independent_read_only_copy(self) -> None:
        """Reject repository files, aliases, changed bytes and unreviewed packages before use."""
        self.assertEqual(local.NODE_PIN, NODE)
        self.source.mkdir()
        self.work.mkdir()
        binary = self.root / 'test fixture'
        binary.write_bytes(b'not a runtime')
        linked = self.root / 'linked'
        linked.symlink_to(binary)
        tracked = self.source / 'node'
        tracked.write_bytes(binary.read_bytes())
        with self.assertRaisesRegex(ValueError, 'digest'):
            local.stage_node(self.source, self.work, binary)
        with patch.dict(local.NODE_PIN, sha256=local.digest(binary)):
            for bad in (linked, tracked, self.root, self.root / 'absent'):
                with self.subTest(bad=bad), self.assertRaises(ValueError):
                    local.stage_node(self.source, self.work, bad)
            with patch('shutil.copyfile', side_effect=lambda src, dst: dst.write_bytes(b'different')):
                with self.assertRaisesRegex(ValueError, 'digest'):
                    local.stage_node(self.source, self.work, binary)
            local.stage_node(self.source, self.work, binary)
        staged = self.work / 'node'
        self.assertEqual(staged.read_bytes(), binary.read_bytes())
        self.assertFalse(staged.samefile(binary))
        self.assertEqual(staged.stat().st_mode & 0o777, 0o555)
        binary.write_bytes(b'later change')
        self.assertEqual(staged.read_bytes(), b'not a runtime')

    def test_optional_external_node_is_bound_without_forwarding_the_local_path(self) -> None:
        """Only the launcher accepts the external filename. Never forward it to the job."""
        binary = self.root / 'host node'
        target = ['--sha', 'a' * 40, '--tree', 'b' * 40, '--route', 'full', '--probe']
        with patch.object(local, 'launch', return_value=0) as launch:
            local.main(['--repo', str(self.source), '--out', str(self.out), '--node-binary', str(binary), *target])
            launch.assert_called_once_with(self.source, self.out, target, binary)
        with self.assertRaises(SystemExit), patch('sys.stderr'):
            local.main(['--inside', '--node-binary', str(binary), *target])
        for node in (False, True):
            cmd = local.command(self.source, self.out, self.work, target, node=node)
            mount = f'type=bind,src={self.work}/node,dst=/usr/local/bin/node,readonly'
            self.assertEqual(mount in cmd, node)
            self.assertEqual(('B4_NODE_SHA256=' + NODE['sha256']) in cmd, node)
            self.assertNotIn(str(binary), cmd)
            self.assertEqual(cmd[-len(target):], target)

    def test_guest_rechecks_node_before_use(self) -> None:
        """A missing, shadowed or changed runtime is rejected before any command is run."""
        with (patch.dict(os.environ, {}, clear=True), patch('shutil.which') as which,
              patch.object(local, 'digest') as digest, patch('subprocess.check_output') as probe):
            which.return_value = None
            self.assertIsNone(local.node_runtime())
            which.return_value = NODE['path']
            with self.assertRaises(ValueError):
                local.node_runtime()
            os.environ['B4_NODE_SHA256'] = NODE['sha256']
            for path, actual in ((None, NODE['sha256']), ('/bin/node', NODE['sha256']), (NODE['path'], 'f' * 64)):
                which.return_value, digest.return_value = path, actual
                with self.subTest(path=path), self.assertRaises(ValueError):
                    local.node_runtime()
            probe.assert_not_called()
            digest.return_value = NODE['sha256']
            for text in ('v24.22.0 linux x64', 'v24.23.0 darwin x64', 'v24.23.0 linux arm64'):
                probe.return_value = text
                with self.subTest(reported=text), self.assertRaises(ValueError):
                    local.node_runtime()
            probe.return_value = 'v24.23.0 linux x64\n'
            self.assertEqual(local.node_runtime(), NODE)
            self.assertEqual(probe.call_args.args[0][0], NODE['path'])
            self.assertEqual(digest.call_args.args[0], Path(NODE['path']))

    def test_guest_requires_exact_read_only_node_mount(self) -> None:
        """Reject an absent or writable runtime mount even if the image has a matching path."""
        base = '1 2 3 / /src ro\n1 2 3 / /out rw\n1 2 3 / /yaml ro\n'
        with (patch.dict(os.environ, B4_NODE_SHA256=NODE['sha256']), patch('sys.platform', 'linux'),
              patch('sys.executable', local.PYTHON), patch.object(Path, 'is_file', return_value=True),
              patch.object(Path, 'iterdir', return_value=[Path('lo')]), patch.object(Path, 'read_text') as mount):
            for extra in ('', '1 2 3 / /usr/local/bin/node rw\n'):
                mount.return_value = base + extra
                with self.assertRaises(ValueError):
                    local.isolation()
            mount.return_value = base + '1 2 3 / /usr/local/bin/node ro\n'
            local.isolation()

    def test_bad_isa_or_python_patch_refused(self) -> None:
        # x86 CPUID leaf 1 ECX bit 12, extended features leaf 7 EBX bit 5.
        diagnostics = ('x86.cpu_features.features[0x0].active[0x2]=0x1000\n'
                       'x86.cpu_features.features[0x1].active[0x1]=0x20\n')
        self.assertEqual(local.isa(diagnostics), (True, True))
        for bad in ('', diagnostics.replace('active', 'cpuid'), diagnostics.replace('0x1000', '0x0'),
                    diagnostics.replace('0x20', '0x0')):
            with self.assertRaises(ValueError):
                local.isa(bad)
        for field in local.KEY:
            with self.subTest(field=field), self.assertRaises(ValueError):
                local.check_key(local.KEY | {field: 'different'})
        with self.assertRaises(ValueError):
            local.check_key(local.KEY | {'fma': 1})

    def test_no_wrong_digest_or_changed_locks(self) -> None:
        pins = local.dependencies(Path(__file__).resolve().parents[1], local.PACKAGES)
        self.assertEqual(len(pins), 2)
        for bad in (local.PACKAGES | {'lxml': '0'}, local.PACKAGES | {'extra': '1'}, {}):
            with self.assertRaises(ValueError):
                local.dependencies(Path(__file__).resolve().parents[1], bad)
        with self.assertRaises(ValueError):
            local.check_yaml({'__init__.py': b'__version__="6.0.4"'})

    def test_direct_host_call_cannot_substitute_for_the_wrapper(self) -> None:
        with self.assertRaisesRegex(ValueError, 'container'):
            local.require_preflight(self.out, '0' * 40, '1' * 40, 'full')

    def test_standalone_probe_does_not_load_the_workflow_or_claim_results(self) -> None:
        self.out.mkdir()
        args = Namespace(sha='a' * 40, tree='b' * 40, route='full', probe=True)
        with (patch.object(local, 'isolation'), patch.object(local, 'clone'), patch.object(local, 'WORK', self.work),
              patch.object(local, 'OUT', self.out), patch.object(local, 'preflight', return_value={'probe': True}),
              patch('os.chdir'), patch('sys.path', []), patch('builtins.print'), patch('subprocess.run') as child,
              patch.dict('sys.modules', ci_job_local=None, ci_results_local=None, ci_artifacts_local=None)):
            self.assertEqual(local.inside(args, []), 0)
        child.assert_not_called()
        self.assertEqual(list(self.out.iterdir()), [self.out / local.HOST])

    def test_bootstrap_rejects_lock_change_and_probe_as_job(self) -> None:
        with patch.object(local, 'digest', return_value='changed'):
            with self.assertRaisesRegex(ValueError, 'requirements?'):
                local.dependencies(self.root, local.PACKAGES)
        with patch.object(local, 'launch') as launch, patch('sys.stderr'):
            for invalid in (['--', '--probe'], ['--probe', 'job'], ['--step', 'step', 'j1', 'j2'], ['job', 'job']):
                with self.assertRaises(SystemExit):
                    local.main(['--sha', 'a' * 40, '--tree', 'b' * 40, '--route', 'full', '--repo', '/a',
                                '--out', '/b', *invalid])
            launch.assert_not_called()


class ReceiptCompletion(unittest.TestCase):
    """Recompute the real workflow against disposable step and package evidence."""

    def setUp(self) -> None:
        import ci_job_local as jobs
        self.jobs = jobs
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.out = Path(temp.name)
        self.base = self.out / 'local-jobs'
        self.base.mkdir()
        self.scope = jobs.Scope('a' * 40, 'b' * 40, 'full')
        self.enterContext(patch.object(local, 'WORK', jobs.ROOT))
        self.clean = self.enterContext(patch.object(local, 'clean'))
        self.enterContext(patch.dict('sys.modules', ci_results_local=SimpleNamespace(check_results=self.results)))

    @staticmethod
    def results(job: str, part: str, step: dict, log: Path) -> dict:
        """Stand in for the separate results checker, keyed to every argument."""
        return {'job': job, 'part': part, 'command': step['run'], 'log_sha256': local.digest(log)}

    def write(self, requested: list[str], target: str | None = None) -> None:
        """Synthesize records without running any workflow command or workbook program."""
        from test_ci_artifacts_local import examples
        jobs = self.jobs
        self.requested, self.target = requested, target
        items = jobs.plan(jobs.read(), self.scope, requested, target)
        jobs.evidence(self.base / 'plan.json', dict(scope=asdict(self.scope), requested=requested, target=target,
                      workflow=local.digest(jobs.WORKFLOW), jobs=[asdict(item) for item in items]))
        artifacts = {}
        jobs.evidence(self.out / local.HOST, dict(asdict(self.scope), probe=False, node=None))
        if any(item.job == jobs.FRESH for item in items):
            for folder in examples(self.base / 'artifacts', jobs.ROOT):
                artifacts[folder.name] = jobs.manifest(folder)
        for item in items:
            path = self.base / (item.job + ('-' + item.part if item.part else ''))
            path.mkdir()
            rows = []
            for index, step in enumerate(item.steps):
                row = dict(step=jobs.title(step), index=index, seconds=0.5)
                action = step.get('uses')
                if action in (jobs.UPLOAD, jobs.DOWNLOAD):
                    row.update(status='transferred', manifest=artifacts[step['with']['name']])
                elif action or step['run'] in jobs.SETUP:
                    row.update(status='supplied by container', substitute=action or step['run'])
                else:
                    log = path / f'{index:02}.log'
                    log.write_text('synthetic observed output')
                    exports = []
                    if 'GITHUB_ENV' in step['run']:
                        exports = ['RISK_FRESH_ORDERED_WORKBOOK', 'RISK_FRESH_RUN', 'RISK_FRESH_WORKBOOK']
                    row.update(status='passed', exports=exports, log_sha256=local.digest(log),
                               results=self.results(item.job, item.part, step, log))
                rows.append(row)
            jobs.evidence(path / 'steps.json', rows)
        jobs.evidence(self.base / 'finished.json', dict(scope=asdict(self.scope), jobs=len(items),
                                                       artifacts=artifacts, cutover_accepted=False))

    def verify(self) -> None:
        """Require the outer arguments independently of what the child recorded."""
        local.completed(self.out, asdict(self.scope), self.requested, self.target)

    def test_node_completion_requires_the_same_host_pin_and_scope(self) -> None:
        """Replaying an early target must verify the measured Node runtime."""
        self.write(['structure_and_reports'], 'Test Gemini review outcomes')
        path = self.out / local.HOST
        host = dict(asdict(self.scope), probe=False, node=NODE)
        self.jobs.evidence(path, host)
        self.verify()
        for fault in ({'probe': True}, {'tree': 'f' * 40}, {'node': None}, {'node': NODE['version']},
                      *({'node': NODE | {field: 'mismatch'}} for field in NODE)):
            self.jobs.evidence(path, host | fault)
            with self.subTest(fault=fault), self.assertRaises(ValueError):
                self.verify()
        path.unlink()
        with self.assertRaises((OSError, ValueError)):
            self.verify()

    def test_replay_rejects_zero_node_tests_even_with_a_matching_log_hash(self) -> None:
        """Use the real results checker on both the planned dependency and selected step."""
        with patch.dict('sys.modules', ci_results_local=results):
            from test_ci_results_local import node_output
            self.write(['structure_and_reports'], 'Test Gemini review outcomes')
            self.jobs.evidence(self.out / local.HOST, dict(asdict(self.scope), probe=False, node=NODE))
            for item in self.jobs.plan(self.jobs.read(), self.scope, self.requested, self.target):
                path = self.base / item.job / 'steps.json'
                rows = json.loads(path.read_text())
                for row, step in zip(rows, item.steps, strict=True):
                    if row['status'] == 'passed':
                        log = path.parent / f"{row['index']:02}.log"
                        if step['run'].startswith('node '):
                            log.write_text(node_output(), encoding='utf-8')
                        row.update(log_sha256=local.digest(log), results=results.check_results(item.job, '', step, log))
                self.jobs.evidence(path, rows)
            self.verify()
            log.write_text('ℹ tests 0\nℹ suites 0\nℹ pass 0\n', encoding='utf-8')
            rows[-1]['log_sha256'] = rows[-1]['results']['log_sha256'] = local.digest(log)
            self.jobs.evidence(path, rows)
            with self.assertRaisesRegex(ValueError, 'Node'):
                self.verify()

    def test_one_requested_command_and_forged_summary(self) -> None:
        self.write(['release_workbook'], 'Check the tracked workbook and its release receipt')
        self.verify()
        self.clean.assert_called_with(self.jobs.ROOT, self.scope.sha, self.scope.tree)
        with self.assertRaises(ValueError):
            local.completed(self.out, asdict(self.scope), self.requested, None)
        for filename, field, bad in [
            ('plan', 'workflow', 'f'*64), ('plan', 'target', None), ('plan', 'requested', []),
            ('plan', 'jobs', [{}]), ('finished', 'jobs', True), ('finished', 'cutover_accepted', True),
            ('finished', 'scope', {}), ('finished', 'artifacts', {'bogus': {}}),
        ]:
            with self.subTest(filename=filename, field=field):
                path = self.base / (filename + '.json')
                original = path.read_text()
                self.jobs.evidence(path, json.loads(original) | {field: bad})
                with self.assertRaises(ValueError):
                    self.verify()
                path.write_text(original)
        (self.base / 'finished.json').unlink()
        with self.assertRaises((OSError, ValueError)):
            self.verify()

    def test_missing_tampered_or_incomplete_records(self) -> None:
        self.write(['release_workbook'], 'Check the tracked workbook and its release receipt')
        folder = self.base / 'release_workbook'
        path = folder / 'steps.json'
        original = path.read_text()
        rows = json.loads(original)
        index = next(row['index'] for row in rows if row['status'] == 'passed')
        for key, bad in [('status', 'failed'), ('step', 'a different command'), ('index', 0), ('seconds', -1),
                         ('seconds', True), ('seconds', float('nan')), ('log_sha256', 'b'*64),
                         ('results', {}), ('exports', ['RELEASE_RUN'])]:
            with self.subTest(key=key, bad=bad):
                records = json.loads(original)
                records[index][key] = bad
                self.jobs.evidence(path, records)
                with self.assertRaises(ValueError):
                    self.verify()
        self.jobs.evidence(path, rows[:-1])
        with self.assertRaises(ValueError):
            self.verify()
        path.write_text(original)
        log = folder / f'{index:02}.log'
        log.write_text('after')
        with self.assertRaises(ValueError):
            self.verify()
        saved = log.rename(self.out / 'elsewhere')
        log.symlink_to(saved)
        with self.assertRaises(ValueError):
            self.verify()
        log.unlink()
        with self.assertRaises((ValueError, OSError)):
            self.verify()

    def test_every_matrix_part_both_transfers_and_final_payload(self) -> None:
        self.write(['published_workbook_calc', 'engine_base_calc'])
        self.verify()
        for job in ('fresh_workbooks', 'published_workbook_calc', 'engine_base_calc-market-paths'):
            with self.subTest(job=job):
                path = self.base / job / 'steps.json'
                original = path.read_text()
                rows = json.loads(original)
                next(row for row in rows if row['status'] == 'transferred')['manifest'] = {}
                self.jobs.evidence(path, rows)
                with self.assertRaises(ValueError):
                    self.verify()
                path.write_text(original)
        name = self.base / 'engine_base_calc-market-kernel'
        name.rename(self.out / 'omitted')
        with self.assertRaises((ValueError, OSError)):
            self.verify()
        (self.out / 'omitted').rename(name)
        for member in ('fresh-workbooks/ordered/retirement-model.xlsm', 'engine-candidate/*/release-example.xlsx'):
            path, = (self.base / 'artifacts').glob(member)
            saved = path.read_bytes()
            path.write_bytes(saved + b'changed')
            with self.assertRaises(ValueError):
                self.verify()
            path.write_bytes(saved)
