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


IMAGE = 'sha256:6d57151893d18468778b643ccb1f9d7ac0e08ab54f756e97e746779b3a26d078'
KEY = {'glibc': '2.39', 'machine': 'aarch64', 'python': '3.12.3', 'fp': True, 'asimd': True}
CPU = ['dl_hwcap=0xefb3ffff', 'dl_hwcap2=0x7e13fb26181', 'dl_platform="aarch64"', 'uname.machine="aarch64"']
ARM = dict(image=IMAGE, host_key=KEY, cpu=CPU, hwcaps=['fp', 'asimd'], os='Ubuntu 24.04.5 LTS',
           kernel='6.18.60-0-virt', python='3.12.3 (main, Dec 15 2026, 18:28:39) [GCC 13.3.0]',
           glibc_package='2.39-0ubuntu8.12', calc_package='4:24.2.7-0ubuntu0.24.04.7', uno_package='4:24.2.7-0ubuntu0.24.04.7',
           git='git version 2.43.0')
ELF = bytes.fromhex('7f454c460201010300000000000000000200b700')
NODE = {
    'version': 'v24.23.0', 'platform': 'linux', 'arch': 'arm64', 'path': '/usr/local/bin/node',
    'sha256': 'ebaf02f4cae1bc12b64920702fb2eb6691d96345438f4732505d6c0105c52580',
}


def host_record(scope: dict[str, str], node: dict[str, str] | None = None, *, probe: bool = False) -> dict:
    """Build the complete expected preflight without invoking a runtime."""
    return dict(scope, **ARM, probe=probe, node=node, locks=local.LOCKS, installed=local.PACKAGES,
                yaml_version='6.0.4', yaml_sha256=local.YAML_DIGEST, wrapper=local.digest(Path(local.__file__)))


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
        workflow = self.source / '.github/workflows/workbook-checks.yml'
        workflow.parent.mkdir(parents=True)
        workflow.write_bytes(b'fixture with trailing newlines\n\n')
        git('add', '.github')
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

    def test_two_routes_is_a_single_full_route_request(self) -> None:
        """Validate the same selector at both boundaries without invoking a guest."""
        prefix = ['--repo', str(self.source), '--out', str(self.out)]
        flags = ['--sha', 'a' * 40, '--tree', 'b' * 40, '--route', 'full']
        target = [*flags, '--two-routes']
        with patch.object(local, 'launch', return_value=0) as launch:
            self.assertEqual(local.main([*prefix, *target]), 0)
            launch.assert_called_once_with(self.source, self.out, target, None)
        with patch.object(local, 'inside', return_value=0) as inside:
            self.assertEqual(local.main(['--inside', *target]), 0)
            args, selected = inside.call_args.args
            self.assertEqual(selected, target)
            self.assertEqual(args.step, local.TWO_ROUTES)
            self.assertEqual(args.jobs, ['structure_and_reports', 'engine_base_calc'])
        for invalid in (['--probe'], ['--two-routes'], ['--step', 'package'], ['engine_base_calc'],
                        ['structure_and_reports', 'engine_base_calc'], ['--route', 'integration']):
            for entry in (prefix, ['--inside']):
                with (self.subTest(args=invalid, entry=entry), patch('sys.stderr'), patch.object(local, 'launch') as launch,
                      patch.object(local, 'inside') as inside, self.assertRaises(SystemExit)):
                    local.main([*entry, *target, *invalid])
                launch.assert_not_called()
                inside.assert_not_called()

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
        workflow = self.source / '.github/workflows/workbook-checks.yml'
        expected = local.digest(workflow)
        workflow.write_text('unrelated working copy')
        self.assertEqual(local.workflow_digest(self.source, self.sha, self.tree), expected)
        with self.assertRaises(ValueError):
            local.workflow_digest(self.source, self.sha, 'e' * 40)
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
        for flag in ('--platform=linux/arm64', '--pull=never', '--network=none', '--rm'):
            self.assertIn(flag, command)
        self.assertIn(f'type=bind,src={self.source},dst=/src,readonly', command)
        self.assertIn(f'type=bind,src={self.work},dst=/yaml,readonly', command)
        self.assertIn(f'type=bind,src={self.out},dst=/out', command)
        self.assertEqual(local.IMAGE, IMAGE)
        self.assertEqual([v for v in command if v.startswith('--platform=')], ['--platform=linux/arm64'])
        self.assertEqual(command.count(IMAGE), 1)
        self.assertRegex(local.IMAGE, '^sha256:[0-9a-f]{64}$')
        self.assertIn(local.IMAGE, command)
        self.assertEqual(command[-len(target):], target)

        old = 'sha256:9451bd33ebd16125c1ceee4250385ba1f5abb1546c48f581477aafa868568aa3'
        for daemon, image in [('x86_64', IMAGE + ' linux arm64'), ('aarch64', old + ' linux amd64'),
                              ('aarch64', old + ' linux arm64'), ('aarch64', IMAGE + ' linux amd64'),
                              ('aarch64', IMAGE + ' darwin arm64'), ('aarch64', IMAGE + ' linux arm64')]:
            with (self.subTest(daemon=daemon, image=image), patch.dict(os.environ, {}, clear=True),
                  patch.object(local, 'paths', return_value=(self.source, self.out)),
                  patch.object(local, 'stage'), patch('subprocess.run') as start,
                  patch('subprocess.check_output', side_effect=['unix:///test.sock', daemon, image]) as probe):
                if daemon == 'aarch64' and image == IMAGE + ' linux arm64':
                    start.return_value.returncode = 0
                    with self.assertRaises((ValueError, OSError)):
                        local.launch(self.source, self.out, target)
                    self.assertEqual(probe.call_args_list[1].args[0],
                                     ['docker', 'info', '--format', '{{.Architecture}}'])
                    self.assertEqual(probe.call_args.args[0][3], IMAGE)
                    start.assert_called_once()
                else:
                    with self.assertRaises(ValueError):
                        local.launch(self.source, self.out, target)
                    start.assert_not_called()
                    self.assertFalse(self.out.exists())

    def test_external_node_is_an_independent_read_only_copy(self) -> None:
        """Reject repository files, aliases, changed bytes and unreviewed packages before use."""
        self.assertEqual(local.NODE_PIN, NODE)
        self.source.mkdir()
        self.work.mkdir()
        binary = self.root / 'test fixture'
        binary.write_bytes(ELF + b'not a runtime')
        linked = self.root / 'linked'
        linked.symlink_to(binary)
        tracked = self.source / 'node'
        tracked.write_bytes(binary.read_bytes())
        with self.assertRaisesRegex(ValueError, 'digest'):
            local.stage_node(self.source, self.work, binary)
        for bad in (ELF[:18] + b'\x3e\x00', ELF[:4] + b'\x01' + ELF[5:], ELF[:5] + b'\x02' + ELF[6:], b''):
            binary.write_bytes(bad)
            with (self.subTest(header=bad), patch.dict(local.NODE_PIN, sha256=local.digest(binary)),
                  self.assertRaisesRegex(ValueError, 'ELF')):
                local.stage_node(self.source, self.work, binary)
        binary.write_bytes(ELF + b'not a runtime')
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
        self.assertEqual(staged.read_bytes(), ELF + b'not a runtime')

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

        # A real probe has a preflight and its own matching raw process status, never a job.
        with (patch.dict(os.environ, {}, clear=True), patch.object(local, 'paths', return_value=(self.source, self.out)),
              patch.object(local, 'stage'), patch.object(local, 'stage_node'), patch('subprocess.run') as child,
              patch('subprocess.check_output', side_effect=['unix:///test.sock', 'aarch64', IMAGE + ' linux arm64'])):
            def probe(argv: list[str]) -> SimpleNamespace:
                """Simulate a fresh guest that observed the exact selected runtime."""
                record = host_record(dict(sha='a' * 40, tree='b' * 40, route='full'), NODE, probe=True)
                (self.out / local.HOST).write_text(local.render(record))
                return SimpleNamespace(returncode=0)

            child.side_effect = probe
            self.assertEqual(local.launch(self.source, self.out, target, binary), 0)
            local.check_exit(self.out, target, repo=self.source, node=True)
            with self.assertRaises(ValueError):
                local.check_exit(self.out, target, repo=self.source, node=False)
            (self.out / 'local-jobs').mkdir()
            with self.assertRaises(ValueError):
                local.check_exit(self.out, target, repo=self.source, node=True)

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
            with patch.object(local, 'arm_elf', side_effect=ValueError('ELF')), self.assertRaises(ValueError):
                local.node_runtime()
            probe.assert_not_called()
            self.enterContext(patch.object(local, 'arm_elf'))
            for text in ('v24.22.0 linux arm64', 'v24.23.0 darwin arm64', 'v24.23.0 linux x64'):
                probe.return_value = text
                with self.subTest(reported=text), self.assertRaises(ValueError):
                    local.node_runtime()
            probe.return_value = 'v24.23.0 linux arm64\n'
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
        """Require the four measured glibc fields and a native, mutually consistent toolchain."""
        x86 = ('x86.cpu_features.features[0x0].active[0x2]=0x1000\n'
               'x86.cpu_features.features[0x1].active[0x1]=0x20\n')
        diagnostics = '\n'.join(CPU)
        self.assertEqual(local.KEY, KEY)
        self.assertEqual(local.isa(diagnostics), (True, True))
        for bad in ('', x86, diagnostics.replace('0xefb3ffff', '0xefb3fffe'),
                    diagnostics.replace('0x7e13fb26181', '0x7e13fb26182'), diagnostics.replace('aarch64', 'x86_64'),
                    # The value the guest reported before macOS 27.3.1: one capability fewer (bit 21).
                    diagnostics.replace('0x7e13fb26181', '0x7e13f926181'),
                    '\n'.join(reversed(CPU)), *('\n'.join(CPU + [line]) for line in CPU),
                    *('\n'.join(row for row in CPU if row != line) for line in CPU)):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                local.isa(bad)
        for field in KEY:
            with self.subTest(field=field), self.assertRaises(ValueError):
                local.check_key(KEY | {field: 'different'})
        with self.assertRaises(ValueError):
            local.check_key(KEY | {'fp': 1})
        values = {'git': ARM['git'], 'libc6': ARM['glibc_package'], 'libreoffice-calc': ARM['calc_package'],
                  'python3-uno': ARM['uno_package'],
                  'dpkg': 'arm64', 'loader': diagnostics}

        def read(cmd: tuple[str, ...], **_: object) -> str:
            """Supply checked guest diagnostics without running a subprocess."""
            if cmd[0] == 'dpkg-query':
                return values[cmd[-1]]
            if cmd[0] == '/lib/ld-linux-aarch64.so.1':
                self.assertEqual(cmd[1:], ('--list-diagnostics', '/bin/true'))
                return values['loader']
            return values[cmd[0]]

        with (patch('subprocess.check_output', side_effect=read), patch.object(local, 'arm_elf') as elf,
              patch.object(local, 'digest', side_effect=lambda p: local.TOOLCHAIN[str(p)]),
              patch.object(Path, 'samefile', return_value=True),
              patch('platform.machine', return_value='aarch64'), patch('platform.python_version', return_value='3.12.3'),
              patch('platform.release', return_value=ARM['kernel']), patch('sys.version', ARM['python']),
              patch('platform.freedesktop_os_release', return_value=dict(ID='ubuntu', VERSION_ID='24.04',
                                                                       PRETTY_NAME=ARM['os'])),
              patch('platform.libc_ver', return_value=('glibc', '2.39')),
              patch('shutil.which', return_value='/bin/soffice')):
            self.assertEqual(local.arm_host(), ARM)
            self.assertEqual({str(call.args[0]) for call in elf.call_args_list}, {
                '/lib/ld-linux-aarch64.so.1', '/lib/aarch64-linux-gnu/libc.so.6', '/lib/aarch64-linux-gnu/libm.so.6',
                '/usr/lib/libreoffice/program/soffice.bin', '/venv/bin/python'})
            for field, bad in [('dpkg', 'amd64'), ('loader', x86), ('libc6', '2.39'), ('git', 'unknown'),
                               ('libreoffice-calc', 'unreviewed'),
                               # The earlier image: Calc without the Python bridge the build drives it through.
                               ('python3-uno', ''), ('python3-uno', '4:24.2.7-0ubuntu0.24.04.6')]:
                with self.subTest(field=field), patch.dict(values, {field: bad}), self.assertRaises(ValueError):
                    local.arm_host()
            with patch('platform.machine', return_value='x86_64'), self.assertRaises(ValueError):
                local.arm_host()
            with patch.object(Path, 'samefile', return_value=False), self.assertRaises(ValueError):
                local.arm_host()
            with patch.object(local, 'digest', return_value='0' * 64), self.assertRaises(ValueError):
                local.arm_host()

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

    def write(self, requested: list[str], target: local.Selection = None) -> None:
        """Synthesize records without running any workflow command or workbook program."""
        from test_ci_artifacts_local import examples
        jobs = self.jobs
        self.requested, self.target = requested, target
        items = jobs.plan(jobs.read(), self.scope, requested, target)
        jobs.evidence(self.base / 'plan.json', dict(scope=asdict(self.scope), requested=requested, target=target,
                      workflow=local.digest(jobs.WORKFLOW), jobs=[asdict(item) for item in items]))
        artifacts = {}
        jobs.evidence(self.out / local.HOST, host_record(asdict(self.scope)))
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
                        exports = ['RISK_FRESH_RUN', 'RISK_FRESH_WORKBOOK']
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
        host = host_record(asdict(self.scope), NODE)
        self.jobs.evidence(path, host)
        self.verify()
        for fault in (*({key: 'different'} for key in ARM), {'host_key': KEY | {'fp': 1}}, {'probe': True},
                      {'tree': 'f' * 40}, {'node': None}, {'node': NODE['version']},
                      *({'node': NODE | {field: 'mismatch'}} for field in NODE)):
            self.jobs.evidence(path, host | fault)
            with self.subTest(fault=fault), self.assertRaises(ValueError):
                self.verify()
        for key in ('locks', 'installed', 'yaml_version', 'yaml_sha256', 'wrapper'):
            for record in (host | {key: 'wrong'}, {k: v for k, v in host.items() if k != key}):
                with self.subTest(field=key), self.assertRaises(ValueError):
                    self.jobs.evidence(path, record)
                    self.verify()
        for bad in (local.render(host | {'unknown': True}), local.render(host).replace('{', '{"probe":true,', 1)):
            path.write_text(bad)
            with self.assertRaises(ValueError):
                self.verify()
        path.write_text(local.render(host))
        linked = path.rename(self.out / 'other')
        for link in (path.symlink_to, path.hardlink_to):
            link(linked)
            with self.assertRaises(ValueError):
                self.verify()
            path.unlink()
        with self.assertRaises((OSError, ValueError)):
            self.verify()

    def test_replay_rejects_zero_node_tests_even_with_a_matching_log_hash(self) -> None:
        """Use the real results checker on both the planned dependency and selected step."""
        with patch.dict('sys.modules', ci_results_local=results):
            from test_ci_results_local import node_output
            self.write(['structure_and_reports'], 'Test Gemini review outcomes')
            self.jobs.evidence(self.out / local.HOST, host_record(asdict(self.scope), NODE))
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
        # Only the observed prefix before a command can prove the budget was exhausted.
        timeout = next(x.timeout for x in self.jobs.plan(self.jobs.read(), self.scope, self.requested, self.target)
                       if x.job == 'release_workbook')
        for value in (timeout + 1., .0001, -0.0):
            records = json.loads(original)
            records[0]['seconds'] = value
            self.jobs.evidence(path, records)
            with self.subTest(prefix=value), self.assertRaises(ValueError):
                self.verify()
        records = json.loads(original)
        last = max(r['index'] for r in records if r['status'] == 'passed')
        # The final row includes untimed parsing. A rounded prefix can sum to the exact limit.
        for row in records[:last]:
            row['seconds'] = .001
        records[0]['seconds'] = timeout - (last - 1) * .001
        records[last]['seconds'] = timeout + 1.
        self.jobs.evidence(path, records)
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

    def test_both_consumers_require_the_same_complete_producer(self) -> None:
        """A single-target receipt, partial dependency or another job's manifest cannot stand in."""
        requested = ['structure_and_reports', 'engine_base_calc']
        self.write(requested, local.TWO_ROUTES)
        self.verify()
        argv = ['--sha', self.scope.sha, '--tree', self.scope.tree, '--route', 'full', '--two-routes']
        self.enterContext(patch.object(local, 'workflow_digest', return_value=local.digest(self.jobs.WORKFLOW)))
        result = self.out / 'container-result.json'
        status = dict(image=IMAGE, arguments=argv, returncode=0)
        with self.assertRaises((ValueError, OSError)):
            local.check_exit(self.out, argv, repo=self.jobs.ROOT, node=False)
        for change in ({'image': 'wrong'}, {'arguments': argv[:-1]}, {'returncode': False}, {'returncode': 1},
                       {'other': 1}, {'arguments': argv + ['--probe']}):
            self.jobs.evidence(result, status | change)
            with self.subTest(outer=change), self.assertRaises(ValueError):
                local.check_exit(self.out, argv, repo=self.jobs.ROOT, node=False)
        result.write_text(local.render(status).replace('{', '{"returncode":1,', 1))
        with self.assertRaises(ValueError):
            local.check_exit(self.out, argv, repo=self.jobs.ROOT, node=False)
        self.jobs.evidence(result, status)
        local.check_exit(self.out, argv, repo=self.jobs.ROOT, node=False)
        with self.assertRaises(ValueError):
            local.check_exit(self.out, argv, repo=self.jobs.ROOT, node=True)
        for name, field, wrong in [('plan', 'requested', requested[::-1]), ('plan', 'target', None),
                                   ('plan', 'workflow', '0' * 64), ('plan', 'jobs', [{}, {}, {}]),
                                   ('finished', 'jobs', True), ('finished', 'scope', {}), ('finished', 'cutover_accepted', True)]:
            path = self.base / (name + '.json')
            saved = path.read_bytes()
            self.jobs.evidence(path, json.loads(saved) | {field: wrong})
            with self.subTest(post_exit=(name, field)), self.assertRaises(ValueError):
                local.check_exit(self.out, argv, repo=self.jobs.ROOT, node=False)
            path.write_bytes(saved)
        victim = self.base / 'engine_base_calc-package'
        victim.rename(self.base / 'omitted')
        with self.assertRaises(ValueError):
            local.check_exit(self.out, argv, repo=self.jobs.ROOT, node=False)
        (self.base / 'omitted').rename(victim)
        result.unlink()
        for name, step in local.TWO_ROUTES:
            with self.subTest(job=name), self.assertRaises(ValueError):
                local.completed(self.out, asdict(self.scope), [name], step)
        for field, wrong in [('target', local.TWO_ROUTES[::-1]), ('target', local.TWO_ROUTES[:1]),
                             ('requested', requested[:1]), ('workflow', 'a' * 64)]:
            plan = self.base / 'plan.json'
            original = plan.read_bytes()
            self.jobs.evidence(plan, json.loads(original) | {field: wrong})
            with self.subTest(field=field), self.assertRaises(ValueError):
                self.verify()
            plan.write_bytes(original)
        manifests = json.loads((self.base / 'finished.json').read_text())['artifacts']
        for job in ('fresh_workbooks', 'structure_and_reports', 'engine_base_calc-package'):
            path = self.base / job / 'steps.json'
            original = path.read_bytes()
            for row in json.loads(original):
                if row['status'] == 'transferred':
                    row['manifest'] = next(v for v in manifests.values() if v != row['manifest'])
                elif row['status'] == 'passed':
                    row['status'] = 'failed'
                else:
                    continue
                rows = json.loads(original)
                rows[row['index']] = row
                self.jobs.evidence(path, rows)
                with self.subTest(job=job, index=row['index']), self.assertRaises(ValueError):
                    self.verify()
            path.write_bytes(original)
            moved = path.parent.rename(self.out / 'missing')
            with self.assertRaises(ValueError):
                self.verify()
            moved.rename(path.parent)
        self.verify()

    def test_pair_replays_actual_transfers_and_both_result_parsers(self) -> None:
        """Simulate only the checkout and commands. Run the transfer, result and completion checks."""
        from test_ci_artifacts_local import examples
        with patch.dict('sys.modules', ci_results_local=results):
            from test_ci_results_local import arm, summary

        jobs = self.jobs
        self.base.rmdir()
        workspaces = []
        host = host_record(asdict(self.scope))
        jobs.evidence(self.out / local.HOST, host)

        def checkout(repo: Path, scope: object) -> None:
            self.assertEqual(scope, self.scope)
            self.assertFalse(any(previous.exists() for previous in workspaces))
            repo.mkdir()
            workspaces.append(repo)

        def command(step: dict, repo: Path, env: dict, log: Path, timeout: float) -> None:
            self.assertGreater(timeout, 0.)
            self.assertEqual(repo, workspaces[-1])
            temp = Path(env['RUNNER_TEMP'])
            fresh = temp / 'fresh-workbooks'
            engine = repo / 'scratch' / 'engine-candidate'
            if step['name'] == 'Build the workbook from this commit':
                _, candidate = examples(temp, jobs.ROOT)
                engine.parent.mkdir()
                candidate.rename(engine)
            elif 'GITHUB_ENV' in step['run']:
                self.assertTrue(fresh.is_dir())
                self.assertFalse(engine.exists())
                Path(env['GITHUB_ENV']).write_text(
                    f'RISK_FRESH_WORKBOOK={fresh}/plain/portfolioworkbench-model.xlsm\n'
                    f'RISK_FRESH_RUN={fresh}/plain/release-run.xlsx\n')
            elif step['name'] == local.TWO_ROUTES[0][1]:
                self.assertTrue(all(Path(env[k]).is_file() for k in
                                    ('RISK_FRESH_WORKBOOK', 'RISK_FRESH_RUN')))
                lines = [s for s in step['run'].splitlines() if 'unittest' in s or 'python tests/test_' in s]
                counts = results.STEPS[local.TWO_ROUTES[0]][1]
                log.write_text(''.join(summary(n, next((positions for module, (positions, _) in results.SKIPS.items()
                                                        if f"'{module}'" in line), ()))
                                       for line, n in zip(lines, counts, strict=True)))
                return
            elif step['name'] == results.DISPATCH:
                self.assertTrue(engine.is_dir())
                self.assertFalse(fresh.exists())
                self.assertNotIn('RISK_FRESH_WORKBOOK', env)
                self.assertEqual(env['PART'], 'package')
                log.write_text(arm('package'))
                return
            log.write_text('simulated shell output')

        argv = ['ci_job_local.py', '--out', str(self.out), '--sha', self.scope.sha,
                '--tree', self.scope.tree, '--route', 'full', '--two-routes']
        candidate = jobs.ci_artifacts_local.candidate
        with (patch('sys.argv', argv), patch.object(jobs, 'checkout', side_effect=checkout),
              patch.object(jobs, 'verify_history') as history,
              patch.object(jobs, 'shell', side_effect=command), patch.dict('sys.modules', ci_results_local=results),
              patch.object(jobs.ci_container_local, 'require_preflight', return_value=host),
              patch.object(candidate, 'tree_hash', return_value=candidate.tree_hash(jobs.ROOT))):
            jobs.main()
            self.assertEqual([call.args[0] for call in history.call_args_list], workspaces[1:])
            self.assertEqual(len(set(workspaces)), 3)
            self.requested, self.target = [job for job, step in local.TWO_ROUTES], local.TWO_ROUTES
            self.verify()
            for name, total in (('structure_and_reports', 1023), ('engine_base_calc-package', 45)):
                folder = self.base / name
                ledger = folder / 'steps.json'
                saved = ledger.read_bytes()
                rows = json.loads(saved)
                self.assertEqual(rows[-1]['results']['ran'], total)
                log = folder / f"{rows[-1]['index']:02}.log"
                transcript = log.read_bytes()
                log.write_text(summary(0))
                rows[-1]['log_sha256'] = rows[-1]['results']['log_sha256'] = local.digest(log)
                jobs.evidence(ledger, rows)
                with self.subTest(name=name), self.assertRaises(ValueError):
                    self.verify()
                log.write_bytes(transcript)
                ledger.write_bytes(saved)

    def test_stale_single_target_cannot_complete_pair(self) -> None:
        """A successful package-only plan remains a different request, even with both uploads."""
        self.write(['engine_base_calc'], 'package')
        self.verify()
        with self.assertRaises(ValueError):
            local.completed(self.out, asdict(self.scope), ['structure_and_reports', 'engine_base_calc'], local.TWO_ROUTES)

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
        for member in ('fresh-workbooks/plain/portfolioworkbench-model.xlsm', 'engine-candidate/*/release-example.xlsx'):
            path, = (self.base / 'artifacts').glob(member)
            saved = path.read_bytes()
            path.write_bytes(saved + b'changed')
            with self.assertRaises(ValueError):
                self.verify()
            path.write_bytes(saved)
