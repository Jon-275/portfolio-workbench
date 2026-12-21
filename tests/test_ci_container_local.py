"""Offline tests for the B4 wrapper. No Docker daemon, Calc or external repository required."""
from __future__ import annotations

from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import ci_container_local as local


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

    def test_missing_or_wrong_summary_cannot_succeed(self) -> None:
        scope = dict(sha='0' * 40, tree='1' * 40, route='full')
        jobs = self.root / 'local-jobs'
        jobs.mkdir()
        (jobs / 'plan.json').write_text(local.render(dict(scope=scope, jobs=[{'job': 'job'}])))
        with self.assertRaises(FileNotFoundError):
            local.completed(self.root, scope)
        valid = dict(scope=scope, jobs=1, cutover_accepted=False)
        summary = jobs / 'finished.json'
        for bad in [dict(scope={}), dict(jobs=0), dict(jobs=True), dict(cutover_accepted=True)]:
            summary.write_text(local.render(valid | bad))
            with self.assertRaises(ValueError):
                local.completed(self.root, scope)
        summary.write_text(local.render(valid))
        local.completed(self.root, scope)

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
