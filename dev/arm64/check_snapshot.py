"""Check the development copy with a fictional local Git worktree, without Docker."""
import os
from pathlib import Path
import runpy
import subprocess
from tempfile import TemporaryDirectory
from unittest import TestCase, main
from unittest.mock import patch


class Snapshot(TestCase):
    """A development command may write only its own checkout."""

    def setUp(self) -> None:
        """Start with a tracked file, a staged addition and an ignored private directory."""
        env = {k: v for k, v in os.environ.items() if not k.startswith('GIT_')}
        env.update(GIT_CONFIG_GLOBAL=os.devnull, GIT_CONFIG_NOSYSTEM='1', GIT_ALLOW_PROTOCOL='file')
        temporary_env = patch.dict(os.environ, env, clear=True)
        temporary_env.start()
        self.addCleanup(temporary_env.stop)
        self.copy = runpy.run_path(str(Path(__file__).with_name('run')))['snapshot']
        scratch = TemporaryDirectory()
        self.addCleanup(scratch.cleanup)
        self.tmp = Path(scratch.name).resolve()
        self.src = self.tmp / 'source'
        self.dst = self.tmp / 'copy'
        self.src.mkdir()
        self.copy.__globals__['ROOT'] = self.src
        self.git(self.src, 'init', '-q')
        self.git(self.src, 'remote', 'add', 'origin', str(self.tmp / 'unused'))
        (self.src / '.gitignore').write_text('private/\n*.tmp\n')
        self.git(self.src, 'add', '.gitignore')
        self.commit()
        (self.src / 'example.tmp').write_text('staged')
        self.git(self.src, 'add', '-f', 'example.tmp')
        (self.src / 'example.tmp').write_text('edited')
        (self.src / 'private').mkdir()
        (self.src / 'private' / 'demo').write_text('fictional')
        (self.src / 'untracked').touch()

    def git(self, path: Path, *args: str) -> str:
        """Read a fixture repository."""
        return subprocess.check_output(['git', *args], cwd=path, text=True).rstrip()

    def commit(self) -> None:
        """Save only synthetic data in the disposable repository."""
        self.git(self.src, '-c', 'user.name=Fixture', '-c', 'user.email=test@example.invalid', 'commit', '-qm', 'demo')

    def test_index_and_edits(self) -> None:
        """Keep staged and unstaged values distinct and leave unknown files out."""
        self.copy(self.dst)
        self.assertEqual(self.git(self.dst, 'status', '--porcelain'), 'AM example.tmp')
        self.assertEqual(self.git(self.dst, 'show', ':example.tmp'), 'staged')
        self.assertEqual((self.dst / 'example.tmp').read_text(), 'edited')
        self.assertFalse((self.dst / 'private').exists())
        self.assertFalse((self.dst / 'untracked').exists())
        self.assertEqual(self.git(self.dst, 'remote'), '')

    def test_published_commit(self) -> None:
        """Bring the one older commit the tests read, with no other history. The pin is the one of the tests."""
        fixture = Path(__file__).resolve().parents[2] / 'tests/fresh_risk_fixture.py'
        self.assertIn(f"FORMULA_COMMIT = '{self.copy.__globals__['PUBLISHED']}'\n", fixture.read_text())
        published = self.git(self.src, 'rev-parse', 'HEAD')
        self.copy.__globals__['PUBLISHED'] = published
        for name in ('second', 'third'):
            (self.src / name).touch()
            self.git(self.src, 'add', name)
            self.commit()
        self.copy(self.dst)
        self.assertEqual(self.git(self.dst, 'show', f'{published}:.gitignore'), 'private/\n*.tmp')
        self.assertEqual(self.git(self.dst, 'rev-list', '--all', '--count'), '1')
        middle = self.git(self.src, 'rev-parse', 'HEAD~1')
        self.assertNotEqual(subprocess.run(['git', 'cat-file', '-e', middle], cwd=self.dst,
                                           stderr=subprocess.DEVNULL).returncode, 0)

    def test_staging_change_during_copy(self) -> None:
        """Refuse a mix of two different file inventories."""
        import shutil

        original = shutil.copyfile

        def added(src: Path, dst: Path) -> None:
            """Change the source index after the copy has started."""
            original(src, dst)
            self.git(self.src, 'add', 'untracked')

        with patch.object(shutil, 'copyfile', side_effect=added), self.assertRaisesRegex(SystemExit, 'index'):
            self.copy(self.dst)

    def test_environment(self) -> None:
        """Fail before cloning when a parent process selected a different repository or index."""
        for variable in ('GIT_DIR', 'GIT_INDEX_FILE', 'GIT_WORK_TREE', 'GIT_COMMON_DIR'):
            with self.subTest(variable=variable), patch.dict(os.environ, {variable: str(self.src / '.git')}):
                with self.assertRaisesRegex(SystemExit, 'Git'):
                    self.copy(self.tmp / variable)
        self.assertEqual(self.git(self.src, 'remote'), 'origin')
        self.assertEqual(self.git(self.src, 'show', ':example.tmp'), 'staged')

    def test_private_history(self) -> None:
        """A staged deletion must not leave private bytes in the transferred commit."""
        self.git(self.src, 'add', '-f', 'private/demo')
        self.commit()
        self.git(self.src, 'rm', '-q', '--cached', 'private/demo')
        with self.assertRaisesRegex(SystemExit, 'private'):
            self.copy(self.dst)
        self.assertFalse(self.dst.exists())


if __name__ == '__main__':
    main()
