"""Offline end-state checks for the two workbook artifacts, using tiny ZIP fixtures."""
from __future__ import annotations

from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

import ci_artifacts_local as artifacts
import engine_candidate_workbook as candidate


def example_book(path: Path) -> None:
    """Create only the package members inspected at the transfer boundary."""
    path.parent.mkdir(parents=True, exist_ok=True)
    macro = path.suffix == '.xlsm'
    kind = ('ms-excel.sheet.macroEnabled' if macro else 'openxmlformats-officedocument.spreadsheetml.sheet')
    types = ('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
             f'<Override PartName="/xl/workbook.xml" ContentType="application/vnd.{kind}.main+xml"/></Types>')
    with ZipFile(path, 'w') as book:
        book.writestr('[Content_Types].xml', types)
        book.writestr('_rels/.rels', '<Relationships/>')
        book.writestr('xl/_rels/workbook.xml.rels', '<Relationships/>')
        book.writestr('xl/workbook.xml', '<workbook/>')
        book.writestr('xl/worksheets/sheet1.xml', '<worksheet/>')
        if macro:
            book.writestr('xl/vbaProject.bin', b'fixture')


def examples(parent: Path, repo: Path) -> tuple[Path, Path]:
    """Populate the current source and engine handoff layouts with no real workbook build."""
    fresh = parent / 'fresh-workbooks'
    for name in ('plain/portfolioworkbench-model.xlsm', 'plain/release-run.xlsx'):
        example_book(fresh / name)
    engine = parent / 'engine-candidate'
    version = candidate.tree_hash(repo)
    dest = engine / version
    example_book(dest / 'portfolioworkbench-model.xlsm')
    example_book(dest / 'release-example.xlsx')
    (dest / 'tree-hash.txt').write_text(version + '\n')
    return fresh, engine


class WorkbookArtifacts(unittest.TestCase):
    """Reject incomplete producers independently of any comparison with a copied manifest."""

    def setUp(self) -> None:
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.repo = self.root / 'checkout'
        for name in ('tools/build_model.sh', 'contracts/contract.csv', 'workbook/build-template.xlsx'):
            file = self.repo / name
            file.parent.mkdir(parents=True)
            file.write_text('content')
        self.fresh, self.engine = examples(self.root, self.repo)
        self.version, = self.engine.iterdir()

    def test_both_complete_and_matching_real_hash_entrypoint(self) -> None:
        artifacts.required('fresh-workbooks', self.fresh, self.repo)
        artifacts.required('engine-candidate', self.engine, self.repo)
        root = Path(__file__).resolve().parents[1]
        expected = subprocess.check_output([sys.executable, '-B', 'tests/engine_candidate_workbook.py', '--hash'],
                                           cwd=root, text=True).strip()
        directory = self.engine / expected
        self.version.rename(directory)
        (directory / 'tree-hash.txt').write_text(expected + '\n')
        artifacts.required('engine-candidate', self.engine, root)

    def test_every_member_missing_empty_or_linked(self) -> None:
        for folder in (self.fresh, self.engine):
            for path in sorted(p for p in folder.rglob('*') if p.is_file()):
                with self.subTest(path=path.relative_to(self.root)):
                    copy = path.rename(self.root / 'copy')
                    with self.assertRaises(ValueError):
                        artifacts.required(folder.name, folder, self.repo)
                    path.touch()
                    with self.assertRaises(ValueError):
                        artifacts.required(folder.name, folder, self.repo)
                    path.unlink()
                    path.symlink_to(copy)
                    with self.assertRaises(ValueError):
                        artifacts.required(folder.name, folder, self.repo)
                    path.unlink()
                    copy.rename(path)

    def test_mismatched_version_stale_inputs_extra_or_unknown_artifact(self) -> None:
        with self.assertRaises(ValueError):
            artifacts.required('wrong', self.fresh, self.repo)
        marker = self.version / 'tree-hash.txt'
        marker.write_text('f' * 64 + '\n')
        with self.assertRaises(ValueError):
            artifacts.required(self.engine.name, self.engine, self.repo)
        marker.write_text(self.version.name + '\n')
        stale = self.engine / ('b' * 64)
        stale.mkdir()
        with self.assertRaises(ValueError):
            artifacts.required(self.engine.name, self.engine, self.repo)
        stale.rmdir()
        (self.repo / 'tools/build_model.sh').write_text('changed')
        with self.assertRaises(ValueError):
            artifacts.required(self.engine.name, self.engine, self.repo)
        (self.fresh / 'extra').touch()
        with self.assertRaises(ValueError):
            artifacts.required(self.fresh.name, self.fresh, self.repo)

    def test_invalid_package_wrong_macro_type_or_bad_crc(self) -> None:
        plain = self.fresh / 'plain'
        path = plain / 'portfolioworkbench-model.xlsm'
        original = path.read_bytes()
        for bad in (b'not a package', (self.version / 'release-example.xlsx').read_bytes(),
                    original.replace(b'<worksheet/>', b'<worksheez/>')):
            with self.subTest(corrupt=len(bad)), self.assertRaises(ValueError):
                path.write_bytes(bad)
                artifacts.required(self.fresh.name, self.fresh, self.repo)

    def test_release_run_is_a_plain_workbook_with_no_vba_project(self) -> None:
        """The completed run is written as a new .xlsx by the example route: it carries no macro package."""
        run = self.fresh / 'plain/release-run.xlsx'
        plain = run.read_bytes()
        macro = self.root / 'different.xlsm'
        example_book(macro)
        # The plain build under the run's name: a macro package where a plain workbook belongs.
        run.write_bytes(macro.read_bytes())
        with self.assertRaises(ValueError):
            artifacts.required(self.fresh.name, self.fresh, self.repo)
        # A plain content type with a VBA project left in the package.
        with ZipFile(run, 'w') as replacement, ZipFile(self.version / 'release-example.xlsx') as source:
            for name in source.namelist():
                replacement.writestr(name, source.read(name))
            replacement.writestr('xl/vbaProject.bin', b'fixture')
        with self.assertRaises(ValueError):
            artifacts.required(self.fresh.name, self.fresh, self.repo)
        # And the build itself may not arrive as a plain workbook.
        run.write_bytes(plain)
        artifacts.required(self.fresh.name, self.fresh, self.repo)
        (self.fresh / 'plain/portfolioworkbench-model.xlsm').write_bytes(plain)
        with self.assertRaises(ValueError):
            artifacts.required(self.fresh.name, self.fresh, self.repo)
