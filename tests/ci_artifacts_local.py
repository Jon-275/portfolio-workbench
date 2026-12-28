"""Check the actual workbook producers' contracts before trusting a transfer digest."""
from __future__ import annotations

from pathlib import Path
from xml.etree import ElementTree
from zipfile import BadZipFile, ZipFile

import engine_candidate_workbook as candidate


def _workbook(path: Path) -> None:
    """Require readable workbook packages of the expected macro type and check every member's CRC."""
    # The build is the only macro package. The completed run and the calculated draft are each
    # written as a new plain .xlsx (release_example_run and the candidate build), with no VBA project.
    macro = path.suffix == '.xlsm'
    kind = 'ms-excel.sheet.macroEnabled' if macro else 'openxmlformats-officedocument.spreadsheetml.sheet'
    core = {'[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels',
            'xl/worksheets/sheet1.xml'}
    if macro:
        core.add('xl/vbaProject.bin')
    try:
        with ZipFile(path) as package:
            members = set(package.namelist())
            if (len(members) != len(package.infolist()) or not core <= members
                    or any(not package.getinfo(name).file_size for name in core)
                    or ('xl/vbaProject.bin' in members) != macro or package.testzip() is not None):
                raise ValueError(f'Incomplete or invalid workbook ZIP in {path}')
            types = ElementTree.fromstring(package.read('[Content_Types].xml'))
            overrides = [entry.get('ContentType') for entry in types
                         if entry.tag == '{http://schemas.openxmlformats.org/package/2006/content-types}Override'
                         and entry.get('PartName') == '/xl/workbook.xml']
            if overrides != [f'application/vnd.{kind}.main+xml']:
                raise ValueError(f'Unexpected workbook content type in {path}')
    except (BadZipFile, ElementTree.ParseError, RuntimeError) as exc:
        raise ValueError(f'Unreadable workbook package {path}') from exc


def required(key: str, folder: Path, repo: Path) -> None:
    """Require exactly the workbooks and input identity expected in one clean job checkout."""
    if key == 'fresh-workbooks':
        files = {'plain/portfolioworkbench-model.xlsm', 'plain/release-run.xlsx'}
    elif key == 'engine-candidate':
        # This is the build-input digest printed by --hash, distinct from the Git tree ID.
        version = candidate.tree_hash(repo)
        files = {f'{version}/{name}' for name in ('portfolioworkbench-model.xlsm', 'release-example.xlsx', 'tree-hash.txt')}
    else:
        raise ValueError(f'Unknown local artifact {key!r}')
    if not folder.is_dir() or folder.is_symlink():
        raise ValueError(f'Missing or linked artifact {folder}')
    directories = {Path(name).parent.name for name in files}
    if {p.name for p in folder.iterdir()} != directories:
        raise ValueError(f'Unexpected artifact root contents in {folder}')
    for name in directories:
        directory = folder / name
        if (directory.is_symlink() or not directory.is_dir()
                or set(directory.iterdir()) != {folder / file for file in files if Path(file).parent.name == name}):
            raise ValueError(f'Unexpected artifact contents in {directory}')
    for file in sorted(files):
        path = folder / file
        if path.is_symlink() or not path.is_file() or not path.stat().st_size:
            raise ValueError(f'Missing, empty or linked artifact member {path}')
        if path.name == 'tree-hash.txt':
            if path.read_bytes() != (path.parent.name + '\n').encode('ascii'):
                raise ValueError('Candidate tree hash does not match its inputs.')
        else:
            _workbook(path)
