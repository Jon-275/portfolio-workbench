"""Check the actual workbook producers' contracts before trusting a transfer digest."""
from __future__ import annotations

from pathlib import Path
from xml.etree import ElementTree
from zipfile import BadZipFile, ZipFile

import engine_candidate_workbook as candidate


def _workbook(path: Path) -> bytes:
    """Require readable workbook packages of the expected macro type and check every member's CRC."""
    # release_example_run.prepare_trial_copy and the subsequent cache writer
    # preserve the plain release's ZIP parts despite the .xlsx output name.
    macro = path.name != 'release-example.xlsx'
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
            return package.read('xl/vbaProject.bin') if macro else b''
    except (BadZipFile, ElementTree.ParseError, RuntimeError) as exc:
        raise ValueError(f'Unreadable workbook package {path}') from exc


def required(key: str, folder: Path, repo: Path) -> None:
    """Require exactly the workbooks and input identity expected in one clean job checkout."""
    if key == 'fresh-workbooks':
        files = {'plain/retirement-model.xlsm', 'ordered/retirement-model.xlsm', 'plain/release-run.xlsx'}
    elif key == 'engine-candidate':
        # This is the build-input digest printed by --hash, distinct from the Git tree ID.
        version = candidate.tree_hash(repo)
        files = {f'{version}/{name}' for name in ('retirement-model.xlsm', 'release-example.xlsx', 'tree-hash.txt')}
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
    plain_projects = set()
    for file in sorted(files):
        path = folder / file
        if path.is_symlink() or not path.is_file() or not path.stat().st_size:
            raise ValueError(f'Missing, empty or linked artifact member {path}')
        if path.name == 'tree-hash.txt':
            if path.read_bytes() != (path.parent.name + '\n').encode('ascii'):
                raise ValueError('Candidate tree hash does not match its inputs.')
        else:
            project = _workbook(path)
            if path.parent.name == 'plain':
                plain_projects.add(project)
    if len(plain_projects) > 1:
        raise ValueError('The market run must retain the same VBA project as the plain source.')
