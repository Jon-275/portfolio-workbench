"""Calculate the shipped example with a disposable Calc instance.

The original package, plus only the newly stored base context, goes to saved.
Return every formula's typed pre-export result. The caller writes those caches
and the host stamp without any subsequent application save.
"""
from __future__ import annotations

import json
import os
from pathlib import Path
import re
import shutil
import signal
import subprocess
import sys
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from workbook_formulas import address_of, area, column_letter
import xlsx_values as xlsx

Results = dict[str, dict[str, float | str | bool]]


def _coordinates(source: Path) -> dict:
    """Count each original formula cell, including shared members and whole array ranges."""
    addresses = {}
    with ZipFile(source) as book:
        for sheet, part in xlsx.sheet_parts(book).items():
            cells = {}
            root = xlsx._read_xml_part(book, part, worksheet=True)
            for formula in root.iter(xlsx.X + 'f'):
                anchor = formula.getparent().get('r')
                if formula.get('t') == 'array':
                    span = area(formula.get('ref', anchor), sheet)
                    if span.sheet != sheet or address_of(anchor) != (span.min_col, span.min_row):
                        raise ValueError(f'Invalid array range at {sheet}!{anchor}')
                    cells.update((cell, address_of(cell)) for cell in span.cells())
                else:
                    cells[anchor] = address_of(anchor)
            if cells:
                addresses[sheet] = cells
    if not addresses:
        raise ValueError('No example formulas to calculate')
    return addresses


def _types(export: Path, addresses: dict, results: Results) -> None:
    """Use Calc's saved type to recognize logical doubles and refuse formula errors."""
    if results.keys() != addresses.keys():
        raise ValueError('Missing or extra calculated worksheets')
    with ZipFile(export) as book:
        parts = xlsx.sheet_parts(book)
        for sheet, expected in addresses.items():
            values = results[sheet]
            if values.keys() != expected.keys():
                raise ValueError(f'Incomplete or extra formula results on {sheet}')
            root = xlsx._read_xml_part(book, parts[sheet], worksheet=True)
            seen = set()
            for cell in root.iter(xlsx.X + 'c'):
                address = cell.get('r')
                if address not in values:
                    continue
                value, kind = values[address], cell.get('t', 'n')
                if kind == 'e':
                    raise ValueError(f'Formula error at {sheet}!{address}')
                if kind == 'b':
                    if type(value) not in (bool, float) or value not in (0., 1.):
                        raise ValueError(f'Invalid logical result at {sheet}!{address}')
                    values[address] = bool(value)
                seen.add(address)
            if missing := values.keys() - seen:
                raise ValueError(f'Missing Calc export cell {sheet}!{min(missing)}')


def _python(office: Path) -> Path:
    """Use the Mac app's UNO runtime or the Ubuntu interpreter with python3-uno."""
    if sys.platform != 'darwin':
        return Path('/usr/bin/python3')
    if office.parent.name != 'MacOS':
        with office.open('rb') as script:
            match = re.fullmatch(rb'#!/bin/bash\nexec "(/[^"$`\\\r\n]+/soffice)" +"\$@"\n?', script.read(4096))
        if not match:
            raise ValueError('Set SOFFICE_BIN to the Mac application executable')
        office = Path(os.fsdecode(match[1])).resolve(strict=True)
    return office.parent.parent / 'Resources' / 'python'


def _run(copy: Path, target: Path, addresses: dict, *, soffice: str | None, timeout: int,
         market_status: str) -> tuple[list[str], Results]:
    """Use one isolated process group, timeout and scratch directory for worker and Calc."""
    launcher = shutil.which(soffice or os.environ.get('SOFFICE_BIN') or 'soffice')
    if launcher is None:
        raise RuntimeError('LibreOffice is required for example calculation')
    office = Path(launcher).resolve(strict=True)
    worker = Path(__file__).resolve().with_name('example_uno_worker.py')
    (target.parent / 'cells.json').write_text(json.dumps(addresses), 'ascii')
    env = {k: v for k, v in os.environ.items() if k not in ('PYTHONPATH', 'PYTHONHOME', 'URE_BOOTSTRAP', 'UNO_PATH')}
    command = [_python(office), '-B', '-s', worker, office, copy, target, market_status]
    process = subprocess.Popen(command, cwd=target.parent, env=env, start_new_session=True,
                               stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.PIPE)
    try:
        _, errors = process.communicate(timeout=timeout)
        if process.returncode:
            detail = errors.decode(errors='replace').strip().splitlines()[-1:]
            raise RuntimeError('Example Calc worker failed. ' + ''.join(detail))
    except BaseException:
        try:
            os.killpg(process.pid, signal.SIGKILL)
        except ProcessLookupError:
            pass
        process.wait()
        raise
    chunks, results = json.loads((target.parent / 'results.json').read_text('ascii'))
    return chunks, results


def calculate(source: Path, saved: Path, *, soffice: str | None = None, timeout: int = 240,
              market_status: str = 'none') -> Results:
    """Capture exact results and write a context-only copy, leaving the source untouched."""
    if saved.exists() or saved.is_symlink() or source.resolve() == saved.resolve():
        raise ValueError('Use a new destination for the calculated example')
    with TemporaryDirectory(prefix='fm-example-') as folder:
        root = Path(folder).resolve()
        copy, target = root / ('example' + source.suffix), root / 'export.xlsx'
        shutil.copyfile(source, copy)
        addresses = _coordinates(copy)
        chunks, results = _run(copy, target, addresses, soffice=soffice, timeout=timeout, market_status=market_status)
        _types(target, addresses, results)
        stored = {f'{column_letter(col)}14': text for col, text in enumerate(chunks, 2)}
        xlsx.write_values(source, saved, {'Engine_State': stored})
        return results
