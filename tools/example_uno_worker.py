"""Run inside LibreOffice on a Mac, or under the Linux interpreter with python3-uno.

macOS refuses to start the office's bundled interpreter from another program, so on a Mac
the office runs this file itself as a script of its disposable profile (``in_office``).
Only a disposable copy and a private Calc instance enter this worker. No project
modules or workbook macros are loaded here. Results travel as round-trip JSON.
"""
from __future__ import annotations

from collections import defaultdict
import json
import math
import os
from pathlib import Path
import subprocess
import sys
import time
from typing import Any
from uuid import uuid4


def _bulk(sheet: Any, name: str, addresses: dict) -> dict:
    """Read bounded rectangles, including the result cells in each array formula."""
    tiles: dict[tuple[int, int], list] = defaultdict(list)
    for address, (col, row) in addresses.items():
        tiles[(col - 1) // 128, (row - 1) // 256].append((col - 1, row - 1, address))
    values = {}
    for cells in tiles.values():
        columns, rows, _ = zip(*cells)
        x, y = min(columns), min(rows)
        data = sheet.getCellRangeByPosition(x, y, max(columns), max(rows)).getDataArray()
        for col, row, address in cells:
            value = data[row - y][col - x]
            if type(value) not in (float, str, bool) or (type(value) is float and not math.isfinite(value)):
                raise ValueError(f'Invalid formula result at {name}!{address}')
            values[address] = value
    return values


def snapshot(doc: Any, addresses: dict, *, market_status: str = 'none') -> tuple:
    """Store the live chunks, require the shipped states and capture before any export."""
    if market_status not in ('none', 'current'):
        raise ValueError('Invalid expected market state')
    doc.calculateAll()
    sheets = doc.getSheets()
    state = sheets.getByName('Engine_State')
    size = state.getCellRangeByName('B5').getValue()
    if not (1 <= size <= 16383 and size == int(size)):
        raise ValueError('Invalid context size at Engine_State!B5')
    width = int(size)
    current = state.getCellRangeByPosition(1, 12, width, 12)
    stored = state.getCellRangeByPosition(1, 13, width, 13)
    live = current.getDataArray()
    if len(live) != 1 or len(live[0]) != width or any(
            not isinstance(chunk, str) or not 0 < len(chunk) <= 8000 for chunk in live[0]):
        raise ValueError('Invalid live context at Engine_State!B13')
    protected = state.isProtected()
    if protected:
        state.unprotect('')
    try:
        stored.setDataArray(live)
    finally:
        if protected:
            state.protect('')
    doc.calculateAll()
    if stored.getDataArray() != live or current.getDataArray() != live:
        raise ValueError('Stored context at Engine_State!B14 differs from the live context')
    for sheet, cell, expected in (('Engine_State', 'B2', 'current'), ('Risk_Data', 'Z1', market_status)):
        if sheets.getByName(sheet).getCellRangeByName(cell).getString() != expected:
            raise ValueError(f'Expected {expected} at {sheet}!{cell}')
    return live[0], {name: _bulk(sheets.getByName(name), name, cells) for name, cells in addresses.items()}


def _connect(uno: Any, endpoint: str, process: subprocess.Popen) -> Any:
    """Wait only for this worker's one private pipe to become available."""
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', local)
    deadline = time.monotonic() + 45
    while process.poll() is None and time.monotonic() < deadline:
        try:
            remote = resolver.resolve('uno:' + endpoint)
        except uno.getClass('com.sun.star.connection.NoConnectException'):
            time.sleep(0.1)
            continue
        return remote.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', remote)
    raise RuntimeError('Calc did not open the private UNO pipe')


def _export(desktop: Any, copy: Path, target: Path, market_status: str) -> None:
    """Open the copy with document macros and link updates forbidden, capture, then export."""
    import uno

    def option(name: str, value: Any) -> Any:
        """Create one UNO media descriptor property."""
        item = uno.createUnoStruct('com.sun.star.beans.PropertyValue')
        item.Name, item.Value = name, value
        return item

    options = (option('Hidden', True), option('Silent', True),
               option('MacroExecutionMode', uno.getConstantByName('com.sun.star.document.MacroExecMode.NEVER_EXECUTE')),
               option('UpdateDocMode', uno.getConstantByName('com.sun.star.document.UpdateDocMode.NO_UPDATE')))
    doc = desktop.loadComponentFromURL(copy.as_uri(), '_blank', 0, options)
    if doc is None:
        raise RuntimeError('Calc could not open the example copy')
    try:
        result = snapshot(doc, json.loads((target.parent / 'cells.json').read_text('ascii')),
                          market_status=market_status)
        doc.storeToURL(target.as_uri(), (option('FilterName', 'Calc MS Excel 2007 XML'),))
        (target.parent / 'results.json').write_text(json.dumps(result, allow_nan=False), 'ascii')
    finally:
        doc.close(True)


def _run(office: str, copy: Path, target: Path, market_status: str) -> None:
    """Launch a disposable profile and export through its one private pipe."""
    import uno

    profile = target.parent / 'profile'
    endpoint = f'pipe,name=fm{uuid4().hex};urp;StarOffice.ComponentContext'
    command = [office, f'-env:UserInstallation={profile.as_uri()}', '--headless', '--norestore', '--nologo',
               '--nodefault', '--nofirststartwizard', '--accept=' + endpoint]
    process = subprocess.Popen(command)
    try:
        desktop = _connect(uno, endpoint, process)
        try:
            _export(desktop, copy, target, market_status)
        finally:
            desktop.terminate()
    finally:
        if process.poll() is None:
            try:
                process.wait(timeout=10)
            except subprocess.TimeoutExpired:
                process.kill()
                process.wait()
                raise RuntimeError('Calc did not exit after the example export') from None


def in_office(*_: Any) -> None:
    """Entry the office calls on a Mac: export, record any failure beside the target, then quit."""
    copy, target = Path(os.environ['FM_EXAMPLE_COPY']), Path(os.environ['FM_EXAMPLE_TARGET'])
    desktop = globals()['XSCRIPTCONTEXT'].getDesktop()
    try:
        _export(desktop, copy, target, os.environ['FM_EXAMPLE_MARKET'])
    except BaseException as error:
        (target.parent / 'error.txt').write_text(f'{type(error).__name__}: {error}', 'utf-8')
    finally:
        desktop.terminate()


g_exportedScripts = (in_office,)


if __name__ == '__main__':
    _run(sys.argv[1], Path(sys.argv[2]), Path(sys.argv[3]), sys.argv[4])
