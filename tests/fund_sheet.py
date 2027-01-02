"""Type a person's fund entries into a copy of a workbook in LibreOffice and read what its formulas say.

``fund_sheet.bas`` runs one list of commands in one session, with the macros of the workbook disabled. A state costs
the recalculation of what it changes, so a test can walk through hundreds of them.
"""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from pathlib import Path
from shutil import copyfile
from urllib.parse import quote

import engine_parity as parity
from engine_fixture import decode_cell, encode
from risk_engine.funds import Cell

DRIVER = Path(__file__).with_suffix('.bas')
ENTRY = 'Standard.FundSheetDriver.Sheet_Run'
CODEC = 'ParityCodec'
# What a cell with an error reads as.
ERROR = '#ERROR'
Place = tuple[str, str]


def local(formula: str) -> str:
    """A formula with no text in it as LibreOffice's own interface takes it: semicolons, and a point after a sheet."""
    return re.sub(r'(\w+)!', r'$\1.', formula.replace(',', ';'))


def enter(place: Place, value: Cell) -> str:
    """The command that types one value, or a formula when the text starts with an equals sign."""
    where = f'{place[0].replace(" ", "_")} {place[1]}'
    if value is None:
        return f'b {where}'
    if isinstance(value, bool):
        # LibreOffice holds no logical value outside a formula.
        return f'f {where} {quote("=TRUE()" if value else "=FALSE()", safe="")}'
    if isinstance(value, str) and value.startswith('='):
        return f'f {where} {quote(local(value), safe="")}'
    if isinstance(value, str):
        return f't {where} {quote(value, safe="")}'
    return f'n {where} {encode(float(value))}'


def hold(sheet: str, source: str, target: str) -> str:
    """The command that keeps the values of one range in another."""
    return f'hold {sheet.replace(" ", "_")} {source} {target}'


def read(label: str, places: Sequence[Place]) -> str:
    """The command that logs some cells under a label with no space."""
    if ' ' in label or '|' in label:
        raise ValueError(f'Not a label: {label!r}.')
    return f'read {label} ' + ' '.join(f'{sheet.replace(" ", "_")} {address}' for sheet, address in places)


def value_of(token: str) -> Cell:
    """The value of one logged cell."""
    return ERROR if token == 'e' else decode_cell(token)


def install(profile: Path) -> None:
    """Install the driver and the exact number codec in a created profile."""
    parity.install_profile(profile, {'FundSheetDriver': DRIVER.read_text('ascii'), CODEC: parity.loader_sources()[CODEC]})


def run(profile: Path, workbook: Path, folder: Path, commands: Sequence[str], *, limit: float = 900.0) -> Mapping[str, tuple[Cell, ...]]:
    """Run the commands on a copy of the workbook and give each label's cells."""
    folder.mkdir(parents=True)
    copyfile(workbook, folder / workbook.name)
    (folder / 'commands.txt').write_text(''.join(f'{line}\n' for line in (workbook.name, *commands)), encoding='ascii')
    outcome = parity.run_macro(profile, ENTRY, {'FUND_SHEET_DIR': str(folder)}, done=folder / 'done.txt', limit=limit,
                               started=folder / 'started.txt')
    if outcome.status != 'done':
        raise AssertionError(f'The sheet run did not finish: {outcome}.')
    found: dict[str, tuple[Cell, ...]] = {}
    for line in (folder / 'results.txt').read_text('ascii').splitlines():
        label, *tokens = line.split('|')
        if label in found:
            raise ValueError(f'{label} is logged twice.')
        found[label] = tuple(value_of(token) for token in tokens)
    return found
