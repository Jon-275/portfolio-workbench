"""Locate host-sensitive columns in two complete K9 written views.

Read coordinates from the field registry independently of the engine's generated
values. A reported difference explains host sensitivity and never waives parity.
"""
from __future__ import annotations

from functools import cache
from math import isfinite

import candidate_layout as layout

Key = tuple[str, int, str]


@cache
def _positions() -> tuple[Key, ...]:
    """Enumerate the opening, all postings and all unused cells in workbook order."""
    headers = layout.headers()
    keys = tuple((sheet, row, col) for sheet in layout.SHEETS
                 for row in range(layout.FIRST_ROW, layout.LAST_ROW + 1) for col, _ in headers[sheet])
    if len(headers) != 7 or len(keys) != 58_968 or len(set(keys)) != len(keys):
        raise ValueError('Expected the seven K9 ledgers with 468 columns and 126 rows.')
    return keys


def _coverage(name: str, record: dict, keys: tuple[Key, ...]) -> None:
    """Check key types as well as membership because Python aliases 5 and 5.0."""
    if not isinstance(record, dict) or len(record) != len(keys):
        raise ValueError(f'{name} needs exactly {len(keys)} ledger positions.')
    for key in record:
        if (type(key) is not tuple or len(key) != 3 or type(key[0]) is not str
                or type(key[1]) is not int or type(key[2]) is not str):
            raise ValueError(f'{name} has an invalid ledger coordinate {key!r}.')
    for sheet, row, col in keys:
        if (sheet, row, col) not in record:
            raise ValueError(f'{name} is missing {sheet}!{col}{row}.')


def _typed(key: Key, value: object) -> tuple[str, object]:
    """Represent numbers exactly and preserve the distinction between blank, text and Boolean."""
    if value is None:
        return 'blank', None
    if type(value) is str:
        return 'text', value
    if type(value) is bool:
        return 'bool', value
    if type(value) in (float, int):
        try:
            number = float(value)
        except OverflowError:
            pass
        else:
            if isfinite(number) and number == value:
                return 'number', number.hex()
    sheet, row, col = key
    raise ValueError(f'{sheet}!{col}{row} has an unsupported or inexact cell value.')


def compare(baseline: dict, changed: dict) -> dict:
    """Count exact changed positions, name every affected field and show the first five cells."""
    keys = _positions()
    _coverage('baseline', baseline, keys)
    _coverage('changed', changed, keys)
    fields: set[str] = set()
    first: list[dict] = []
    count = 0
    for key in keys:
        left, right = _typed(key, baseline[key]), _typed(key, changed[key])
        if left == right:
            continue
        count += 1
        sheet, row, col = key
        fields.add(f'{sheet}!{col}')
        if len(first) < 5:
            first.append(dict(cell=f'{sheet}!{col}{row}', baseline=dict(kind=left[0], value=left[1]),
                              changed=dict(kind=right[0], value=right[1])))
    return dict(positions=len(keys), changed=count, fields=sorted(fields), first=first)
