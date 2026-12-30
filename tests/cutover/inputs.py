"""I16 Python input observations from an ordered list of actual workbook cases.

The caller owns the trusted fixture list, I1 host identification and the external
C0 pin. Workbook bytes are provenance for each observation. Stage comparisons
check what the reader returned, since the workbook itself changes during cutover.
The K3 VBA array comparison is separate and remains pending.
"""
from __future__ import annotations

from collections.abc import Iterator, Mapping, Sequence
from dataclasses import fields, is_dataclass
from hashlib import sha256
from io import BytesIO
import json
import math
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from risk_engine import plan_inputs

HEADER = {'schema': 1, 'reader': 'python.PlanInputs', 'vba': 'pending', 'entry_accepted': False}


def _canonical(value: Any) -> bytes:
    """Preserve types across JSON round trips without relying on mapping serialization order."""
    return json.dumps(value, ensure_ascii=True, sort_keys=True, separators=(',', ':'), allow_nan=False).encode()


def _hash(value: Any) -> str:
    """Hash an explicitly ordered population."""
    return sha256(_canonical(value)).hexdigest()


def _entries(value: Any, path: list) -> Iterator[list]:
    """Visit each field in declaration or reader order, including empty collections and typed keys."""
    if is_dataclass(value) and not isinstance(value, type):
        members = fields(value)
        yield [path, type(value).__name__, len(members)]
        for member in members:
            yield from _entries(getattr(value, member.name), [*path, ['field', member.name]])
    elif isinstance(value, Mapping):
        yield [path, 'mapping', len(value)]
        for key, child in value.items():
            if type(key) not in (int, str):
                raise ValueError(f'Unexpected input key at {path}')
            yield from _entries(child, [*path, [type(key).__name__, key]])
    elif type(value) is tuple:
        yield [path, 'tuple', len(value)]
        for i, child in enumerate(value):
            yield from _entries(child, [*path, ['index', i]])
    elif type(value) is float:
        if not math.isfinite(value):
            raise ValueError(f'Nonfinite input at {path}')
        yield [path, 'float', value.hex()]
    elif type(value) is int:
        yield [path, 'int', hex(value)]
    elif type(value) in (bool, str):
        yield [path, type(value).__name__, value]
    elif value is None:
        yield [path, 'blank', None]
    else:
        raise ValueError(f'Unexpected input type at {path}: {type(value).__name__}')


def _case(name: str, workbook_sha256: str, entries: list) -> dict:
    """Bind the ordered field paths and types separately from their exact values."""
    if not entries or entries[0][:2] != [[], 'PlanInputs']:
        raise ValueError(f'{name}: missing PlanInputs')
    shape = [[path, kind] for path, kind, value in entries]
    if len({_canonical(path) for path, _ in shape}) != len(shape):
        raise ValueError(f'{name}: duplicate input path')
    return dict(name=name, workbook_sha256=workbook_sha256, entries=entries,
                nodes=len(entries), numbers=sum(kind in ('float', 'int') for _, kind in shape),
                fields_sha256=_hash(shape), values_sha256=_hash(entries))


def _capture(name: str, path: Path) -> dict:
    """Hash and open the same bytes in formula view. Never substitute an override or cached result."""
    if not path.is_file() or path.is_symlink():
        raise ValueError(f'{name}: missing or linked input workbook')
    data = path.read_bytes()
    with BytesIO(data) as stream:
        book = load_workbook(stream, read_only=True, data_only=False, keep_links=False)
        try:
            plan = plan_inputs.read_plan_inputs(book)
        finally:
            book.close()
    if type(plan) is not plan_inputs.PlanInputs:
        raise ValueError(f'{name}: expected a PlanInputs record')
    return _case(name, sha256(data).hexdigest(), list(_entries(plan, [])))


def _names(names: list[str]) -> None:
    """Do not permit an empty, ambiguous or collapsed population."""
    if not names or any(type(name) is not str or not name.strip() for name in names) or len(set(names)) != len(names):
        raise ValueError('Expected unique, nonempty shipped or phase fixture names')


def _host(key: Mapping[str, object]) -> dict:
    """Carry the supplied host key exactly. Its host probe belongs to I1."""
    if not isinstance(key, Mapping) or not key or any(
            type(name) is not str or not name.strip() or type(value) not in (str, int, bool)
            or (isinstance(value, str) and not value.strip()) for name, value in key.items()):
        raise ValueError('Missing or invalid I16 host key')
    return dict(key)


def input_inventory(workbooks: Sequence[tuple[str, Path]], *, host_key: Mapping[str, object]) -> dict:
    """Read the caller's named workbooks in order. This is never a complete I16 approval."""
    host = _host(host_key)
    if not isinstance(workbooks, Sequence) or isinstance(workbooks, (str, bytes)):
        raise ValueError('Supply an ordered sequence of named input workbooks')
    cases = list(workbooks)
    _names([name for name, path in cases])
    return dict(HEADER, host_key=host, workbooks=len(cases), cases=[_capture(name, path) for name, path in cases])


def _validate(record: dict) -> list[dict]:
    """Reject missing data, fabricated summaries and claims of VBA or entry completion."""
    if set(record) != {*HEADER, 'host_key', 'workbooks', 'cases'} or _canonical(
            {key: record[key] for key in HEADER}) != _canonical(HEADER):
        raise ValueError('Unexpected I16 Python inventory header')
    cases = record['cases']
    if type(cases) is not list or type(record['workbooks']) is not int or record['workbooks'] != len(cases):
        raise ValueError('Missing ordered input cases')
    _names([case['name'] for case in cases])
    for case in cases:
        name = case['name']
        digest = case['workbook_sha256']
        if type(digest) is not str or len(digest) != 64 or set(digest) - set('0123456789abcdef'):
            raise ValueError(f'{name}: invalid workbook digest')
        if _canonical(case) != _canonical(_case(name, digest, case['entries'])):
            raise ValueError(f'{name}: changed input evidence')
    return cases


def compare_inputs(reference: dict, current: dict) -> None:
    """Compare a stage to a trusted C0 Python record without rewriting either observation."""
    if type(reference) is not dict or type(current) is not dict:
        raise ValueError('Malformed I16 input evidence')
    host = _host(current.get('host_key', {}))
    if _canonical(_host(reference.get('host_key', {}))) != _canonical(host):
        raise ValueError(f'No cutover pin for host key {host}')
    try:
        old, new = _validate(reference), _validate(current)
    except (KeyError, IndexError, TypeError) as exc:
        raise ValueError('Malformed I16 input evidence') from exc
    if [case['name'] for case in old] != [case['name'] for case in new]:
        raise ValueError('Shipped or phase fixture population or order changed')
    for before, after in zip(old, new, strict=True):
        if before['fields_sha256'] != after['fields_sha256']:
            raise ValueError(f"{before['name']}: input fields, types, keys or order changed")
        for left, right in zip(before['entries'], after['entries'], strict=True):
            if _canonical(left) != _canonical(right):
                raise ValueError(f"{before['name']}: host key matches, values differ at {left[0]}")
