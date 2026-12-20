"""Measure Excel's near-equality behavior on a disposable three-cell test case.

Run once with the native funding checks, using the same isolated session rules.
This records the comparison and serialized precision separately. Never infer
one from the other or use the comparison to qualify a release.
"""

from datetime import datetime, timezone
import json
from pathlib import Path
import shutil
from typing import Any

import openpyxl

import engine_state_mac as native

EVIDENCE = Path(__file__).resolve().parents[1] / 'private' / 'v18-evidence' / 'k6'
SHEET = 'Precision'
FORMULAS = ('=62-2^-46', '=A1=A2')


def fixture(path: Path) -> None:
    """Start with an error so the comparison cannot yet yield a Boolean."""
    book = openpyxl.Workbook()
    try:
        sheet = book.active
        sheet.title = SHEET
        sheet['A1'] = '=NA()'
        sheet['A2'], sheet['A3'] = FORMULAS
        book.save(path)
    finally:
        book.close()


def observation(values: tuple[Any, ...], formulas: tuple[Any, ...]) -> dict[str, Any]:
    """Require the actual comparison result even when serialized values coincide."""
    first, second, equal = values
    if formulas != FORMULAS or type(equal) is not bool or first != 62:
        raise ValueError('Missing native equality result or different operands.')
    if type(second) not in (float, int) or not (62 - 2 ** -46 <= second <= 62):
        raise ValueError('Missing or unexpected saved second operand.')
    return dict(excel_equal=equal, saved_equal=first == second, saved_second_hex=float(second).hex(),
                mathematical_second_hex=float(62 - 2 ** -46).hex(), saved_first=first, formulas=formulas)


def readback(path: Path) -> dict[str, Any]:
    """Read formula text and the boolean cache from two independent views."""
    rows = []
    for cached in (False, True):
        book = openpyxl.load_workbook(path, read_only=True, data_only=cached)
        try:
            if book.sheetnames != [SHEET]:
                raise ValueError('Unexpected session workbook.')
            rows.append(tuple(row[0] for row in book[SHEET].iter_rows(min_row=1, max_row=3, max_col=1,
                                                                     values_only=True)))
        finally:
            book.close()
    if rows[0][0] != 62:
        raise ValueError('The first operand must be the edited literal.')
    return observation(rows[1], rows[0][1:])


def run() -> Path:
    """Use the fixed local driver and retain a new receipt without replacing existing evidence."""
    from mac_funding_proof_driver import discard_working_copy, excel_working_copy

    EVIDENCE.mkdir(parents=True, exist_ok=True)
    receipt = EVIDENCE / 'excel-equals-probe.json'
    copy = receipt.with_suffix('.xlsx')
    if receipt.exists() or copy.exists():
        raise FileExistsError('Preserve the prior precision evidence before a new run.')
    excel = native.Excel()
    path = excel_working_copy('equality-probe.xlsx')
    fixture(path)
    before = native.digest(path)
    opened = excel.call('open', path, before)
    try:
        pid = excel.pid()
        # Any cached comparison before this edit is an error, never a valid answer.
        excel.call('edit', path, SHEET, 'A1', '62')
        excel.call('save', path)
        if not pid or excel.pid() != pid:
            raise ValueError('The Excel process changed during the measurement.')
    finally:
        excel.call('close', path)
    report = readback(path)
    report.update(measured=datetime.now(timezone.utc).isoformat(), excel_build=native.excel_build(opened),
                  macos_build=native.macos_build(), commit=native.commit(), initial_sha256=before,
                  workbook_sha256=native.digest(path), driver_sha256=native.digest(native.SCRIPT))
    with path.open('rb') as source, copy.open('xb') as destination:
        shutil.copyfileobj(source, destination)
    with receipt.open('x', encoding='utf-8') as file:
        json.dump(report, file, indent=2)
        file.write('\n')
    discard_working_copy(path)
    return receipt


if __name__ == '__main__':
    print(run())
