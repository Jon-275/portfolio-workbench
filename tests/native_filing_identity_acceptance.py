"""Verify selected Medicare return facts in an engine plan and its saved market batch."""
from __future__ import annotations

from argparse import ArgumentParser
from collections.abc import Callable
import os
from pathlib import Path
from shutil import which
import sys
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))
from example_reference import refresh
from filing_inputs import COMMON
from filing_risk_identity import FILING_NATIVE_SCHEMA, FILING_ROWS, FilingRiskIdentity, read_selected_filing_identity
from fresh_risk_fixture import fresh_risk_workbook
import input_order
import irmaa_history
from risk_engine.market_layout import trial
import state_catalog
import state_filing
from state_policy import CALIFORNIA_POLICY
from xlsx_read import Sheet, Workbook, q, sheet_parts
from xlsx_values import write_values


CASES = {
    'known': {},
    'active-edit': {'D139': 'MFJ'},
    'inactive-edit': {'E139': 'MFJ'},
    'blank': {f'D{row}': None for row in (122, 123, 138, 139, 140, 141)} | {'D104': 65},
    'longevity-blocked': {'D53': 63, 'D104': 64, 'D141': None},
    'longevity-ready': {'D53': 63, 'D104': 64},
}


def entered(draft: Path, root: Path, name: str) -> Path:
    """Edit only fictional input cells, with a known inactive scenario and one fixed/flexible pair."""
    source = root / f'{name}{draft.suffix}'
    overrides = {'B4': 1, 'B130': 2026, 'D136': 'CA', 'E139': 'Single',
                 **{f'D{row}': value for row, value in COMMON.items()}, **CASES[name]}
    write_values(draft, source, {'Inputs': overrides, 'Risk_Settings': {'B29': 1, 'B31': 0}})
    return source


def selected(inputs: Sheet, editor: Sheet | None) -> FilingRiskIdentity:
    """Compare the canonical selectors with the literals at their editable positions."""
    addresses = ('B4', *(f'{col}{row}' for row in FILING_ROWS for col in 'BDEF'))
    raw, cached = {}, {}
    for key in addresses:
        cell = inputs[key]
        if key.startswith('B'):
            cached[key] = cell.value
        if editor is not None and key in input_order.ENTRIES:
            if '=' + (cell.formula or '') != input_order.relay(key):
                raise ValueError(f'Inputs!{key} does not read its ordered filing entry.')
            cell = editor[input_order.ENTRIES[key]]
        raw[key] = '=' + cell.formula if cell.formula is not None else cell.value
    return read_selected_filing_identity(raw, cached)


def check_context(identity: FilingRiskIdentity, live: object, stored: object) -> None:
    """Require the active scenario and selected California policy in both context copies."""
    prefix = f'{state_catalog.NATIVE_CONTEXT}n{identity.selected}.00000000000000E+00|'
    tail = '|' + identity.state_catalog_context_suffix('CA')
    if not isinstance(live, str) or not live.startswith(prefix) or not live.endswith(tail):
        raise ValueError('The live context does not match the selected filing identity.')
    if stored != live:
        raise ValueError('The stored market context differs from the current filing context.')


def inspect(path: Path) -> tuple[FilingRiskIdentity, str]:
    """Read the saved report, using both formulas and caches without recalculation."""
    with Workbook(path) as book:
        inputs, tables, risk = (book[name] for name in ('Inputs', 'Tax_Tables', 'Risk_Data'))
        if risk['Z2'].value != state_catalog.NATIVE_SCHEMA or risk['Z2'].formula is not None:
            raise ValueError('Expected the catalog engine schema.')
        for address, expected in [('B266', state_catalog.WORKBOOK_SCHEMA), ('B267', CALIFORNIA_POLICY.version),
                                  ('B268', state_filing.FILING_SCHEMA), *state_catalog.MARKERS]:
            if tables[address].value != expected:
                raise ValueError(f'Tax_Tables!{address} differs from the filing catalog.')
        if inputs['B136'].value != 'CA' or inputs['B142'].value != 'OK':
            raise ValueError('Invalid state selection or Medicare return history.')
        identity = selected(inputs, book[input_order.SHEET] if input_order.SHEET in book.parts else None)
        sheet, address = trial.CONTEXT.replace('$', '').split('!')
        live = book[sheet][address]
        if live.formula is None or not isinstance(live.value, str):
            raise ValueError('Missing calculated market identity.')
        check_context(identity, live.value, risk['Z8'].value)
        if (book['Engine_State']['B2'].value, risk['Z1'].value, risk['Z6'].value) != ('current', 'current', 'complete'):
            raise ValueError('Expected a fully priced current plan and market batch.')
        outcomes = book[trial.SHEET]
        codes = (1, 1001, *range(2001, 2014), *range(2101, 2114), *range(2201, 2208))
        for row, code in enumerate(codes, trial.FIRST):
            if (outcomes[f'A{row}'].value != code or outcomes[f'C{row}'].value != 1 or
                    outcomes[f'B{row}'].value != live.value or outcomes[f'{trial.SIGNATURE}{row}'].value != live.value):
                raise ValueError(f'Wrong filing identity or incomplete market result for trial {code}.')
            if code == 2204 and outcomes[f'AG{row}'].value != 105:
                raise ValueError('The longevity trial must run through age 105.')
        return identity, live.value


def stale_cache(path: Path, target: Path, sheet: str, address: str, wrong_value: str) -> None:
    """Change a saved formula result while keeping its formula and input values."""
    with ZipFile(path) as original, ZipFile(target, 'x') as changed:
        target_part = sheet_parts(original)[sheet]
        for member in original.infolist():
            data = original.read(member)
            if member.filename == target_part:
                xml = etree.fromstring(data, parser=etree.XMLParser(huge_tree=True, resolve_entities=False))
                cell = xml.find(f".//{q('c')}[@r='{address}']")
                assert cell is not None and cell.find(q('f')) is not None
                saved = cell.find(q('v'))
                assert saved is not None
                saved.text = wrong_value
                cell.set('t', 'str')
                data = etree.tostring(xml, encoding='UTF-8', xml_declaration=True)
            changed.writestr(member, data)


def reject(action: Callable[[], object], expected: str) -> None:
    """Require the specific reason an invalid or publishing action was refused."""
    try:
        action()
    except ValueError as error:
        if expected not in str(error):
            raise AssertionError(f'Unexpected refusal. Expected {expected!r}, found {error!s}') from error
    else:
        raise AssertionError(f'Expected refusal containing {expected!r}')


def refused(source: Path, destination: Path, office: str, reason: str) -> None:
    """No partial example may survive a refusal before or during market pricing."""
    reject(lambda: refresh(source, destination, soffice=office, timeout=600), reason)
    if destination.exists():
        raise AssertionError('A refused plan published a workbook.')


def verify_batch_history(draft: Path, root: Path, office: str) -> None:
    """A one-year plan needs no opening return until its market paths extend past age 63."""
    blocked = entered(draft, root, 'longevity-blocked')
    with Workbook(blocked) as book:
        layout = input_order.layout_of(book)
        values = {}
        for row in (8, 10, 53, 101, 104, 105, 137, 141):
            sheet, key = input_order.literal_location(f'D{row}', **layout)
            values[row] = book[sheet][key].value
        values[8] = input_order.age_or_birth_year(values[8], 2026)  # Plan Inputs holds the birth year.
    if values[53] != 63 or values[141] is not None:
        raise AssertionError('Expected a short plan with no opening return year.')
    if (any(irmaa_history.covered_beneficiaries(values, 2, end_age=63))
            or irmaa_history.covered_beneficiaries(values, 2, end_age=105) != (1, 0)):
        raise AssertionError('The opening-year return must be needed only at the extended horizon.')
    refused(blocked, root / 'blocked.xlsx', office, 'Plan Inputs!D51: Enter the matching tax year for the opening-year return')
    complete = root / 'complete.xlsx'
    refresh(entered(draft, root, 'longevity-ready'), complete, soffice=office, timeout=600)
    identity, _ = inspect(complete)
    with Workbook(complete) as book:
        if book['Engine_State']['B10'].value != 63 or identity.opening_year != 2026:
            raise AssertionError('The short plan and long trial must use the same dated return.')


def verify(draft: Path, root: Path, office: str) -> None:
    """Exercise filing edits, stale caches and publication on the engine workbook."""
    observed = {}
    for name in ('known', 'active-edit', 'inactive-edit', 'blank'):
        saved = root / f'{name}-saved.xlsx'
        refresh(entered(draft, root, name), saved, soffice=office, timeout=600)
        observed[name] = inspect(saved)
    identity, record = observed['known']
    if identity.values != ('Single', 'MFJ', 'Single', 2025, 2026) or observed['inactive-edit'] != observed['known']:
        raise AssertionError('An inactive return must not change the selected household or market context.')
    changed, changed_record = observed['active-edit']
    if (changed.values != ('Single', 'MFJ', 'MFJ', 2025, 2026)
            or changed_record != record.removesuffix(identity.state_catalog_context_suffix('CA'))
            + changed.state_catalog_context_suffix('CA')):
        raise AssertionError('The active return edit must change precisely the selected filing tail.')
    if observed['blank'][0].values != ('Single', None, None, None, None):
        raise AssertionError('Dormant returns must retain blank facts.')

    known = root / 'known-saved.xlsx'
    corrupt_inputs, corrupt_context = root / 'stale-inputs.xlsx', root / 'stale-context.xlsx'
    stale_cache(known, corrupt_inputs, 'Inputs', 'B139', 'MFJ')
    reject(lambda: inspect(corrupt_inputs), 'Inputs!B139 saved filing')
    sheet, address = trial.CONTEXT.replace('$', '').split('!')
    stale_cache(known, corrupt_context, sheet, address, changed_record)
    reject(lambda: inspect(corrupt_context), 'does not match the selected filing')

    obsolete = root / 'unsupported.xlsx'
    write_values(known, obsolete, {'Risk_Data': {'Z2': FILING_NATIVE_SCHEMA}})
    refused(obsolete, root / 'unsupported-output.xlsx', office, 'native workbook layout')
    verify_batch_history(draft, root, office)
    print('PASS filing identity, inactive and active edits, blank returns, stale caches and longevity coverage.')


def main() -> None:
    """Use the fresh product build or the supplied engine workbook in disposable paths."""
    parser = ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path, nargs='?')
    parser.add_argument('--work-dir', type=Path)
    parser.add_argument('--soffice', default=os.environ.get('SOFFICE_BIN') or which('soffice'))
    args = parser.parse_args()
    if args.soffice is None:
        parser.error('LibreOffice Calc is required.')
    with TemporaryDirectory() as directory:
        root = Path(directory) if args.work_dir is None else args.work_dir.resolve()
        if args.work_dir is not None:
            root.mkdir()
        verify(args.workbook or fresh_risk_workbook(), root, args.soffice)


if __name__ == '__main__':
    main()
