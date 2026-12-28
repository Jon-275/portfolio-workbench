"""Check staged Excel workbooks before a repository commit."""

from __future__ import annotations

import argparse
from datetime import datetime
from hashlib import sha256
import json
from pathlib import Path, PurePosixPath
from posixpath import normpath
import subprocess
import sys
from tempfile import TemporaryDirectory
from xml.etree import ElementTree
from zipfile import BadZipFile, ZipFile

import input_order
from release_workbook import APPROVED_WORKBOOKS, EngineReleaseReceipt, approved_workbook_receipt
from workbook_privacy import audit_fixture, audit_package


ROOT = Path(__file__).resolve().parents[1]
RELEASE = 'workbook/portfolioworkbench-model.xlsm'
TEMPLATE = 'workbook/build-template.xlsx'
TEMPLATE_SHA256 = 'fdf966bd8556733b946ce6c1ee36b812c8a1b1abe901c17fc94bb76b90e45221'
SPREADSHEET_EXTENSIONS = {'.xlsx', '.xls', '.xlsb', '.xlsm', '.xltx', '.xltm', '.xlam', '.ods'}
sys.path.insert(0, str(ROOT / 'tests'))

from model_acceptance import check_release_package
from xlsx_read import REL, Sheet, Workbook, col_letter, q, sheet_parts


def git(*args):
    return subprocess.check_output(['git', *args], cwd=ROOT)


def risk_snapshot_digest(workbook):
    """Fingerprint the saved report, every trial and the three full funding paths."""
    digest = sha256()
    for name in ('Risk_Data', 'Risk_Trials', 'Funding_Path_Data'):
        digest.update(name.encode('ascii') + b'\0')
        for number, row in sorted(workbook[name].rows.items()):
            for column, cell in sorted(row.items()):
                if name != 'Risk_Data' and (number < 8 or cell.formula is not None):
                    continue
                record = [number, column, cell.data_type, cell.formula, cell.value]
                digest.update(json.dumps(record, separators=(',', ':'), allow_nan=False).encode('utf-8'))
                digest.update(b'\n')
    return digest.hexdigest()


def check_native_package(path):
    """Verify the file type, VBA relationship and the two on-demand Summary actions."""
    with ZipFile(path) as archive:
        types = ElementTree.fromstring(archive.read('[Content_Types].xml'))
        main = types.find("{*}Override[@PartName='/xl/workbook.xml']")
        if main is None or main.get('ContentType') != 'application/vnd.ms-excel.sheet.macroEnabled.main+xml':
            raise ValueError('The shared workbook must use the macro-enabled Excel file format.')
        rels = ElementTree.fromstring(archive.read('xl/_rels/workbook.xml.rels'))
        projects = [item for item in rels if item.get('Type') == 'http://schemas.microsoft.com/office/2006/relationships/vbaProject']
        if len(projects) != 1 or projects[0].get('Target') != 'vbaProject.bin' or 'xl/vbaProject.bin' not in archive.namelist():
            raise ValueError('The workbook is missing its embedded VBA project.')
        summary = PurePosixPath(sheet_parts(archive)['Summary'])
        sheet = ElementTree.fromstring(archive.read(str(summary)))
        drawing_ref = sheet.find(q('drawing'))
        if drawing_ref is None:
            raise ValueError('Summary is missing its button drawing.')
        identifier = drawing_ref.get(f'{{{REL}}}id')
        rel_part = summary.parent / '_rels' / (summary.name + '.rels')
        sheet_rels = ElementTree.fromstring(archive.read(str(rel_part)))
        targets = [rel.get('Target') for rel in sheet_rels if rel.get('Id') == identifier
                   and rel.get('Type') == REL + '/drawing' and rel.get('TargetMode', 'Internal') == 'Internal']
        if len(targets) != 1 or not targets[0]:
            raise ValueError('Summary must link to one local button drawing.')
        drawing_part = normpath(str(summary.parent / targets[0])).lstrip('/')
        drawing = ElementTree.fromstring(archive.read(drawing_part))
        actions = []
        for shape in drawing.findall('.//{*}sp'):
            if shape.get('macro'):
                label = ''.join(node.text or '' for node in shape.findall('{*}txBody//{*}t'))
                properties = shape.find('{*}nvSpPr/{*}cNvPr')
                if properties is None or properties.get('hidden') in ('1', 'true'):
                    raise ValueError('Summary must show both market risk buttons.')
                actions.append((label, shape.get('macro')))
        expected = [('Cancel', '[0]!CancelMarketRisk'), ('Run market risk', '[0]!RunMarketRisk')]
        if sorted(actions) != expected:
            raise ValueError('Each market risk button on Summary must call the macro named by its label.')


def _audit_california_candidate(workbook: Workbook) -> None:
    """Require complete, literal policy identity and a matching saved v2 run."""
    from state_policy import (
        CALIFORNIA_POLICY, WORKBOOK_CA_POLICY_VERSION_CELL, WORKBOOK_JURISDICTION_LABEL,
        WORKBOOK_JURISDICTION_NOTE, WORKBOOK_JURISDICTION_ROW, WORKBOOK_STATE_POLICY_NATIVE_CONTEXT,
        WORKBOOK_STATE_POLICY_NATIVE_SCHEMA, WORKBOOK_STATE_POLICY_NATIVE_SUFFIX,
        WORKBOOK_STATE_POLICY_SCHEMA, WORKBOOK_STATE_POLICY_SCHEMA_CELL, WORKBOOK_STATE_POLICY_TABLE_LABELS,
        WORKBOOK_STATE_POLICY_SELECTION, WORKBOOK_STATE_POLICY_SELECTOR_FORMULA,
    )

    row, policy = WORKBOOK_JURISDICTION_ROW, CALIFORNIA_POLICY
    inputs, tables, results = (workbook[name] for name in ('Inputs', 'Tax_Tables', 'Risk_Data'))
    literals = (
        (inputs, f'A{row}', WORKBOOK_JURISDICTION_LABEL),
        (inputs, f'G{row}', WORKBOOK_JURISDICTION_NOTE),
        *((inputs, f'{col}{row}', policy.jurisdiction) for col in 'DEF'),
        (tables, 'B219', 1),
        *((tables, address, label) for address, label in WORKBOOK_STATE_POLICY_TABLE_LABELS),
        (tables, WORKBOOK_STATE_POLICY_SCHEMA_CELL, WORKBOOK_STATE_POLICY_SCHEMA),
        (tables, WORKBOOK_CA_POLICY_VERSION_CELL, policy.version),
        (results, 'Z2', WORKBOOK_STATE_POLICY_NATIVE_SCHEMA),
    )
    for sheet, address, expected in literals:
        cell = sheet[address]
        if cell.formula is not None or isinstance(cell.value, bool) or cell.value != expected:
            raise ValueError(f'{sheet.title}!{address} differs from the California candidate policy markers.')
    policy_rows = ((inputs, row, {f'{column}{row}' for column in 'ABDEFG'}),
                   *((tables, int(address[1:]), {address, 'B' + address[1:]})
                     for address, _ in WORKBOOK_STATE_POLICY_TABLE_LABELS))
    for sheet, number, allowed in policy_rows:
        if any(cell.coordinate not in allowed for cell in sheet.rows.get(number, {}).values()):
            raise ValueError(f'{sheet.title} row {number} contains unexpected state policy data.')

    selector, gate = inputs[f'B{row}'], inputs['B129']
    if (selector.value != policy.jurisdiction or selector.formula != WORKBOOK_STATE_POLICY_SELECTOR_FORMULA
            or gate.value != 'OK' or not gate.formula
            or f'EXACT($B${row},"{policy.jurisdiction}")' not in gate.formula
            or f'EXACT({WORKBOOK_STATE_POLICY_SELECTION},"{policy.jurisdiction}")' not in gate.formula
            or not inputs['B7'].formula or inputs['B7'].value != inputs['D7'].value):
        raise ValueError('The California candidate state selection does not match the saved policy.')

    prefix, suffix = WORKBOOK_STATE_POLICY_NATIVE_CONTEXT, WORKBOOK_STATE_POLICY_NATIVE_SUFFIX
    current = workbook['Market_Paths']['BB3']
    saved = results['Z8']
    record = saved.value
    if (not isinstance(record, str) or not record.startswith(prefix) or not record.endswith(suffix)
            or not len(prefix) + len(suffix) < len(record) <= 32767 or saved.formula is not None
            or current.value != record
            or not current.formula or not current.formula.startswith(f'"{prefix}"&')):
        raise ValueError('The California candidate has a different saved and live policy assumption record.')

    coverage = (f'Opening year {inputs["B130"].value} • State tax {policy.jurisdiction} • {policy.version}'
                f' • Published tables ({policy.published_income_year} income / {policy.published_sdi_year} SDI)')
    for name, address, expected in (
        ('Summary', 'B7', coverage), ('Annual Detail', 'B3', coverage + f' • Scenario: {inputs["B7"].value}'),
        ('Risk Results', 'B9', coverage),
    ):
        caption = workbook[name][address]
        if not caption.formula or caption.value != expected:
            raise ValueError(f'{name}!{address} is missing the California candidate policy caption.')

    stamp = results['Z7']
    if (stamp.formula is not None or type(stamp.value) not in (int, float)
            or not 0 < stamp.value < 2958466):
        raise ValueError('The California candidate needs a saved run date.')
    calendar = [inputs[address] for address in ('D8', 'D53', 'B130')]
    if any(cell.formula is not None or cell.data_type != 'n' or type(cell.value) is not int for cell in calendar):
        raise ValueError('The California candidate needs literal whole ages and an opening year.')
    opening_age, ending_age, opening_year = (cell.value for cell in calendar)
    _audit_saved_batch(workbook, record, opening_age, ending_age, opening_year)


def _audit_multi_state_candidate(workbook: Workbook, *, state_filing_candidate: bool = False,
                                 state_catalog_candidate: bool = False) -> None:
    """Require the fictional state and household selection for the specified runner.

    This audit reads the tax check ``Inputs!B129`` by its own text. An engine build splits that formula
    into helper cells (``formula_split``), so the text it looks for is not in the cell there. No engine
    build reaches this audit: ``audit_candidate_file`` refuses engine parts first, and
    ``audit_sample_workbook`` stops at the release package checks, which an engine build does not pass
    (``test_cutover_phase_6`` holds both). An audit of an engine build must read the check whole
    (``engine_candidate.whole_formula``).
    """
    import state_catalog
    import state_filing
    from state_policy import (
        CALIFORNIA_POLICY, FLORIDA_POLICY, TEXAS_POLICY, MULTI_STATE_NATIVE_CONTEXT, MULTI_STATE_NATIVE_SCHEMA,
        MULTI_STATE_WORKBOOK_SCHEMA, WORKBOOK_CA_POLICY_VERSION_CELL, WORKBOOK_FLORIDA_POLICY_VERSION_CELL,
        WORKBOOK_FLORIDA_POLICY_VERSION_LABEL, WORKBOOK_JURISDICTION_LABEL, WORKBOOK_JURISDICTION_ROW,
        WORKBOOK_STATE_POLICY_SCHEMA_CELL, WORKBOOK_STATE_POLICY_SELECTOR_FORMULA, WORKBOOK_STATE_POLICY_TABLE_LABELS,
        STATE_TABLE_COLUMNS, STATE_TABLE_HEADER_ROW, state_table_admission_note,
    )

    inputs, tables, results = (workbook[name] for name in ('Inputs', 'Tax_Tables', 'Risk_Data'))
    layout = input_order.layout_of(workbook)

    def entry(address: str):
        """Read a raw assumption at its approved location."""
        sheet, address = input_order.literal_location(address, **layout)
        return workbook[sheet][address]

    row = WORKBOOK_JURISDICTION_ROW
    florida_row = int(WORKBOOK_FLORIDA_POLICY_VERSION_CELL[1:])
    with_filing = state_filing_candidate or state_catalog_candidate
    policy = TEXAS_POLICY if state_catalog_candidate else FLORIDA_POLICY
    jurisdiction = policy.jurisdiction
    state_name = 'Texas' if state_catalog_candidate else 'Florida'
    workbook_schema, native_schema = MULTI_STATE_WORKBOOK_SCHEMA, MULTI_STATE_NATIVE_SCHEMA
    native_context = MULTI_STATE_NATIVE_CONTEXT
    note = 'Use CA for California or FL for Florida. The household must live there all year.'
    if state_catalog_candidate:
        workbook_schema, native_schema = state_catalog.WORKBOOK_SCHEMA, state_catalog.NATIVE_SCHEMA
        native_context = state_catalog.NATIVE_CONTEXT
        note = state_table_admission_note()
    elif state_filing_candidate:
        native_schema, native_context = state_filing.NATIVE_SCHEMA, state_filing.NATIVE_CONTEXT
    literals = (
        (inputs, f'A{row}', WORKBOOK_JURISDICTION_LABEL),
        (inputs, f'G{row}', note),
        *((inputs, f'{column}{row}', state) for column, state in zip('DEF', (jurisdiction, 'CA', 'CA'), strict=True)),
        (tables, 'B219', 1),
        *((tables, address, label) for address, label in WORKBOOK_STATE_POLICY_TABLE_LABELS),
        (tables, WORKBOOK_STATE_POLICY_SCHEMA_CELL, workbook_schema),
        (tables, WORKBOOK_CA_POLICY_VERSION_CELL, CALIFORNIA_POLICY.version),
        (tables, f'A{florida_row}', WORKBOOK_FLORIDA_POLICY_VERSION_LABEL),
        (tables, WORKBOOK_FLORIDA_POLICY_VERSION_CELL, FLORIDA_POLICY.version),
        (results, 'Z2', native_schema),
    )
    if with_filing:
        literals += (
            (inputs, 'A137', state_filing.PROFILE_LABEL),
            *((inputs, f'{column}137', profile) for column, profile in zip('DEF', ('Single', 'Joint', 'Joint'), strict=True)),
            (tables, 'A268', 'Household filing workbook schema'),
            (tables, 'B268', state_filing.FILING_SCHEMA),
        )
    if state_catalog_candidate:
        literals += tuple((tables, address, value) for address, value in state_catalog.MARKERS)
    for sheet, address, expected in literals:
        cell = entry(address) if sheet is inputs else sheet[address]
        if cell.formula is not None or isinstance(cell.value, bool) or cell.value != expected:
            raise ValueError(f'{sheet.title}!{address} differs from the {state_name} candidate policy markers.')
    policy_rows = ((inputs, row, 'ABDEFG'), (tables, 266, 'AB'), (tables, 267, 'AB'),
                   (tables, 268, 'AB' if with_filing else ''), (tables, florida_row, 'AB'))
    if state_catalog_candidate:
        policy_rows += tuple((tables, number, 'AB' if number <= 272 else '') for number in range(270, 275))
    for sheet, number, columns in policy_rows:
        allowed = {f'{column}{number}' for column in columns}
        if any(cell.coordinate not in allowed for cell in sheet.rows.get(number, {}).values()):
            raise ValueError(f'{sheet.title} row {number} contains unexpected state policy data.')

    selector, gate, loss = inputs[f'B{row}'], inputs['B129'], inputs['B128']
    admitted = f'EXACT($B${row},"{jurisdiction}")'
    if state_catalog_candidate:
        # The catalog admits the states the shared state tax table's header lists.
        first, last = STATE_TABLE_COLUMNS[state_catalog.POLICIES[0].jurisdiction], STATE_TABLE_COLUMNS[
            state_catalog.POLICIES[-1].jurisdiction]
        header = f'Tax_Tables!${first}${STATE_TABLE_HEADER_ROW}:${last}${STATE_TABLE_HEADER_ROW}'
        admitted = f'SUMPRODUCT(--EXACT($B${row},{header}))=1'
    if (selector.value != jurisdiction or selector.formula != WORKBOOK_STATE_POLICY_SELECTOR_FORMULA
            or gate.value != 'OK' or not gate.formula
            or admitted not in gate.formula
            or loss.formula != f'IF(EXACT(Inputs!$B${row},"CA"),INDEX($D128:$F128,1,$B$4),0)'
            or type(loss.value) not in (int, float) or loss.value != 0
            or not inputs['B7'].formula or inputs['B7'].value != inputs['D7'].value):
        raise ValueError(f'The {state_name} candidate state selection does not match the saved policy.')

    prefix = f'{native_context}n1.00000000000000E+00|'
    registry = (state_catalog.CONTEXT_VALUES if state_catalog_candidate
                else (CALIFORNIA_POLICY.version, FLORIDA_POLICY.version))
    suffix = f'|t{jurisdiction}|t{workbook_schema}|' + ''.join(
        f't{value}|' if isinstance(value, str) else f'n{value:.14E}|' for value in registry
    )
    if with_filing:
        if (inputs['B137'].value != 'Single' or inputs['B137'].formula != 'INDEX($D$137:$F$137,1,$B$4)'
                or inputs['B142'].value != 'OK' or workbook['Projection']['CH5'].value != 'Single'
                or any(inputs[f'{column}{number}'].value not in (None, '')
                       for column in 'DEF' for number in (138, 139, 140, 141))):
            raise ValueError('The combined fixture needs a Single opening household and blank dormant return history.')
        suffix = f'|tSingle|b|b|b|b|t{state_filing.FILING_SCHEMA}' + suffix
    market, saved = workbook['Market_Paths'], results['Z8']
    current, admission = market['BB3'], market['AL3']
    # The release ships with no stored run (R1), so its live record is checked on its own.
    record = current.value if state_catalog_candidate else saved.value
    if (not isinstance(record, str) or not record.startswith(prefix) or not record.endswith(suffix)
            or not len(prefix) + len(suffix) < len(record) <= 32767 or saved.formula is not None
            or current.value != record or not current.formula
            or not current.formula.startswith(f'"{native_context}"&')
            or admission.value != 'OK' or not admission.formula
            or (state_catalog_candidate and admission.formula != state_filing.BATCH_STATUS_FORMULA[1:])):
        raise ValueError(f'The {state_name} candidate has a different saved and live policy assumption record.')

    coverage = (f'Opening year {inputs["B130"].value} • State tax {jurisdiction} • {policy.version}'
                f' • No {state_name} individual income tax')
    captions = (
        ('Summary', 'B7', coverage), ('Annual Detail', 'B3', coverage + f' • Scenario: {inputs["B7"].value}'),
        ('Risk Results', 'B9', coverage),
    )
    if with_filing:
        profile = f'Single • State {jurisdiction} • {policy.version}'
        scenario_name = inputs['B7'].value
        captions = (
            ('Summary', 'B7', coverage),
            ('Summary', 'B5', f'Scenario: {scenario_name} • Opening filing: Single'),
            ('Annual Detail', 'B3', f'Scenario: {scenario_name} • {profile}'),
            ('Risk Results', 'B9', f'Opening year {inputs["B130"].value} • {profile}'),
        )
        if market['AL3'].formula != state_filing.BATCH_STATUS_FORMULA[1:]:
            raise ValueError('The combined fixture is missing its market and return-history gate.')
    for name, address, expected in captions:
        caption = workbook[name][address]
        if state_catalog_candidate and name == 'Risk Results':
            # Risk Results captions only a current run; the release ships with none (R1).
            if not caption.formula or caption.value not in (None, ''):
                raise ValueError(f'{name}!{address} must be blank until market risk is run.')
            continue
        if not caption.formula or caption.value != expected:
            raise ValueError(f'{name}!{address} is missing the {state_name} candidate policy caption.')
    context = workbook['Summary']['B6']
    heading = (f'Retire at age {inputs["D10"].value} • Plan through age {inputs["D53"].value}'
               f' • US federal taxes • {state_name} resident • Prepared ')
    try:
        if not context.formula or not isinstance(context.value, str) or not context.value.startswith(heading):
            raise ValueError
        datetime.strptime(context.value[len(heading):], '%b %d, %Y')
    except ValueError:
        raise ValueError(f'Summary!B6 is missing the {state_name} candidate preparation caption.') from None

    if state_catalog_candidate:
        return
    stamp = results['Z7']
    if (stamp.formula is not None or type(stamp.value) not in (int, float) or not 0 < stamp.value < 2958466
            or any(results[address].formula is not None for address in ('Z6', 'Z10', 'Z11'))):
        raise ValueError(f'The {state_name} candidate needs a saved run date.')
    calendar = [entry(address) for address in ('D8', 'D53', 'B130')]
    if any(cell.formula is not None or cell.data_type != 'n' or type(cell.value) is not int for cell in calendar):
        raise ValueError(f'The {state_name} candidate needs literal whole ages and an opening year.')
    opening_age, ending_age, opening_year = (cell.value for cell in calendar)
    _audit_saved_batch(workbook, record, opening_age, ending_age, opening_year)


NOT_RUN = 'Market risk has not been run. Run market risk to include results.'


def _audit_empty_results(workbook: Workbook, *, engine: bool = False) -> None:
    """Require the release to open with no stored market run and no run stamps (R1)."""
    # Imported here: the tracked check loads the capture layout only when it reads saved results.
    from risk_engine.market_layout import ANNUAL_CAPACITY, FIRST_CAPTURE_ROW

    results = workbook['Risk_Data']
    for row in range(6, 15 if engine else 12):
        cell = results.rows.get(row, {}).get(26)
        if cell is not None and (cell.formula is not None or cell.value not in (None, '')):
            raise ValueError(f'Risk_Data!Z{row} must be empty: the release ships with no stored market run.')
    statuses = {'Z1': 'none', 'Z5': 'incomplete', 'AB3': 0} if engine else {'Z1': 'missing', 'AB3': 0}
    for address, expected in statuses.items():
        if results[address].formula is None or results[address].value != expected:
            raise ValueError(f'Risk_Data!{address} must show that market risk has not been run.')
    for name in ('Risk_Trials', 'Funding_Path_Data'):
        for number, row in workbook[name].rows.items():
            if number >= FIRST_CAPTURE_ROW and any(
                    cell.formula is None and cell.value not in (None, '') for cell in row.values()):
                raise ValueError(f'{name} row {number} holds a stored market path; the release ships empty.')
    if engine:
        view = workbook['Path_Ledger']
        if view['H3'].formula is None or view['H3'].value != 'none':
            raise ValueError('The release must open without a displayed path.')
        for number, row in view.rows.items():
            for column, cell in row.items():
                key = number == 3 and 11 <= column <= 14
                display = 7 <= number < 7 + ANNUAL_CAPACITY - 1 and 1 <= column <= 8
                if (key or display) and (cell.formula is not None or cell.value not in (None, '')):
                    raise ValueError(f'Path_Ledger!{cell.coordinate} holds a saved path.')
    for name, address, expected in (('Summary', 'B31', NOT_RUN), ('Risk Results', 'B3', NOT_RUN),
                                    ('Risk_Data', 'BB2', None), ('Summary', 'K24', None),
                                    ('Risk Results', 'N5', None)):
        cell = workbook[name][address]
        if cell.formula is None or cell.value not in ((None, '') if expected is None else (expected,)):
            raise ValueError(f'{name}!{address} must show that market risk has not been run.')


def _audit_saved_batch(workbook: Workbook, record: str, opening_age: int, ending_age: int, opening_year: int) -> None:
    """Validate all saved fields, their active horizons, and linked closing balances."""
    from risk_engine.market_layout import (
        ANNUAL_CAPACITY, FIRST_CAPTURE_ROW, FUNDING_ANNUAL_FIRST, FUNDING_CLOSING_OFFSET,
        FUNDING_RECORD_COLUMN, FUNDING_YEAR_WIDTH, TRIAL_ANNUAL_FIRST, TRIAL_RECORD_COLUMN,
    )

    trials = workbook['Risk_Trials']
    codes = (*range(1, 2001), *range(2001, 2014), *range(2101, 2114), *range(2201, 2208))
    trial_label = 'native trial'
    for row, identifier in enumerate(codes, FIRST_CAPTURE_ROW):
        _audit_capture(trials, row, record, range(identifier, identifier + 1), TRIAL_RECORD_COLUMN, trial_label)
        # These three stress cases may extend the base horizon; other cases use it.
        end = max(ending_age, {2203: 100, 2204: 105, 2205: 105}.get(identifier, 0))
        years = end - opening_age + 1
        if _capture_number(trials, row, 33, trial_label) != end or not 2 <= years <= ANNUAL_CAPACITY:
            raise _capture_error(trials, row, 33, trial_label)
        paid = _capture_number(trials, row, 4, trial_label)
        if paid not in (0, 1):
            raise _capture_error(trials, row, 4, trial_label)
        for column in (6, 7, 8, 9, 10, 28, 29, 30, 31):
            _capture_number(trials, row, column, trial_label)
        cells = trials.rows[row]
        cuts, refresh_date, ending_price = (cells[number].value for number in (9, 28, 31))
        if not 0 <= cuts < years or cuts != int(cuts):
            raise _capture_error(trials, row, 9, trial_label)
        if not 0 < refresh_date < 2958466 or refresh_date != int(refresh_date):
            raise _capture_error(trials, row, 28, trial_label)
        if ending_price <= 0:
            raise _capture_error(trials, row, 31, trial_label)
        gap_fields = (5, *range(11, 28), 32)
        if paid:
            _require_capture_blanks(trials, row, gap_fields, trial_label)
        else:
            for column in gap_fields:
                _capture_number(trials, row, column, trial_label)
            age = cells[5].value
            if not opening_age < age <= end or age != int(age):
                raise _capture_error(trials, row, 5, trial_label)
            if cells[11].value != opening_year + age - opening_age:
                raise _capture_error(trials, row, 11, trial_label)
            if cells[12].value <= 0:
                raise _capture_error(trials, row, 12, trial_label)
        for start, closing in ((TRIAL_ANNUAL_FIRST, 7), (TRIAL_ANNUAL_FIRST + ANNUAL_CAPACITY, 8)):
            for column in range(start, start + years):
                _capture_number(trials, row, column, trial_label)
            _require_capture_blanks(trials, row, range(start + years, start + ANNUAL_CAPACITY), trial_label)
            if cells[closing].value != cells[start + years - 1].value:
                raise _capture_error(trials, row, closing, trial_label)

    ranked = workbook['Funding_Path_Data']
    path_label = 'ranked funding path'
    years = ending_age - opening_age + 1
    for row in range(FIRST_CAPTURE_ROW, FIRST_CAPTURE_ROW + 3):
        identifier = _audit_capture(ranked, row, record, range(1, 1001), FUNDING_RECORD_COLUMN, path_label)
        trial_row = trials.rows[FIRST_CAPTURE_ROW + identifier - 1]
        for elapsed in range(years):
            start = FUNDING_ANNUAL_FIRST + elapsed * FUNDING_YEAR_WIDTH
            for column in range(start, start + FUNDING_YEAR_WIDTH):
                _capture_number(ranked, row, column, path_label)
            cells = ranked.rows[row]
            closing = start + FUNDING_CLOSING_OFFSET
            nominal = TRIAL_ANNUAL_FIRST + ANNUAL_CAPACITY + elapsed
            for column, expected in ((start, opening_year + elapsed), (start + 1, opening_age + elapsed),
                                     (closing, trial_row[nominal].value)):
                if cells[column].value != expected:
                    raise _capture_error(ranked, row, column, path_label)
            if cells[start + 2].value <= 0:
                raise _capture_error(ranked, row, start + 2, path_label)
        remaining = FUNDING_ANNUAL_FIRST + years * FUNDING_YEAR_WIDTH
        _require_capture_blanks(ranked, row, range(remaining, FUNDING_RECORD_COLUMN), path_label)


def _capture_error(sheet: Sheet, row: int, column: int, label: str) -> ValueError:
    """Identify a malformed capture without exposing its value."""
    return ValueError(f'{sheet.title}!{col_letter(column)}{row} differs from the saved {label}.')


def _capture_number(sheet: Sheet, row: int, column: int, label: str) -> int | float:
    """Read one finite literal number from the stored batch."""
    cell = sheet.rows.get(row, {}).get(column)
    if (cell is None or cell.formula is not None or cell.data_type != 'n'
            or type(cell.value) not in (int, float) or not -sys.float_info.max <= cell.value <= sys.float_info.max):
        raise _capture_error(sheet, row, column, label)
    return cell.value


def _require_capture_blanks(sheet: Sheet, row: int, columns: tuple[int, ...] | range, label: str) -> None:
    """Allow unused output cells to be omitted or saved as literal empty text."""
    cells = sheet.rows[row]
    for column in columns:
        cell = cells.get(column)
        if cell is not None and (cell.formula is not None or cell.value not in (None, '')):
            raise _capture_error(sheet, row, column, label)


def _audit_capture(sheet: Sheet, row: int, record: str, identifiers: range, last: int, label: str) -> int:
    """Confirm a row identifier, validity flag, and opening and closing assumption records."""
    code = _capture_number(sheet, row, 1, label)
    if code not in identifiers:
        raise _capture_error(sheet, row, 1, label)
    if _capture_number(sheet, row, 3, label) != 1:
        raise _capture_error(sheet, row, 3, label)
    for column in (2, last):
        cell = sheet.rows[row].get(column)
        if cell is None or cell.formula is not None or cell.data_type not in ('s', 'inlineStr', 'str') or cell.value != record:
            raise _capture_error(sheet, row, column, label)
    return int(code)


ENGINE_PREFIX = 'Engine'
ENGINE_SHEET = 'Engine_State'
# Sheets of the formula model the engine workbook must not hold: the base funding search, the conversion
# search (cutover unit K9-5) and the nine sheets of the trial model (cutover unit K9-4). The last is the view of the three saved
# paths, which the tab cleanup of v1.8.0 removed.
RETIRED_IN_CANDIDATE = ('Funding_Calc', 'Targeting_Calc', 'Market_Paths', 'Random_Numbers', 'Trial_Inputs', 'Trial_Cash_Flow',
                        'Trial_Projection', 'Trial_Roth_Access', 'Trial_Healthcare', 'Trial_Checks', 'Trial_Funding_Calc',
                        'Funding_Paths')
ENGINE_ACTIONS = [('Calculate plan', '[0]!CalculatePlan'), ('Cancel', '[0]!CancelCalculate'),
                  ('Run market risk', '[0]!CalculateMarket'), ('View path', '[0]!ViewPath')]


def engine_parts(path: Path) -> list[str]:
    """Name every engine sheet and engine VBA module stream a workbook holds.

    Sheets are read from the workbook part; modules from the project's storage directory,
    where each stream name is UTF-16 text (the engine modules all start with ``Engine``).
    """
    found: list[str] = []
    with ZipFile(path) as archive:
        for name in sheet_parts(archive):
            if name.startswith(ENGINE_PREFIX):
                found.append(f'sheet {name}')
        if 'xl/vbaProject.bin' in archive.namelist():
            project = archive.read('xl/vbaProject.bin')
            marker = ENGINE_PREFIX.encode('utf-16-le')
            start = project.find(marker)
            while start >= 0:
                end = project.find(b'\0\0', start)
                text = project[start:end + (end - start) % 2].decode('utf-16-le', errors='replace')
                found.append(f'module {text}')
                start = project.find(marker, end)
    return sorted(set(found))


def refuse_engine_parts(path: Path) -> None:
    """Refuse a tracked or release workbook that carries an engine sheet or module (design K-6, 2.4)."""
    if found := engine_parts(path):
        raise ValueError(f'Only the engine candidate may carry engine parts: {", ".join(found)}.')


def summary_actions(path: Path) -> list[tuple[str, str]]:
    """The label and macro of each button on Summary's drawing."""
    with ZipFile(path) as archive:
        summary = PurePosixPath(sheet_parts(archive)['Summary'])
        sheet = ElementTree.fromstring(archive.read(str(summary)))
        drawing_ref = sheet.find(q('drawing'))
        if drawing_ref is None:
            raise ValueError('Summary is missing its button drawing.')
        identifier = drawing_ref.get(f'{{{REL}}}id')
        sheet_rels = ElementTree.fromstring(archive.read(str(summary.parent / '_rels' / (summary.name + '.rels'))))
        targets = [rel.get('Target') for rel in sheet_rels if rel.get('Id') == identifier
                   and rel.get('Type') == REL + '/drawing' and rel.get('TargetMode', 'Internal') == 'Internal']
        if len(targets) != 1 or not targets[0]:
            raise ValueError('Summary must link to one local button drawing.')
        part = normpath(str(summary.parent / targets[0])).lstrip('/')
        actions = []
        for name in archive.namelist():
            if not name.startswith('xl/drawings/') or not name.endswith('.xml'):
                continue
            drawing = ElementTree.fromstring(archive.read(name))
            for shape in drawing.iter():
                if not shape.get('macro'):
                    continue
                properties = shape.find('{*}nvSpPr/{*}cNvPr')
                label = ''.join(node.text or '' for node in shape.findall('{*}txBody//{*}t'))
                if (name != part or shape not in drawing.findall('{*}oneCellAnchor/{*}sp')
                        or properties is None or properties.get('hidden') in ('1', 'true')
                        or properties.get('name') != label or not label):
                    raise ValueError('Expected a visible, labeled action on Summary.')
                actions.append((label, shape.get('macro')))
        return sorted(actions)


def audit_state_selection(workbook: Workbook) -> None:
    """Refuse a build whose active state would show a bad scenario selector as a blank state.

    A build holds the selection bare, so a selector that is not 1, 2 or 3 shows as the error it is. The
    published v1.7.0 workbook wrapped the selection in IFERROR (cutover unit K9-7).
    """
    from state_policy import WORKBOOK_JURISDICTION_ROW, WORKBOOK_STATE_POLICY_SELECTOR_FORMULA

    address = f'B{WORKBOOK_JURISDICTION_ROW}'
    if workbook['Inputs'][address].formula != WORKBOOK_STATE_POLICY_SELECTOR_FORMULA:
        raise ValueError(f'Inputs!{address} must hold the active state selection, without IFERROR around it.')


def audit_engine_candidate(path: Path, *, shipped: bool = False) -> int:
    """Audit a built engine candidate: its file type, sheets, buttons, state selection and privacy; print its digest.

    The VBA modules are checked against their sources when ``package_macro.package_engine_candidate``
    packages them (that check needs the VBA reader, which this stdlib-only audit does not load).
    The candidate must live outside the repository or under its ignored ``scratch/`` cache.
    """
    try:
        resolved = path.resolve()
        if resolved.is_relative_to(ROOT) and not resolved.is_relative_to(ROOT / 'scratch'):
            raise ValueError('Keep the engine candidate under the ignored scratch/ cache.')
        with ZipFile(path) as archive:
            types = ElementTree.fromstring(archive.read('[Content_Types].xml'))
            main = types.find("{*}Override[@PartName='/xl/workbook.xml']")
            if main is None or main.get('ContentType') != 'application/vnd.ms-excel.sheet.macroEnabled.main+xml':
                raise ValueError('The engine candidate must use the macro-enabled Excel file format.')
            if 'xl/vbaProject.bin' not in archive.namelist():
                raise ValueError('The engine candidate is missing its VBA project.')
            sheets = list(sheet_parts(archive))
        if ENGINE_SHEET not in sheets or set(RETIRED_IN_CANDIDATE) & set(sheets):
            raise ValueError(f'The engine candidate must add {ENGINE_SHEET} and drop {", ".join(RETIRED_IN_CANDIDATE)}.')
        if summary_actions(path) != ENGINE_ACTIONS:
            raise ValueError('Summary must show exactly the four labeled engine actions.')
        modules = [item for item in engine_parts(path) if item.startswith('module ')]
        if not modules or any('MarketRiskRunner' in item for item in modules):
            raise ValueError('The engine candidate must carry the engine modules and no market runner.')
        audit_package(path)
        with Workbook(path) as workbook:
            audit_state_selection(workbook)
            if shipped:
                _audit_empty_results(workbook, engine=True)
        digest = sha256(path.read_bytes()).hexdigest()
    except (AssertionError, BadZipFile, ElementTree.ParseError, IndexError, KeyError, OSError, ValueError) as exc:
        print(f'The engine candidate failed its audit: {exc}', file=sys.stderr)
        return 1
    print(f'ENGINE_CANDIDATE_SHA256 {digest}')
    return 0


def audit_sample_workbook(path: Path, *, california_candidate: bool = False, florida_candidate: bool = False,
                          state_filing_candidate: bool = False, state_catalog_candidate: bool = False) -> str | None:
    """Check package and example content independently of the approved checksums.

    The state catalog release ships with empty market results (R1), so it has no saved-run digest;
    the older candidates return the digest of their saved example run.
    """
    candidate_modes = (california_candidate, florida_candidate, state_filing_candidate, state_catalog_candidate)
    if sum(candidate_modes) > 1:
        raise ValueError('Select only one state candidate audit.')
    check_release_package(path)
    check_native_package(path)
    audit_package(path)
    with Workbook(path) as workbook:
        if state_filing_candidate or state_catalog_candidate:
            audit_fixture(workbook, state_filing_candidate=True)
        else:
            audit_fixture(workbook)
        for address, expected in {'B5': 0, 'B21': 0, 'B36': 250000}.items():
            cell = workbook['Income_Targeting'][address]
            if cell.formula is not None or type(cell.value) is bool or cell.value != expected:
                raise ValueError(f'Income_Targeting!{address} differs from the example settings.')
        settings = workbook['Risk_Settings']
        for row, expected in enumerate((1000, 2026, 1, 0, .015, .5, -.02, .10), 29):
            cell = settings[f'B{row}']
            if cell.formula is not None or type(cell.value) not in (int, float) or cell.value != expected:
                raise ValueError(f'Risk_Settings!B{row} differs from the fictional run.')
        results = workbook['Risk_Data']
        expected_run = {'Z1': 'current', 'Z4': 'Excel 1.0', 'Z5': 'current',
                        'Z6': 'complete', 'Z10': 1000, 'Z11': 2026, 'AB3': 2033}
        if not any(candidate_modes):
            expected_run['Z2'] = 'retirement-risk-native-v1'
        if state_catalog_candidate:
            if results['Z4'].value != 'Excel 1.0':
                raise ValueError('Risk_Data!Z4 differs from the native runner engine.')
            _audit_empty_results(workbook)
        elif any(results[address].value != value for address, value in expected_run.items()):
            raise ValueError('The fictional example requires a current, complete 1,000-pair run.')
        if california_candidate:
            _audit_california_candidate(workbook)
        if florida_candidate or state_filing_candidate or state_catalog_candidate:
            _audit_multi_state_candidate(workbook, state_filing_candidate=state_filing_candidate,
                                         state_catalog_candidate=state_catalog_candidate)
        return None if state_catalog_candidate else risk_snapshot_digest(workbook)


def audit_candidate_file(path: Path, *, florida_candidate: bool = False, state_filing_candidate: bool = False,
                         state_catalog_candidate: bool = False) -> int:
    """Print digests for an audited fictional candidate or a redacted error."""
    try:
        refuse_engine_parts(path)
        risk = audit_sample_workbook(
            path, california_candidate=not (florida_candidate or state_filing_candidate or state_catalog_candidate),
            florida_candidate=florida_candidate, state_filing_candidate=state_filing_candidate,
            state_catalog_candidate=state_catalog_candidate,
        )
        release = sha256(path.read_bytes()).hexdigest()
    except (AssertionError, BadZipFile, ElementTree.ParseError, IndexError, KeyError, OSError, ValueError):
        state = ('Texas' if state_catalog_candidate else 'Combined filing and state' if state_filing_candidate
                 else 'Florida' if florida_candidate else 'California')
        print(f'The {state} candidate failed the fictional release audit.', file=sys.stderr)
        return 1
    if risk is not None:
        print(f'EXAMPLE_RISK_SHA256 {risk}')
    print(f'RELEASE_SHA256 {release}')
    return 0


def check_protection(path: Path) -> int:
    """Require every worksheet to be protected with no password; return how many were checked."""
    with ZipFile(path) as archive:
        parts = sheet_parts(archive)
        for name, part in parts.items():
            flags = ElementTree.fromstring(archive.read(part)).find(q('sheetProtection'))
            if flags is None or flags.get('sheet') not in ('1', 'true'):
                raise ValueError(f'{name} is not protected.')
            if any(key in flags.attrib for key in ('password', 'hashValue', 'saltValue', 'algorithmName', 'spinCount')):
                raise ValueError(f'{name} requires a password to remove protection.')
    return len(parts)


def check_sample_workbook(path: Path) -> None:
    """Check the tracked release: its approved hash, its privacy and its sheet protection.

    The hash pins the exact published bytes, so the tracked v1.7.0 file needs no content audit of its
    own. ``audit_sample_workbook`` stays for the candidate modes until the formula model goes (K9-4).
    An engine workbook also passes the audit of a shipped engine build, which holds its privacy.
    """
    receipt = approved_workbook_receipt(path)
    if isinstance(receipt, EngineReleaseReceipt):
        if audit_engine_candidate(path, shipped=True):
            raise ValueError('The approved engine workbook failed its publication audit.')
    elif not receipt.state_catalog_preflight:
        raise ValueError('The release uses the state catalog runner and ships with empty market results.')
    else:
        audit_package(path)
    check_protection(path)


def refuse_unapproved_engine(path: Path, name: str) -> None:
    """Refuse engine parts in a tracked workbook, except in the release approved with an engine receipt."""
    receipt = APPROVED_WORKBOOKS.get(sha256(path.read_bytes()).hexdigest())
    if name != RELEASE or not isinstance(receipt, EngineReleaseReceipt):
        refuse_engine_parts(path)


def main(*, tracked: bool = False) -> int:
    """Check the staged workbook files, or with ``tracked`` every workbook in the index; return the exit code.

    The build template is held to its approved checksum and the privacy audit; the release to
    its approved hash, the privacy audit and sheet protection. Only a release approved with an
    engine receipt may carry engine parts, and it passes the engine's publication audit.
    """
    data = (git('ls-files', '--cached', '-z') if tracked else
            git('diff', '--cached', '--name-only', '--diff-filter=AMT', '--no-renames', '-z'))
    names = set(filter(None, data.split(b'\0')))
    if tracked and not {RELEASE.encode(), TEMPLATE.encode()} <= names:
        print('The index must contain both the shared workbook and its build template.', file=sys.stderr)
        return 1
    checked = 0
    for raw_path in sorted(names):
        name = raw_path.decode('utf-8', errors='surrogateescape')
        if Path(name).suffix.lower() not in SPREADSHEET_EXTENSIONS:
            continue
        try:
            if name not in (RELEASE, TEMPLATE):
                raise ValueError('Keep extra workbook copies under the ignored private/ directory.')
            files = git('ls-files', '--stage', '--', name).splitlines()
            if len(files) != 1 or files[0].split(b' ', 1)[0] != b'100644':
                raise ValueError('Expected a regular workbook file.')
            content = git('show', f':{name}')
            with TemporaryDirectory(prefix='retirement-workbook-check-') as directory:
                staged = Path(directory) / Path(name).name
                staged.write_bytes(content)
                refuse_unapproved_engine(staged, name)
                if name == TEMPLATE:
                    if sha256(content).hexdigest() != TEMPLATE_SHA256:
                        raise ValueError('The audited build template differs from its approved checksum.')
                    audit_package(staged, template=True)
                    with Workbook(staged) as workbook:
                        audit_fixture(workbook)
                else:
                    check_sample_workbook(staged)
            checked += 1
        except (AssertionError, BadZipFile, ElementTree.ParseError, KeyError, ValueError) as exc:
            print(f'{name}: {exc}', file=sys.stderr)
            return 1
    if tracked:
        print(f'Verified {checked} tracked workbook files.')
    return 0


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument('--tracked', action='store_true',
                      help='Audit every workbook in the Git index, including unchanged files.')
    # The four formula candidate modes audit a workbook built before cutover unit K9-4 removed the trial model.
    # No route builds one now: they are for a file kept from an earlier build.
    mode.add_argument('--california-candidate', type=Path, metavar='WORKBOOK',
                      help='Audit a fictional v2 candidate and print its digests.')
    mode.add_argument('--florida-candidate', type=Path, metavar='WORKBOOK',
                      help='Audit a fictional Florida v4 candidate and print its digests.')
    mode.add_argument('--state-filing-candidate', type=Path, metavar='WORKBOOK',
                      help='Audit a fictional Single Florida v5 candidate and print its digests.')
    mode.add_argument('--state-catalog-candidate', type=Path, metavar='WORKBOOK',
                      help='Audit the fictional Single Texas v6 candidate and print its digests.')
    mode.add_argument('--engine-candidate', type=Path, metavar='WORKBOOK',
                      help='Audit the engine candidate (design K-6) and print its digest.')
    args = parser.parse_args()
    if args.engine_candidate is not None:
        raise SystemExit(audit_engine_candidate(args.engine_candidate))
    if args.california_candidate is not None:
        raise SystemExit(audit_candidate_file(args.california_candidate))
    if args.florida_candidate is not None:
        raise SystemExit(audit_candidate_file(args.florida_candidate, florida_candidate=True))
    if args.state_filing_candidate is not None:
        raise SystemExit(audit_candidate_file(args.state_filing_candidate, state_filing_candidate=True))
    if args.state_catalog_candidate is not None:
        raise SystemExit(audit_candidate_file(args.state_catalog_candidate, state_catalog_candidate=True))
    raise SystemExit(main(tracked=args.tracked))
