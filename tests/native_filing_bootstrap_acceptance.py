"""Check the current engine's filing example, exact base values and market histories."""
from __future__ import annotations

import argparse
from collections.abc import Callable
from contextlib import closing
from hashlib import sha256
import json
from math import isfinite
import os
from pathlib import Path
from re import fullmatch
from shutil import which
import sys
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree
from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))

import candidate_layout
from example_market import _fresh_plan, _named
from example_reference import prepare as empty_example, refresh
from example_values import base_view
from fresh_risk_fixture import fresh_risk_workbook
from risk_engine.market_batch import MarketTapeReceipt, RunSettings, _entered_number
from risk_engine.market_layout import funding_paths as funding, trial
from risk_engine.paths import ReturnPath
from risk_engine.plan_inputs import PlanInputs
from state_catalog import NATIVE_CONTEXT, NATIVE_SCHEMA
from xlsx_read import Cell, Workbook as SavedWorkbook, q, sheet_parts
from xlsx_values import write_values

FILING_QUALIFICATION_PAIRS = (100, trial.CAPACITY)


def prepare(draft: Path, path: Path, choices: dict[str, object], *, pairs: int = 100) -> None:
    """Apply the shared Single fixture to an independent copy of the current engine."""
    from filing_inputs import COMMON

    with TemporaryDirectory(dir=path.parent) as folder:
        clean = Path(folder) / 'empty.xlsx'
        empty_example(draft, clean)
        write_values(clean, path, {
            'Inputs': {'B4': 1, 'B130': 2026, 'D136': 'CA', **{f'D{r}': v for r, v in COMMON.items()}, **choices},
            'Risk_Settings': {'B29': pairs, 'B31': int(pairs == trial.CAPACITY)},
        })


def run_settings(raw: Workbook, cached: Workbook, inflation: float) -> RunSettings:
    """Read the literal run controls for diagnostic and release-size qualification."""
    def settings(book: Workbook) -> tuple:
        """Read the consecutive run controls in their workbook order."""
        return tuple(row[0] for row in book['Risk_Settings'].iter_rows(
            min_col=2, max_col=2, min_row=29, max_row=36, values_only=True))

    values, saved = settings(raw), settings(cached)
    if (len(values) != 8 or len(saved) != 8
            or any(type(v) not in (int, float) or not isfinite(v) for v in (*values, *saved))
            or values != saved):
        raise ValueError('Risk_Settings!B29:B36 need matching literal and saved run controls.')
    count, seed, volatility, vary, deviation, persistence, lower, upper = values
    if count not in FILING_QUALIFICATION_PAIRS:
        raise ValueError('Set Risk_Settings!B29 to 100 or 1,000 paired paths for filing qualification.')
    if not 0 <= seed <= 2**32 - 1 or int(seed) != seed:
        raise ValueError('Enter a whole 32-bit random seed.')
    if volatility < 0 or vary not in (0, 1):
        raise ValueError('Check market variation and the inflation mode.')
    if vary and not (deviation >= 0 and 0 <= persistence < 1 and -1 < lower <= inflation <= upper):
        raise ValueError('Check the variable inflation settings.')
    return RunSettings(int(count), int(seed), volatility, bool(vary), deviation, persistence, lower, upper)


def stale_saved_status(source: Path, target: Path) -> None:
    """Change a selected status cache without changing the matching literal or formula."""
    with ZipFile(source) as original, ZipFile(target, 'x') as changed:
        part = sheet_parts(original)['Inputs']
        for member in original.infolist():
            payload = original.read(member)
            if member.filename == part:
                sheet = etree.fromstring(payload)
                cell = sheet.find(f".//{q('c')}[@r='B139']")
                assert cell.find(q('f')) is not None
                cell.set('t', 'str')
                cell.find(q('v')).text = 'MFJ'
                payload = etree.tostring(sheet, encoding='UTF-8', xml_declaration=True)
            changed.writestr(member, payload)


def reject(action: Callable[[], object], message: str) -> None:
    """Require a failure naming the input or guard that makes comparison unsafe."""
    try:
        action()
    except ValueError as error:
        assert message in str(error), (message, str(error))
    else:
        raise AssertionError(f'Expected rejection containing {message!r}')


def check_value(sheet: str, cell: Cell, expected: object) -> None:
    """Compare text and blanks by kind, numbers by exact double, and reject formulas."""
    actual = cell.value
    if type(expected) in (float, int):
        same = type(actual) in (float, int) and float(actual).hex() == float(expected).hex()
    else:
        same = type(actual) is type(expected) and actual == expected
    if not same or cell.formula is not None or cell.data_type == 'e':
        raise ValueError(f'{sheet}!{cell.coordinate} differs from the engine written view.')


def check_identity(plan: PlanInputs, saved: Path) -> None:
    """All five selected filing values must have reached the calculated cells."""
    rows = (137, 138, 139, 140, 141)
    if tuple(plan.values[row] for row in rows) != ('Single', 'MFJ', 'Single', 2025, 2026):
        raise ValueError('Unexpected selected filing history.')
    with SavedWorkbook(saved) as book:
        if book['Inputs']['B136'].value != plan.state_policy.jurisdiction:
            raise ValueError('The saved state differs from the entered filing state.')
        for row in rows:
            cell = book['Inputs'][f'B{row}']
            if cell.formula is None or cell.value != plan.values[row]:
                raise ValueError(f'Inputs!B{row} saved filing value differs from the selected scenario.')


def check_source(source: Path) -> PlanInputs:
    """Reject an old schema, occupied output or incomplete stress history before any refresh."""
    with closing(load_workbook(source, read_only=True, keep_links=False)) as raw:
        if 'Engine_State' not in raw.sheetnames or raw['Risk_Data']['Z2'].value != NATIVE_SCHEMA:
            raise ValueError('Use a current engine filing example.')
        return _fresh_plan(raw)


def compare_filing_candidate(source: Path, destination: Path, executable: str, timeout: int) -> None:
    """Leave a date-free JSON comparison after the disposable reference has passed."""
    if destination.suffix.lower() != '.json' or destination.exists() or source.resolve() == destination.resolve():
        raise ValueError('Use a new .json path for the filing comparison.')
    if source.suffix.lower() != '.xlsx':
        raise ValueError('Use a disposable .xlsx filing candidate.')
    digest = sha256(source.read_bytes()).hexdigest()
    plan = check_source(source)
    end_age = int(_entered_number(plan.values[53]))
    tape = MarketTapeReceipt()
    destination.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=destination.parent) as directory:
        saved = Path(directory) / 'reference.xlsx'
        refresh(source, saved, soffice=executable, timeout=timeout, tape=tape)
        check_identity(plan, saved)
        stale = Path(directory) / 'stale.xlsx'
        stale_saved_status(saved, stale)
        reject(lambda: check_identity(plan, stale), 'saved filing value differs')
        with (closing(load_workbook(source, read_only=True, keep_links=False)) as raw,
              closing(load_workbook(saved, read_only=True, data_only=True, keep_links=False)) as cached):
            settings = run_settings(raw, cached, _entered_number(plan.values[14]))
            context = _named(cached, 'Engine_LiveMarketContext')
            if not isinstance(context, str) or not context.startswith(NATIVE_CONTEXT):
                raise ValueError('Missing current market context.')
        count = settings.count * 2 + 33
        context_digest = sha256(context.encode()).hexdigest()
        view = base_view(source)
        captures = {}
        with SavedWorkbook(saved) as book:
            for (sheet, row, col), expected in view.cells.items():
                check_value(sheet, book[sheet][f'{col}{row}'], expected)
            for address, expected in {'Z1': 'current', 'Z5': 'current', 'Z6': 'complete', 'Z8': context,
                                      'Z10': settings.count, 'Z11': settings.seed, 'AB3': count}.items():
                if book['Risk_Data'][address].value != expected:
                    raise ValueError(f'Unexpected market result in Risk_Data!{address}.')
            for area, first, size in ((trial, trial.FIRST, count), (funding, funding.FIRST_ROW, 3)):
                name = trial.SHEET if area is trial else funding.DATA_SHEET
                cells = {}
                for row, values in book.iter_sheet_rows(name):
                    if not first <= row < first + size:
                        continue
                    for column, cell in values.items():
                        if column > area.SIGNATURE_COLUMN or (area is trial and column == 28):
                            continue
                        check_value(name, cell, context if column in (2, area.SIGNATURE_COLUMN) else cell.value)
                        cells[cell.coordinate] = context_digest if cell.value == context else cell.value
                captures[name] = cells
        receipt = {
            'schema': 'engine-filing-comparison-v2', 'source_sha256': digest, 'scenario_digest': plan.digest,
            'context_sha256': context_digest, 'paired_paths': settings.count, 'seed': settings.seed,
            'base_end_age': end_age, 'base_years': view.rows, 'base_positions': len(view.cells),
            'stress_end_age': max(end_age, 105), 'stress_values_compared': 0,
            'stress_years_not_reconciled': sum(max(0, age - end_age) for age in (100, 105, 105)),
            'trial_count': count, **tape.fingerprints(count), 'cells': captures,
        }
        staged = Path(directory) / 'expected.json'
        staged.write_text(json.dumps(receipt, allow_nan=False, sort_keys=True) + '\n')
        verify_report(source, staged, digest, pairs=settings.count, end_age=end_age)
        os.link(staged, destination)


def verify_report(source: Path, output: Path, original_digest: str, *, pairs: int, end_age: int) -> None:
    """Require all expected trial IDs and a hashed context with no capture date."""
    result = json.loads(output.read_text())
    assert result['source_sha256'] == sha256(source.read_bytes()).hexdigest() == original_digest
    assert result['paired_paths'] == pairs and result['trial_count'] == 2 * pairs + 33
    assert result['base_end_age'] == end_age and result['stress_end_age'] == 105
    assert result['base_years'] == end_age - 62
    height = candidate_layout.LAST_ROW - candidate_layout.FIRST_ROW + 1
    assert result['base_positions'] == height * sum(map(len, candidate_layout.headers().values()))
    # The extra years on paths 2203 to 2205 are priced from inputs. Calc has no independent ledger for them.
    assert result['stress_values_compared'] == 0
    assert result['stress_years_not_reconciled'] == sum(max(0, age - end_age) for age in (100, 105, 105))
    for key in ('return_tape_sha256', 'inflation_tape_sha256'):
        assert fullmatch(r'[0-9a-f]{64}', result[key]), key
    context = result['context_sha256']
    assert len(context) == 64 and NATIVE_CONTEXT not in output.read_text()
    trials = result['cells'][trial.SHEET]
    ids = [*range(1, pairs + 1), *range(1001, 1001 + pairs),
           *range(2001, 2014), *range(2101, 2114), *range(2201, 2208)]
    for row, code in enumerate(ids, trial.FIRST):
        assert trials[f'A{row}'] == code and trials[f'C{row}'] == 1
        assert trials[f'B{row}'] == trials[f'{trial.SIGNATURE}{row}'] == context
        assert f'AB{row}' not in trials
    paths = result['cells'][funding.DATA_SHEET]
    funding_ids = set()
    for row in range(funding.FIRST_ROW, funding.LAST_ROW + 1):
        funding_ids.add(paths[f'A{row}'])
        assert paths[f'C{row}'] == 1
        assert paths[f'B{row}'] == paths[f'{funding.SIGNATURE}{row}'] == context
    assert len(funding_ids) == 3 and funding_ids.issubset(range(1, pairs + 1))


def verify(draft: Path, root: Path, office: str, pairs: int = 100) -> None:
    """Reconcile the expected results and exercise freshness and horizon failures."""
    source, output = root / 'candidate.xlsx', root / 'expected.json'
    end_age = 95 if pairs == trial.CAPACITY else 66
    prepare(draft, source, {'D53': end_age}, pairs=pairs)
    digest = sha256(source.read_bytes()).hexdigest()
    recorded: list[tuple[int, int]] = []
    original_record = MarketTapeReceipt.record

    def capture(receipt: MarketTapeReceipt, index: int, code: int,
                prices: tuple[tuple[int, float], ...], returns: ReturnPath) -> None:
        """Observe the actual marked capture calls, then hash their values."""
        recorded.append((index, code))
        final_age = max(end_age, 100 if code == 2203 else 105 if code in (2204, 2205) else end_age)
        assert tuple(year for year, _ in prices) == tuple(range(2027, 2027 + final_age - 62))
        original_record(receipt, index, code, prices, returns)

    with patch.object(MarketTapeReceipt, 'record', capture):
        compare_filing_candidate(source, output, office, 600)
    report = json.loads(output.read_text())
    assert report['source_sha256'] == digest and report['paired_paths'] == pairs and report['base_end_age'] == end_age
    assert sorted(recorded) == [(index, report['cells'][trial.SHEET][f'A{trial.FIRST + index}'])
                                for index in range(2 * pairs + 33)]
    print(f'PASS {2 * pairs + 33:,} expected trials and three funding paths. Input workbook unchanged.', flush=True)

    captured = root / 'captured.xlsx'
    write_values(source, captured, {trial.SHEET: {f'{trial.SIGNATURE}{trial.LAST}': 'prior signed result'}})
    reject(lambda: check_source(captured), 'Clear stored market data')
    earlier = root / 'old.xlsx'
    write_values(source, earlier, {'Risk_Data': {'Z2': 'old'}})
    reject(lambda: check_source(earlier), 'current engine')
    print('PASS stale identity, old schema and captured row refusals.', flush=True)

    short = root / 'short.xlsx'
    prepare(draft, short, {'D53': 63, 'D104': 64, 'D139': None})
    missing = root / 'absent.json'
    reject(lambda: compare_filing_candidate(short, missing, office, 600), 'opening-year return')
    assert not missing.exists()
    print('PASS missing history needed only by the extended calendar. No receipt written.', flush=True)


def main() -> None:
    """Run the independent comparator checks on an engine example."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('draft', nargs='?', type=Path, help='Fresh engine workbook')
    parser.add_argument('--pairs', type=int, choices=FILING_QUALIFICATION_PAIRS, default=100)
    args = parser.parse_args()
    office = which('soffice')
    if office is None:
        parser.error('LibreOffice Calc is required.')
    with TemporaryDirectory() as directory:
        root = Path(directory)
        verify(args.draft or fresh_risk_workbook(), root, office, args.pairs)


if __name__ == '__main__':
    main()
