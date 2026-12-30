"""Check the actual candidate's shown status, calendar year and first failure age in Calc."""
from hashlib import sha256
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree

import base_population
import calc_binary
import engine_parity as parity
import engine_state_calc as calc
from input_order import NATIVE_VERSION, fixture_entries
from market_transaction import check_success, parse
from package_macro import verify_engine_candidate
from risk_engine.annual import PathResult
from risk_engine.plan_inputs import load_plan_inputs
from xlsx_values import X, sheet_parts, write_values

Cells = dict[tuple[str, str], float | str]
METRICS = 'Planning_Metrics'
AREAS = ('?Engine_State!B2', '?Planning_Metrics!B3:B4', '?Planning_Metrics!B25:B26',
         '?Report_Data!Q2', '?Report_Data!Q6', '?Summary!B8:B9',
         'Funding_Detail!A5:A130', 'Funding_Detail!M5:N130', 'Projection!BR6:BR130')


def digest(path: Path) -> str:
    """Pin the original package bytes before calculating any disposable copy."""
    return sha256(path.read_bytes()).hexdigest()


def overrides(name: str, version: str = NATIVE_VERSION) -> dict[str, dict[str, object]]:
    """Use the same Texas search edge as the ledger suite in the selected first scenario of a layout version."""
    if name == 'texas':
        return {}
    if name not in ('short', 'subcent', 'following', 'mutant'):
        raise ValueError(name)
    amount = 91985.03 if name == 'short' else 91985.02
    end_age = 37 if name in ('following', 'mutant') else 36
    return {'Plan Inputs': fixture_entries({'D53': end_age, 'D36': amount}, version)}


def alias(driver: str) -> str:
    """Resolve the space in Planning Metrics only in this disposable profile."""
    anchor = '        sheet = mDocument.Sheets.getByName(parts(0))'
    if driver.count(anchor) != 1:
        raise ValueError('Missing or ambiguous capture driver.')
    return driver.replace(anchor, '        If parts(0) = "Planning_Metrics" Then parts(0) = "Planning Metrics"\n' + anchor)


def install(profile: Path) -> None:
    """Reuse the live product report capture, leaving the workbook modules unchanged."""
    install_sources = parity.install_profile

    def adapted(path: Path, sources: dict[str, str]) -> None:
        """Adapt the sheet token at installation only."""
        install_sources(path, {**sources, 'EngineStateDriver': alias(sources['EngineStateDriver'])})

    with patch.object(parity, 'install_profile', adapted):
        calc_binary.install(profile, market=True)


def legacy_copy(original: Path, destination: Path) -> None:
    """Restore the old year lookup only. Leave the posted values and overall NO verdict intact."""
    amounts = 'Projection!$BR$5:$BR$130'
    flags = 'Funding_Detail!$M$5:$M$130'
    replacements = {
        'B26': (f'INDEX(Funding_Detail!$A$5:$A$130,MATCH(1,{flags},0))',
                f'INDEX(Projection!$B$5:$B$130,MATCH(1,INDEX(ISNUMBER({amounts})*({amounts}>=0.01),0),0))'),
    }
    with ZipFile(original) as source, ZipFile(destination, 'x', ZIP_DEFLATED) as target:
        part = sheet_parts(source)['Planning Metrics']
        for item in source.infolist():
            data = source.read(item)
            if item.filename == part:
                root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True))
                for address, (before, after) in replacements.items():
                    cell, = root.findall(f'.//{X}c[@r="{address}"]')
                    formula, = cell.findall(X + 'f')
                    if formula.text.count(before) != 1:
                        raise ValueError(f'Unexpected formula at {address}')
                    formula.text = formula.text.replace(before, after)
                    for cached in cell.findall(X + 'v'):
                        cell.remove(cached)
                data = etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
            target.writestr(item, data)


def readers(last_age: int, position: int, year: int | None, age: int | None) -> Cells:
    """The report's B26 is a calendar year. Q6 includes the opening row, and Summary B8 displays the age."""
    return {
        (METRICS, 'B25'): 'NO - cash shortfall' if age is not None else 'YES',
        (METRICS, 'B26'): year if year is not None else 'None',
        (METRICS, 'B3'): 'NO' if age is not None else 'YES',
        (METRICS, 'B4'): year if year is not None else 'None',
        ('Report_Data', 'Q6'): position,
        ('Summary', 'B8'): (f'First shortfall at age {age} ({year}).' if age is not None
                            else f'Base plan covers spending and taxes through age {last_age}.'),
    }


def match(actual: Cells, expected: Cells) -> None:
    """Compare each required observation by address. Absent cells cannot equal zero."""
    for key, value in expected.items():
        if actual.get(key) != value:
            raise ValueError(f'{key[0]}!{key[1]} expected {value!r}, got {actual.get(key)!r}')


def check(cells: Cells, path: PathResult, name: str) -> str:
    """Inspect every active year before checking the report, including the named mutant's true short flag."""
    years = path.years
    subs = [y for y in years if y.unfunded and 0 < y.nominal_shortfall < .01]
    match(cells, {('Engine_State', 'B2'): 'current', ('Report_Data', 'Q2'): len(years) + 1})
    for row, result in enumerate(years, 5):
        match(cells, {('Funding_Detail', f'A{row}'): result.year, ('Funding_Detail', f'M{row}'): float(result.short),
                      ('Projection', f'BR{row + 1}'): result.nominal_shortfall})
    if len(subs) != int(name in ('subcent', 'following', 'mutant')) or path.first_failure_age != (None if name == 'texas' else 36):
        raise ValueError(f'Wrong Texas control for {name}')
    if subs:
        match(cells, {('Funding_Detail', 'N5'): 'shortfall under one cent'})
    first = next(((i, y.year) for i, y in enumerate(years, 2) if y.short), (0, None))
    expected = readers(years[-1].age, *first, path.first_failure_age)
    if name == 'mutant':
        if next(y.age for y in years if y.nominal_shortfall >= .01) != 37:
            raise ValueError('The legacy test needs a larger second gap.')
        match(cells, readers(37, 3, 2028, 37))
        if cells['Summary', 'B8'] == expected['Summary', 'B8']:
            raise ValueError('The cent mutant did not change the shown verdict.')
    else:
        match(cells, expected)
    message = cells.get(('Summary', 'B9'), '')
    if not message or str(message).startswith('Less than $0.01') != (name in ('subcent', 'following')):
        raise ValueError(f'Unexpected Summary!B9 for {name}: {message!r}')
    return f'{name}: {len(years)} years, {len(subs)} sub-cent Unfunded, {cells["Summary", "B8"]}'


def check_completion(results: list[str] | tuple[str, ...]) -> None:
    """Reject partial calculations and restoration warnings on both live execution and replay."""
    if len(results) != 1:
        raise ValueError('Expected exactly one CalculatePlan completion.')
    check_success(results[0], 'CalculatePlan')


def run(book: Path, root: Path, profile: Path, name: str) -> str:
    """Run CalculatePlan, then read its live formulas and literals before any save or explicit recalculation."""
    plan = root / 'plan.xlsm'
    write_values(book, plan, overrides(name))
    if name == 'mutant':
        legacy_copy(plan, root / 'legacy.xlsm')
        plan = root / 'legacy.xlsm'
    verify_engine_candidate(plan)
    _, path = base_population.price(load_plan_inputs(plan))
    folder = root / 'captured'
    commands = ['call CalculatePlan', ' '.join(('capture', 'shown', *AREAS))]
    result = calc.run_commands(profile, plan, folder, commands, limit=420)
    if result.outcome.status != 'done' or result.outcome.detail:
        raise ValueError(result)
    check_completion(result.results)
    _, cells = parse((folder / 'shown.txt').read_text(encoding='ascii').splitlines(), AREAS)
    return check(cells, path, name)

def recheck(book: Path, folder: Path, name: str, *, nightly: bool = False) -> str:
    """Recreate the two-year control from the supplied candidate and reprice the observations."""
    import product_state_receipts as state
    from workbook_formulas import FormulaView

    if name != 'following':
        raise ValueError('The product verdict must include the year following the sub-cent gap.')
    commands = ['call CalculatePlan', ' '.join(('capture', 'shown', *AREAS))]
    if nightly:
        # The worker records the input blocks immediately after the calculation.
        from nightly_product_states import script
        commands = script('shown', commands)
    with FormulaView(book) as sheets:
        flags = 'protected ' + '1' * len(sheets.sheetnames)
    with TemporaryDirectory() as scratch:
        plan = Path(scratch) / 'plan.xlsm'
        write_values(book, plan, overrides(name))
        verify_engine_candidate(plan)
        results, _, _ = state.artifacts(folder, 'shown', plan, commands, flags, nightly=nightly)
        _, path = base_population.price(load_plan_inputs(plan))
    check_completion(results)
    if len(path.years) != 2:
        raise ValueError('Expected exactly one successful calculation of the two-year plan.')
    lines = (folder / 'captured/shown.txt').read_text('ascii').splitlines()
    _, cells = parse(lines, AREAS)
    return check(cells, path, name)


def evidence(book: Path, folder: Path, name: str, summary: str) -> bytes:
    """Bind the host output, alias driver and prepared plan to the immutable workbook."""
    if name != 'following' or folder.is_symlink():
        raise ValueError('Unexpected product capture.')
    files = {}
    for file in folder.rglob('*'):
        if file.is_symlink():
            raise ValueError('Linked verdict artifact.')
        if file.is_file() and file != folder / 'verdict.json':
            files[file.relative_to(folder).as_posix()] = digest(file)
    data = dict(candidate=digest(book), files=files, overrides=overrides(name), case=name, summary=summary)
    return json.dumps(data, sort_keys=True, allow_nan=False).encode('ascii')


def record(book: Path, folder: Path, name: str, summary: str, *, nightly: bool = False) -> None:
    """Never publish an unreconciled or repeated capture."""
    if recheck(book, folder, name, nightly=nightly) != summary:
        raise ValueError('Different verdict on replay.')
    data = evidence(book, folder, name, summary)
    with (folder / 'verdict.json').open('xb') as handle:
        handle.write(data)


def verify_capture(book: Path, folder: Path, name: str) -> str:
    """Repeat the independent check against all original files without reopening the host."""
    summary = recheck(book, folder, name)
    if evidence(book, folder, name, summary) != (folder / 'verdict.json').read_bytes():
        raise ValueError('Different candidate, capture or verdict.')
    return summary
