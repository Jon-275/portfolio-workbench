"""Verify the entry sheet's layout, its field validation and the input checks of the built workbook."""

from argparse import ArgumentParser
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from lxml import etree

import input_order
from risk_engine.scenario import SCENARIO_INPUT_ROWS
from six_state_release_matrix import STATES
from state_policy import STATE_TABLE_COLUMNS, STATE_TABLE_HEADER_ROW
from test_ordered_inputs import JOINT_ONLY, VALUES, said_of
from workbook_protection_acceptance import check as check_protection
from workbook_recalc import recalculate
from xlsx_acceptance import prepare_xlsx
from xlsx_read import Workbook
from xlsx_values import X, sheet_parts


ROOF = {'A75': 'Roof replacement', 'B75': 2032, 'C75': 12000}
# The state dropdowns list the shared state table's header, one column per state (CA to MO).
STATE_HEADER = tuple(f'{STATE_TABLE_COLUMNS[state]}{STATE_TABLE_HEADER_ROW}' for state in STATES)
STATE_LIST = f'Tax_Tables!${STATE_HEADER[0][0]}${STATE_TABLE_HEADER_ROW}:${STATE_HEADER[-1][0]}${STATE_TABLE_HEADER_ROW}'
# What the input check says for a Missouri plan that opens in 2025: its first priced year is 2027.
MISSOURI_START = 'State tax rules for MO start in 2027. Choose an opening year of 2026 or later.'


def verify_layout(path: Path) -> None:
    """Check ownership, guide links and the actual location of key fields."""
    assert all(f'D{row}' in input_order.ENTRIES for row in SCENARIO_INPUT_ROWS)
    with ZipFile(path) as archive:
        parts = sheet_parts(archive)
        workbook = etree.fromstring(archive.read('xl/workbook.xml'))
        assert workbook.find(f'{X}sheets/{X}sheet[@name="Inputs"]').get('state') == 'hidden'
        editor = etree.fromstring(archive.read(parts[input_order.SHEET]))
        rows = editor.find(X + 'sheetData')
        assert int(rows[-1].get('r')) == input_order.EXPENSE_FIRST + 7
        controls = {rule.get('sqref'): rule for rule in editor.find(X + 'dataValidations')}
        for original, choices in (('D136', STATE_LIST), ('D137', '"Joint,Single"')):
            rule = controls[input_order.ENTRIES[original]]
            assert rule.get('type') == 'list' and rule.findtext(X + 'formula1') == choices
        root = etree.fromstring(archive.read(parts['Inputs']))
        for old in input_order.ENTRIES:
            assert root.findtext(f'.//{X}c[@r="{old}"]/{X}f') == input_order.relay(old)[1:]
        check_protection(archive)
    with Workbook(path) as book:
        sheet = book[input_order.SHEET]
        assert sheet['B8'].value == 2026 and sheet['C8'].value == 'year' and 'Shared by all scenarios' in sheet['G8'].value
        assert sheet['A9'].value == 'State tax jurisdiction' and sheet['A10'].value == 'Household filing profile'
        assert sheet[f'A{input_order.EXPENSE_HEADING}'].value == 'One-time expenses'
        assert tuple(book['Tax_Tables'][address].value for address in STATE_HEADER) == STATES
        assert sheet[f'G{input_order.EXPENSE_FIRST}'].value == input_order.EXPENSE_EXAMPLE
        assert all(sheet[field].value is None for field in input_order.fixture_entries(ROOF))


def calculate(source: Path, root: Path, name: str, changes: dict, office: str, typed: dict) -> Path:
    """Recalculate only a disposable copy, with edits of Inputs and what a person ``typed`` on Plan Inputs."""
    fixture = root / f'{name}.xlsx'
    output = root / name
    output.mkdir()
    prepare_xlsx(source, fixture, {input_order.SHEET: {**input_order.fixture_entries(changes), **typed}}, compact=True)
    return recalculate(fixture, output, output / 'profile', office, 600)


def verify_ready(path: Path, scenario_id: int) -> None:
    """A valid plan is admitted and shown as ready; the entry sheet keeps each scenario's own state."""
    state, profile = ('TX', 'Single') if scenario_id == 1 else ('CA', 'Joint')
    with Workbook(path) as book:
        view, model_inputs = book[input_order.SHEET], book['Inputs']
        assert view['A3'].value == 'Ready to review'
        assert model_inputs['B70'].value > 0
        assert (model_inputs['B4'].value, model_inputs['B136'].value, model_inputs['B137'].value) == (
            scenario_id, state, profile,
        )
        assert view[input_order.ENTRIES['D136']].value == 'TX'
        assert view[input_order.ENTRIES['E136']].value == 'CA'
    print(f'PASS {state} {profile}: the plan is admitted and ready to review.', flush=True)


def verify_unused_phase(path: Path) -> None:
    """A plan ending before retirement can leave retirement spending blank."""
    with Workbook(path) as book:
        editor, model_inputs = book[input_order.SHEET], book['Inputs']
        assert all(editor[f'B{input_order.ROWS[row]}'].value in (None, '') for row in (9, 37))
        assert editor['A3'].value == 'Ready to review'
        assert model_inputs['B70'].value == 3, model_inputs['B70'].value  # the opening year and two plan years
        assert model_inputs['B37'].value in (0, None, '')
    print('PASS the unused retirement budget stays blank and the plan is admitted.', flush=True)


def verify_invalid(path: Path, text: str) -> None:
    """Reject edits that bypass Excel's entry rules."""
    with Workbook(path) as book:
        assert book['Inputs']['B70'].value == 0
        assert text in book[input_order.SHEET]['A3'].value
        assert not any(cell.data_type == 'e' for row in book['Planning Metrics'].iter_rows() for cell in row)
    print(f'PASS pasted invalid input: {text}', flush=True)


def staged_cases() -> list[dict[int, tuple[object, bool]]]:
    """Every value of ``VALUES`` in as few plans as hold them: in each, a value of each row and whether it is accepted.

    The first plans hold accepted values only.
    """
    listed = {row: [*((value, True) for value in accepted), *((value, False) for value in refused)]
              for row, (accepted, refused) in VALUES.items()}
    return [{row: values[place % len(values)] for row, values in listed.items()} for place in range(max(map(len, listed.values())))]


def entered(case: dict[int, tuple[object, bool]], column: str) -> dict[str, object]:
    """Return a case's cells for a scenario. A blank basis goes with a benefit of 0; row 146 is 0 where row 149 is blank."""
    return {f'{column}{row}': value for row, (value, _) in case.items()} | ({f'{column}44': 0} if case[148][0] is None else {})


def verify_staged(path: Path, case: dict[int, tuple[object, bool]], *, joint: bool) -> None:
    """Each of these rows is checked by itself, but for a basis and its amount, and the first refused one blocks the plan and is named."""
    expected = {row: 'OK' if accepted or not joint and row in JOINT_ONLY else said_of(row) for row, (_, accepted) in case.items()}
    first = next((text for text in expected.values() if text != 'OK'), 'OK')
    with Workbook(path) as book:
        model_inputs, shown = book['Inputs'], book[input_order.SHEET]['A3'].value
        assert {row: model_inputs[f'I{row}'].value for row in case} == expected
        assert (model_inputs['B71'].value, model_inputs['B154'].value) == ('OK', first)
        assert (model_inputs['B70'].value > 0, shown) == (first == 'OK', 'Ready to review' if first == 'OK' else first)
    print(f'PASS rows added in v1.8.0, {"Joint" if joint else "Single"}: {first}', flush=True)


def main() -> None:
    """Exercise the physical editor, both household scenarios and pasted inputs on the built workbook.

    The engines price the plans (``test_cutover_phase_2.FixturesOnPython``); this script holds what the
    entry sheet and the input checks do when Calc recalculates them.
    """
    parser = ArgumentParser(description=__doc__.split('\n\n')[0])
    parser.add_argument('workbook', type=Path)
    parser.add_argument('--soffice', default='soffice')
    args = parser.parse_args()
    verify_layout(args.workbook)
    with TemporaryDirectory(prefix='ordered-inputs-') as folder, ThreadPoolExecutor(max_workers=2) as pool:
        root = Path(folder)

        def run(name: str, changes: dict, typed: dict | None = None) -> Path:
            """Calculate one case with its own office process."""
            return calculate(args.workbook, root, name, changes, args.soffice, typed or {})

        ready = {scenario: pool.submit(run, f'ready-{scenario}',
                                       {'B4': scenario, **({'D9': None} if scenario == 1 else {})})
                 for scenario in (1, 2)}
        invalid = [(pool.submit(run, 'state', {'D136': 'XX'}), 'state tax jurisdiction'),
                   (pool.submit(run, 'lower-case-state', {'D136': 'ca'}), 'state tax jurisdiction'),
                   (pool.submit(run, 'expense', {'B75': 2032, 'C75': -1}), 'One-time expenses'),
                   (pool.submit(run, 'age', {'D10': None}), 'Enter your retirement age'),
                   (pool.submit(run, 'spouse-year', {'B4': 2, 'E9': None}), 'Enter your spouse’s birth year on Plan Inputs row 14'),
                   (pool.submit(run, 'spouse-later', {'B4': 2, 'E9': -1}), 'Check your spouse’s birth year on Plan Inputs row 14'),
                   (pool.submit(run, 'birth-year', {'D8': None}), 'Enter your birth year on Plan Inputs row 12'),
                   (pool.submit(run, 'birth-text', {'D8': '1991'}), 'Enter your birth year on Plan Inputs row 12'),
                   (pool.submit(run, 'too-old', {'D8': 126}), 'Check your birth year on Plan Inputs row 12'),
                   (pool.submit(run, 'later', {'D8': -1}), 'Check your birth year on Plan Inputs row 12'),
                   (pool.submit(run, 'opening-year', {'B130': None}), 'Enter the opening year on Plan Inputs row 8')]
        early = pool.submit(run, 'early-state', {'D136': 'MO', 'B130': 2025})
        older = pool.submit(run, 'opening-year-moves', {}, {'B8': 2028})
        phase = pool.submit(run, 'unused-retirement', {'D53': 37, 'D37': None, 'D9': ''})
        zero = pool.submit(run, 'explicit-zero', {'D9': 0})
        cases = staged_cases()
        staged = [(pool.submit(run, f'staged-{place}', {'B4': 2, **entered(case, 'E')}), case)
                  for place, case in enumerate(cases)]
        # A Single plan does not look at the spouse's rows, whatever they hold.
        alone = {row: cases[-1][row] if row in JOINT_ONLY else cases[0][row] for row in VALUES}
        single = pool.submit(run, 'staged-single', {'B4': 1, **entered(alone, 'D')})
        for scenario, future in ready.items():
            verify_ready(future.result(), scenario)
        for future, text in invalid:
            verify_invalid(future.result(), text)
        for future, case in staged:
            verify_staged(future.result(), case, joint=True)
        verify_staged(single.result(), alone, joint=False)
        verify_unused_phase(phase.result())
        # The ages need the opening year, so its message comes before the one of the state.
        verify_invalid(early.result(), 'Enter the opening year on Plan Inputs row 8')
        with Workbook(early.result()) as book:
            assert MISSOURI_START in book['Inputs']['B129'].value
        with Workbook(zero.result()) as book:
            assert book[input_order.SHEET][f'B{input_order.ROWS[9]}'].value == 2026
            assert book['Inputs']['D9'].value == 0
        with Workbook(older.result()) as book:
            assert [book['Inputs'][cell].value for cell in ('B8', 'D8', 'E8', 'E9', 'B71')] == [37, 37, 37, 35, 'OK']
            assert book[input_order.SHEET][f'B{input_order.ROWS[8]}'].value == 1991


if __name__ == '__main__':
    main()
