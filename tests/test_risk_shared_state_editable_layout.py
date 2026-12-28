"""Disprove a shared editor when a state gets a prepared scenario."""

from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.styles import Protection
from openpyxl.worksheet.datavalidation import DataValidation

from shared_state_editable_layout import verify_layout


RELEASE = Path(__file__).resolve().parents[1] / 'workbook' / 'portfolioworkbench-model.xlsm'
STATE_LIST = 'Tax_Tables!$B$282:$G$282'


def stage(path: Path, *, fixed_missouri: bool = False, mounted: bool = False, trial_state: str = 'B136',
          locked: bool = False, one_slot: bool = False, hidden: bool = False,
          hidden_row: bool = False, merged: bool = False, state_list: str = STATE_LIST,
          header: tuple[str, ...] = ('CA', 'FL', 'TX', 'KS', 'OR', 'MO'), header_formula: bool = False,
          trial_sheet: bool = True, inputs_state: str = '$D$136:$F$136', wrapped: bool | None = None) -> None:
    """Write the smallest workbook that presents the shared editor and relays.

    ``trial_sheet`` adds the v1.7.0 workbook's second relay. ``inputs_state`` replaces the range the
    active state is read from. ``wrapped`` says whether the active state stands in IFERROR, as the
    v1.7.0 workbook holds it; left out, it follows the layout.
    """
    book = Workbook()
    editor = book.active
    editor.title = 'Plan Inputs'
    editor.protection.sheet = True
    editor['B4'].protection = Protection(locked=False)
    inputs = book.create_sheet('Inputs')
    trial = book.create_sheet('Trial_Inputs')
    tables = book.create_sheet('Tax_Tables')
    for column, state in zip('BCDEFG', header, strict=True):
        tables[f'{column}282'] = f'="{state}"' if header_formula and column == 'B' else state
    if hidden:
        editor.sheet_state = 'hidden'
        book.active = inputs
    selector = DataValidation(type='whole', formula1='1', formula2='1' if one_slot else '3', showErrorMessage=True)
    editor.add_data_validation(selector)
    selector.add('B4')
    if mounted:
        book.create_sheet('MS 001').sheet_state = 'veryHidden'
        book.create_sheet('MJ 001').sheet_state = 'veryHidden'
    for column in 'DEF':
        state_options = 'Tax_Tables!$G$282' if fixed_missouri and column == 'D' else state_list
        for row, choices in ((9, state_options), (10, '"Joint,Single"')):
            rule = DataValidation(type='list', formula1=choices)
            editor.add_data_validation(rule)
            address = f'{column}{row}'
            rule.add(address)
            editor[address].protection = Protection(locked=locked and address == 'F10')
        for canonical, physical in ((136, 9), (137, 10)):
            source = f"'Plan Inputs'!${column}${physical}"
            inputs[f'{column}{canonical}'] = f'=IF(ISBLANK({source}),"",{source})'
    inputs['B4'] = '=IF(ISBLANK(\'Plan Inputs\'!$B$4),"",\'Plan Inputs\'!$B$4)'
    active_state = f'IF(ISBLANK(INDEX({inputs_state},1,$B$4)),"",INDEX({inputs_state},1,$B$4))'
    inputs['B136'] = f'=IFERROR({active_state},"")' if (trial_sheet if wrapped is None else wrapped) else '=' + active_state
    inputs['B137'] = '=INDEX($D$137:$F$137,1,$B$4)'
    for address, source in (('B4', 'B4'), ('B136', trial_state), ('B137', 'B137')):
        trial[address] = f'=IF(ISBLANK(Inputs!{source}),"",Inputs!{source})'
    if not trial_sheet:
        book.remove(trial)
    if hidden_row:
        editor.row_dimensions[9].hidden = True
    if merged:
        editor.merge_cells('D9:E9')
    book.save(path)
    book.close()


class SharedEditorLayoutTests(TestCase):
    def test_all_scenarios_feed_one_state_and_profile(self) -> None:
        """Accept matching controls and one active selection for both paths."""
        with TemporaryDirectory() as temporary:
            candidate = Path(temporary) / 'shared.xlsx'
            stage(candidate)
            verify_layout(candidate)

    def test_an_engine_build_has_one_path_and_no_trial_relay(self) -> None:
        """Without the trial sheet (cutover unit K9-4) the editor and the one relay on Inputs are still held."""
        with TemporaryDirectory() as temporary:
            candidate = Path(temporary) / 'engine.xlsx'
            stage(candidate, trial_sheet=False)
            verify_layout(candidate)
            for flags, message in (({'inputs_state': 'D136'}, r'Inputs!B136 must read the shared active scenario'),
                                   ({'locked': True}, r'Plan Inputs!F10 must be editable')):
                with self.subTest(flags=flags):
                    candidate.unlink()
                    stage(candidate, trial_sheet=False, **flags)
                    with self.assertRaisesRegex(ValueError, message):
                        verify_layout(candidate)

    def test_each_layout_takes_its_own_state_selection_only(self) -> None:
        """An engine build holds the active state bare and the v1.7.0 layout holds it in IFERROR: neither takes the other's text."""
        with TemporaryDirectory() as temporary:
            candidate = Path(temporary) / 'crossed.xlsx'
            for trial_sheet in (True, False):
                for wrapped in (True, False):
                    with self.subTest(trial_sheet=trial_sheet, wrapped=wrapped):
                        candidate.unlink(missing_ok=True)
                        stage(candidate, trial_sheet=trial_sheet, wrapped=wrapped)
                        if wrapped == trial_sheet:
                            verify_layout(candidate)
                        else:
                            with self.assertRaisesRegex(ValueError, r'Inputs!B136 must read the shared active scenario'):
                                verify_layout(candidate)

    def test_release_workbook_offers_the_state_table(self) -> None:
        """The tracked release workbook passes the check run before every Excel case."""
        verify_layout(RELEASE)

    def test_state_dropdowns_must_list_exactly_the_state_table_header(self) -> None:
        """Reject a typed list, another range and a header that is not the six states in order."""
        for flags, message in (({'state_list': '"CA,FL,TX,KS,OR,MO"'}, r'Plan Inputs!D9 must offer'),
                               ({'state_list': 'Tax_Tables!$B$282:$F$282'}, r'Plan Inputs!D9 must offer'),
                               ({'state_list': 'Tax_Tables!$B$283:$G$283'}, r'Plan Inputs!D9 must offer'),
                               ({'header': ('CA', 'FL', 'TX', 'KS', 'MO', 'OR')}, r'Tax_Tables!F282 must hold OR'),
                               ({'header': ('CA', 'FL', 'TX', 'KS', 'OR', 'NV')}, r'Tax_Tables!G282 must hold MO'),
                               ({'header_formula': True}, r'Tax_Tables!B282 must hold CA')):
            with self.subTest(flags=flags), TemporaryDirectory() as temporary:
                candidate = Path(temporary) / 'changed.xlsx'
                stage(candidate, **flags)
                with self.assertRaisesRegex(ValueError, message):
                    verify_layout(candidate)

    def test_rejects_prepared_slots_and_banks_independently(self) -> None:
        """Catch each legacy Missouri feature even if all other controls match."""
        for flags, message in (({'fixed_missouri': True}, r'Plan Inputs!D9'),
                               ({'mounted': True}, 'prepared Missouri worksheet bank'),
                               ({'trial_state': 'D136'}, r'Trial_Inputs!B136'),
                               ({'locked': True}, r'Plan Inputs!F10 must be editable'),
                               ({'one_slot': True}, r'Plan Inputs!B4 must accept scenario'),
                               ({'hidden': True}, 'Plan Inputs must be visible'),
                               ({'hidden_row': True}, r'Plan Inputs!D9 must be visible'),
                               ({'merged': True}, r'Plan Inputs!E9 must be visible')):
            with self.subTest(flags=flags), TemporaryDirectory() as temporary:
                candidate = Path(temporary) / 'changed.xlsx'
                stage(candidate, **flags)
                with self.assertRaisesRegex(ValueError, message):
                    verify_layout(candidate)

    def test_ignores_unlocking_that_the_format_does_not_apply(self) -> None:
        """A locked sheet cannot rely on a protection property marked inactive."""
        with TemporaryDirectory() as temporary:
            original = Path(temporary) / 'shared.xlsx'
            changed = Path(temporary) / 'inactive-unlock.xlsx'
            stage(original)
            with ZipFile(original) as source, ZipFile(changed, 'w') as archive:
                for entry in source.infolist():
                    value = source.read(entry)
                    if entry.filename == 'xl/styles.xml':
                        self.assertIn(b'applyProtection="1"', value)
                        value = value.replace(b'applyProtection="1"', b'applyProtection="0"')
                    archive.writestr(entry, value)
            with self.assertRaisesRegex(ValueError, r'Plan Inputs!B4 must be editable'):
                verify_layout(changed)
