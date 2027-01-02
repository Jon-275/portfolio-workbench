"""Exercise the matched six-state matrix through its normal staging entry point."""

from json import dumps
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch
from zipfile import BadZipFile, ZipFile

from lxml import etree
from openpyxl import load_workbook
from openpyxl.styles import Protection

import fund_layout
import input_order
from six_state_release_matrix import (
    CASES, case_route, checked_matrix, digest, independent_result, stage, write_json,
)
from test_risk_shared_state_editable_layout import stage as stage_editor
from xlsx_read import MAIN, q, sheet_parts


ORDINARY_CONTROL_ROWS = {
    8: 62, 10: 67, 13: .03, 14: .02, 15: 1, 16: 2, 28: 1, 29: 2015, 31: 0, 34: 0,
    38: 12000, 39: 2030, 40: 5, 41: .04, 45: 68, 46: 0, 47: 0, 48: 1, 52: 0,
    53: 105, 54: 999, 58: 999, 59: 0, 60: 0, 61: .20, 67: 75, 68: 0, 93: 0, 94: 0, 95: 126, 96: 126,
    97: 1, 98: 1, 101: 0, 116: 0, 117: 0, 122: -1, 123: -1, 127: 0, 128: 0,
}
OWN = fund_layout.OWN_ROWS[0]
RISK_STRESSES = (-.20, -.18, -.16, -.14, -.12, -.10, -.08, -.06, -.04, -.02, 0, .03, .06)
PROFILE_WEIGHTS = ((.45, .25, .25, .05, 0), (.35, .20, .35, .10, 0), (.25, .15, .35, .25, 0))


def synthetic_candidate(path: Path) -> None:
    """Supply the physical inputs that ordinary shared qualification compares."""
    baseline = path.with_suffix('.xlsx')
    stage_editor(baseline)
    book = load_workbook(baseline)
    plan = book['Plan Inputs']
    plan[input_order.ENTRIES['B130']] = 2026
    plan[input_order.ENTRIES['B131']] = 0
    plan[input_order.ENTRIES['B132']] = .02
    for column in 'DEF':
        controls = input_order.fixture_entries({f'{column}{row}': value for row, value in ORDINARY_CONTROL_ROWS.items()})
        for address, value in controls.items():
            cell = plan[address]
            cell.value = value
            cell.protection = Protection(locked=False)
    plan[input_order.ENTRIES['C75']].protection = Protection(locked=False)
    risk = book.create_sheet('Risk_Settings')
    for row, value in (
        (5, 5), (6, .8), (7, .15), (8, .3), (9, 1), *enumerate(RISK_STRESSES, 14),
        (31, 1), (32, 1), (33, .015), (34, .5), (35, -.02), (36, .1),
    ):
        risk[f'B{row}'] = value
    plan_sheet, fund_sheet = (book.create_sheet(name) for name in (fund_layout.ASSET_SHEET, fund_layout.FUND_SHEET))
    fund_sheet['D5'] = .07
    for row in fund_layout.PLAN_ROWS:
        plan_sheet[f'A{row}'] = None
    for place, (figures, shocked) in enumerate(zip(
            ((.06, .16, 0, .015), (.055, .18, 0, .018), (.04, .07, .025, 0), (.025, .005, .025, 0), (.05, .12, .005, .01)),
            'YYNNN', strict=True)):
        row, name = OWN + place, f'CLASS{place + 1}'
        plan_sheet[f'A{fund_layout.PLAN_ROWS[place]}'] = name
        for letter, value in zip('ABDEFGHMNOP', (name, f'Fictional asset class {place + 1}', figures[0], 0, *figures[1:], shocked,
                                                 'VTI', 0, 'N'), strict=True):
            fund_sheet[f'{letter}{row}'] = value
    for first_row, weights in zip(fund_layout.MIX_ROWS, PROFILE_WEIGHTS, strict=True):
        for row, weight in enumerate(weights, first_row):
            for column in fund_layout.ACCOUNT_COLUMNS:
                plan_sheet[f'{column}{row}'] = weight
    trial = book.create_sheet('Risk_Trials')
    trial['B3'] = 0
    for sheet, addresses in ((risk, ('B14', 'B29', 'B30', 'B32')), (fund_sheet, (f'B{OWN}', f'D{OWN}', f'O{OWN}')),
                             (trial, ('B3',))):
        sheet.protection.sheet = True
        for address in addresses:
            sheet[address].protection = Protection(locked=False)
    for column in 'DEF':
        for row in (9, 11, 12, 25, 26, 27, 30, 32, 33, 35, 36, 37, 42, 43, 44, 51, 90, 91, 92, 126, 138):
            plan[input_order.ENTRIES[f'{column}{row}']].protection = Protection(locked=False)
    book.save(path)
    book.close()


def specification(candidate: Path) -> dict:
    """Use one household per profile, including a cross-slot comparison."""
    cases = {}
    for name in CASES:
        state, profile = name.split('-')
        slot = 2 if state == 'mo' else 3
        column = 'DEF'[slot - 1]
        if profile == 'joint':
            household = {
                9: 60, 11: 2, 12: 150000, 25: 140000, 26: 240000, 27: 60000, 30: 50000,
                32: 9000, 33: 3200, 35: 6000, 36: 76000, 37: 84000, 42: 14000, 43: 12000,
                44: 48000, 51: 100000, 90: .7, 91: .6, 92: 2015, 126: .6,
            }
        else:
            household = {
                11: 1, 12: 96000, 25: 80000, 26: 110000, 27: 26000, 30: 18000,
                32: 6000, 33: 2000, 35: 3000, 36: 52000, 37: 54000, 42: 8000, 43: 6000,
                44: 30000, 51: 60000, 90: 1, 91: 1, 126: 1,
            }
        cases[name] = {
            'slot': slot,
            'verify': ['comparison', '{saved}'],
            'overrides': {'Plan Inputs': input_order.fixture_entries({f'{column}{row}': value for row, value in household.items()})},
        }
    return {'fixture_mode': 'shared-state-v1', 'candidate_sha256': digest(candidate), 'seed': 2026, 'cases': cases}


class MatchedMatrixInputsTests(TestCase):
    def test_complete_receipts_refuse_a_different_tape_for_one_state(self) -> None:
        """Compare the recorded tapes even when each individual receipt is complete."""
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            candidate = root / 'candidate.xlsm'
            bundle = root / 'bundle'
            synthetic_candidate(candidate)
            spec = specification(candidate)
            write_json(root / 'spec.json', spec)
            with patch('six_state_release_matrix.check_native_package'):
                stage(candidate, root / 'spec.json', bundle)
            for name in CASES:
                run = bundle / name
                slot = spec['cases'][name]['slot']
                state, profile = case_route(name)
                result = {'outcomes': 2033, 'ranked_histories': 3, 'compared_fields': 595823,
                          'base_years': 43, 'base_compared_fields': 4200, 'return_tape_sha256': 'a' * 64,
                          'inflation_tape_sha256': ('c' if name == 'or-single' else 'b') * 64}
                for file in ('first.xlsm', 'stale.xlsm', 'reopened.xlsm', 'native.json'):
                    (run / file).write_text(f'{name} {file}', encoding='utf-8')
                native = '\n'.join(map(str, (slot, state, profile, 1000, 2026, 'current', 'complete', 2033, 1, 2, 3))) + '\n'
                for file in ('before.txt', 'reopened.txt'):
                    (run / file).write_text(native, encoding='utf-8')
                (run / 'financial-audit.txt').write_text(dumps(result), encoding='utf-8')
                write_json(run / 'evidence.json', {
                    'case': name, 'candidate_sha256': spec['candidate_sha256'],
                    'spec_sha256': digest(bundle / 'spec.json'), 'seed': 2026, 'pairs': 1000, 'stresses': 33,
                    'outcomes': 2033, 'slot': slot, 'excel_build': 'synthetic', 'ranked_ids': [1, 2, 3],
                    'independent': result,
                    'artifact_sha256': {file.name: digest(file) for file in run.iterdir()},
                })
            with self.assertRaises(BadZipFile):
                checked_matrix(bundle)
            with (patch('six_state_release_matrix.verify_batch', return_value=(1, 2, 3)),
                  patch('six_state_release_matrix.verify_stale_transition') as transition):
                with self.assertRaisesRegex(ValueError, 'Single.*different inflation tapes'):
                    checked_matrix(bundle)
            self.assertEqual(transition.call_count, len(CASES))

    def test_compares_text_by_its_value_after_physical_reencoding(self) -> None:
        """Excel shared text and staged inline text represent the same entry."""
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            original, candidate = (root / f'{name}.xlsm' for name in ('original', 'candidate'))
            synthetic_candidate(original)
            address = f'B{OWN}'
            with ZipFile(original) as source, ZipFile(candidate, 'w') as output:
                sheet = sheet_parts(source)['Fund_List']
                for part in source.infolist():
                    value = source.read(part)
                    if part.filename == sheet:
                        editor = etree.fromstring(value)
                        cell = editor.find(f'.//{q("c")}[@r="{address}"]')
                        cell.remove(cell.find(q('is')))
                        cell.set('t', 's')
                        etree.SubElement(cell, q('v')).text = '0'
                        value = etree.tostring(editor)
                    output.writestr(part, value)
                output.writestr('xl/sharedStrings.xml', f'<sst xmlns="{MAIN}"><si><t>Fictional asset class 1</t></si></sst>')
            spec = specification(candidate)
            spec['cases']['or-single']['overrides']['Fund_List'] = {address: 'Fictional asset class 1'}
            write_json(root / 'spec.json', spec)
            with patch('six_state_release_matrix.check_native_package'):
                stage(candidate, root / 'spec.json', root / 'bundle')
            self.assertTrue((root / 'bundle' / 'or-single' / 'input.xlsm').exists())

    def test_rejects_editing_a_protected_literal(self) -> None:
        """Do not let staging replace a locked literal on an editor sheet."""
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            candidate = root / 'candidate.xlsm'
            synthetic_candidate(candidate)
            spec = specification(candidate)
            spec['cases']['mo-joint']['overrides']['Fund_List'] = {'D5': .06}
            write_json(root / 'spec.json', spec)
            with patch('six_state_release_matrix.check_native_package'), self.assertRaisesRegex(
                ValueError, r'mo-joint.*Fund_List!D5.*editable'
            ):
                stage(candidate, root / 'spec.json', root / 'bundle')
            self.assertFalse((root / 'bundle').exists())

    def test_matches_an_empty_entry_saved_as_text_or_as_a_blank_cell(self) -> None:
        """One-time expense and Medicare inputs treat either empty form as blank."""
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            candidate = root / 'candidate.xlsm'
            synthetic_candidate(candidate)
            spec = specification(candidate)
            column = 'DEF'[spec['cases']['or-single']['slot'] - 1]
            spec['cases']['or-single']['overrides']['Plan Inputs'].update({
                input_order.ENTRIES['C75']: '',
                input_order.ENTRIES[f'{column}138']: '',
            })
            spec_file = root / 'spec.json'
            write_json(spec_file, spec)
            with patch('six_state_release_matrix.check_native_package'):
                stage(candidate, spec_file, root / 'bundle')
            self.assertTrue((root / 'bundle' / 'or-single' / 'input.xlsm').is_file())

    def test_shared_evidence_requires_the_independent_full_base(self) -> None:
        """Require the 43 cash years as well as complete saved trial coverage."""
        result = {'outcomes': 2033, 'ranked_histories': 3, 'compared_fields': 595823}
        with self.assertRaisesRegex(ValueError, 'all 43 years'):
            independent_result(dumps(result))
        result.update(base_years=43, base_compared_fields=4200)
        with self.assertRaisesRegex(ValueError, 'return and inflation tapes'):
            independent_result(dumps(result))
        result.update(return_tape_sha256='a' * 64, inflation_tape_sha256='b' * 64)
        self.assertEqual(independent_result(dumps(result)), result)

    def test_no_receipt_carries_a_walk_count(self) -> None:
        """Unit K-5g: the matrix, the verifier and the Mac comparison neither write nor require the walk's count."""
        import six_state_release_matrix as matrix
        for name in ('WALK_COUNT', 'without_walk_count'):
            self.assertFalse(hasattr(matrix, name), name)
        tests = Path(__file__).resolve().parent
        for name in ('six_state_release_matrix.py', 'shared_state_verify.py', 'multi_state_native_acceptance.py'):
            self.assertNotIn('known_walk', (tests / name).read_text(), name)

    def test_stages_matched_inputs_across_different_slots(self) -> None:
        """Compare the selected scenario and keep legitimate state facts available."""
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            candidate = root / 'candidate.xlsm'
            synthetic_candidate(candidate)
            spec = root / 'spec.json'
            write_json(spec, specification(candidate))
            with patch('six_state_release_matrix.check_native_package'):
                stage(candidate, spec, root / 'bundle')
            self.assertTrue((root / 'bundle' / 'mo-joint' / 'input.xlsm').is_file())

    def test_refuses_changes_to_effective_common_inputs_before_staging(self) -> None:
        """Catch a state-specific change, a shortened plan, and a modified market tape."""
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            candidate = root / 'candidate.xlsm'
            synthetic_candidate(candidate)
            for tab, address, value in (('Plan Inputs', input_order.ENTRIES['F13'], .04),
                                        ('Plan Inputs', input_order.ENTRIES['F53'], 95),
                                        ('Risk_Settings', 'B32', 0),
                                        ('Fund_List', f'D{OWN}', .07)):
                with self.subTest(tab=tab, address=address):
                    spec = specification(candidate)
                    spec['cases']['or-single']['overrides'].setdefault(tab, {})[address] = value
                    spec_file = root / f'{address}.json'
                    write_json(spec_file, spec)
                    with patch('six_state_release_matrix.check_native_package'), self.assertRaisesRegex(
                        ValueError, rf'or-single.*{tab}!{address}'
                    ):
                        stage(candidate, spec_file, root / 'bundle')
                    self.assertFalse((root / 'bundle').exists())

    def test_rejects_a_uniform_but_unapproved_retirement_age(self) -> None:
        """Matching inputs still need to reflect the approved ordinary plans."""
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            candidate = root / 'candidate.xlsm'
            synthetic_candidate(candidate)
            spec = specification(candidate)
            for case in spec['cases'].values():
                column = 'DEF'[case['slot'] - 1]
                case['overrides']['Plan Inputs'][input_order.ENTRIES[f'{column}10']] = 64
            write_json(root / 'spec.json', spec)
            with patch('six_state_release_matrix.check_native_package'), self.assertRaisesRegex(
                ValueError, 'ca-single.*Plan Inputs.*approved ordinary matrix'
            ):
                stage(candidate, root / 'spec.json', root / 'bundle')
            self.assertFalse((root / 'bundle').exists())

    def test_rejects_uniform_unapproved_savings_housing_and_market_inputs(self) -> None:
        """Matching across states cannot qualify a changed common assumption."""
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            candidate = root / 'candidate.xlsm'
            synthetic_candidate(candidate)
            for sheet, target, value in (
                ('Plan Inputs', 32, 0),
                ('Plan Inputs', 40, 12),
                ('Plan Inputs', 61, 0),
                ('Plan Inputs', 97, 2),
                ('Plan Inputs', 101, 1),
                ('Plan Inputs', 138, 2025),
                ('Fund_List', f'O{OWN}', .15),
                ('Risk_Settings', 'B14', -.30),
            ):
                with self.subTest(sheet=sheet, target=target):
                    spec = specification(candidate)
                    for case in spec['cases'].values():
                        column = 'DEF'[case['slot'] - 1]
                        address = input_order.ENTRIES[f'{column}{target}'] if isinstance(target, int) else target
                        case['overrides'].setdefault(sheet, {})[address] = value
                    spec_file = root / f'wrong-{target}.json'
                    bundle = root / f'bundle-{target}'
                    write_json(spec_file, spec)
                    with patch('six_state_release_matrix.check_native_package'), self.assertRaisesRegex(
                        ValueError, rf'ca-single.*{sheet}.*approved ordinary matrix'
                    ):
                        stage(candidate, spec_file, bundle)
                    self.assertFalse(bundle.exists())
