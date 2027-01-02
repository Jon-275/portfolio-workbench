"""Hold the phase 2 and phase 3 fixtures to the Python engine on the engine build (cutover unit K9-2).

The fixtures were written for the v1.7 formula workbook and recalculated in Calc. The default
build is now the engine workbook, whose ledgers are the Python engine's rows, so each case's
entries are laid over the fresh engine build's own and priced in Python.

- ``FixturesOnPython`` needs no office application. Every ledger expectation of every case is
  held to ``ledger_view.written_view`` within a cent. A case the engine prices differently
  is in ``MOVED`` with its rule and holds in full under that rule. A case whose entries the
  reader refuses is in ``REFUSED`` with the cell it names. The counts are pinned, so no case
  and no expectation is left out without being counted.
- ``Fixture``: the formula fixture is the frozen v1.7.0 publication and builds nothing, and no
  banner sits under a merged range.
- ``ReportsFromValues`` needs Calc. The cases the release workflow names keep their
  report-sheet expectations on a copy with the Python rows written and the reports recalculated.
"""

from __future__ import annotations

from collections.abc import Callable, Iterable, Mapping
from contextlib import AbstractContextManager, nullcontext
from hashlib import sha256
import json
import os
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from typing import Any
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree
from openpyxl import Workbook as NewWorkbook
from openpyxl.utils.cell import range_boundaries

import base_population
import candidate_layout
import conversion_layout
import conversion_reference
import engine_candidate
import engine_context
import engine_parity as parity
import example_values
import fresh_risk_fixture
import fund_overlay
import h2_undone
import input_order
import ledger_fields
from risk_engine import ledger_view
from risk_engine.plan_inputs import load_plan_inputs
from risk_engine.scenario import ScenarioError
import v170_surcharge
from workbook_cent_requests import cent_run
from workbook_formulas import FormulaView
from workbook_recalc import recalculate
import xlsx_acceptance
from xlsx_read import Workbook, sheet_parts
from xlsx_values import write_values

Case = dict[str, Any]
Entries = dict[str, dict[str, Any]]
TESTS = Path(__file__).parent
FIXTURES: dict[int, dict[str, Any]] = {
    phase: json.loads((TESTS / f'phase{phase}-fixtures.json').read_text()) for phase in (2, 3)}
LEDGERS = frozenset(candidate_layout.RELEASE_SHEETS)
TOLERANCE = 0.01
X = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'

# A v1.7 rule put back in the running engine for the length of a block.
ENGINE_RULES: dict[str, Callable[[], AbstractContextManager[None]]] = {
    # The formula workbook asked for each year's draw to the cent; the engine asks in whole dollars,
    # so a grossed-up draw and what follows from it differ by less than a dollar.
    'cent': cent_run,
    # Before H2 a year taxed the income of the whole opening brokerage value, whatever a sale took.
    'h2 undone': h2_undone.undone,
    # The cases that need both dated returns (ENTRY_RULES) expect the 2026 Medicare surcharge of v1.7.0. Since cp5-h5a the
    # engine prices 2027 from the published 2027 table: a joint income of 220,000 is above 218,000 and not above 224,000.
    'returns': v170_surcharge.undone,
}
# Entries the release asks for that the fixtures do not give; a case's own entries still win.
ENTRY_RULES: dict[str, Entries] = {
    # The case names no state. Its formula check ran only on the California-only test workbook
    # (california_policy_parity); the release opens on Texas.
    'california': {'Inputs': {'D136': 'CA'}},
    # The fixtures zero California's rates in Tax_Tables B160:B168. The v1.7 formulas read those
    # rows for a joint return too; the engine reads a joint return's own rows, B30:B38.
    'joint rates': {'Tax_Tables': {f'B{row}': 0 for row in range(30, 39)}},
    # A household that reaches Medicare needs both dated returns: status, tax year and income.
    'returns': {'Inputs': {'D138': 'MFJ', 'D140': 2025, 'D139': 'MFJ', 'D141': 2026, 'D123': 0}},
    # v1.7.0 let the HSA pay every healthcare cost of a yearly budget. Since cp5-c1 it pays the shares a person enters.
    'hsa shares': {'Inputs': {'D144': 1, 'D145': 1}},
    # Since cp5-m1 a person of 65 or over has a deduction of up to 6,000 until 2028, more than the whole forced withdrawal of 3,577.24.
    # The cases expect its tax of 20%, so here the deduction ends before the first plan year.
    'senior deduction': {'Tax_Tables': {'B512': 2025}},
}
MOVED: dict[str, str] = {
    'grossup_crosses_progressive_bracket': 'cent',
    'realized_gain_grossup': 'cent',
    'health_aca_eligible_draw_funds_when_maximum_draw_fails': 'cent',
    'health_funding_resolves_133_percent_credit_discontinuity': 'cent',
    'federal_and_california_opening_carryforwards_stay_separate': 'cent',
    'liquidated_brokerage_reopens_with_only_the_new_deposit_basis': 'h2 undone',
    'california_senior_credit_and_phaseout_use_federal_agi': 'california',
    'scenario_selector_uses_active_cash_controls': 'joint rates',
    'hsa_covers_eligible_healthcare_once': 'hsa shares',
    'health_mixed_medicare_and_marketplace': 'returns',
    'health_irmaa_prior_return_filing_status': 'returns',
    'health_hsa_owner_under65_excludes_spouse_medicare': 'returns',
    'health_missing_spouse_only_benchmark_blocks_decision': 'returns',
    'rmd_reinvests_only_net_cash': 'senior deduction',
    'rmd_uses_spouse_owners_age': 'senior deduction',
}
# The cell the reader names when it refuses a case, and the entry rule the case is read under.
REFUSED: dict[str, tuple[str, str | None]] = {
    'invalid_age126': ('D53', None),
    'one_time_expense_instruction_row_requires_review': ('B83:C83', None),
    'report_explains_missing_retirement_age': ('D10', None),
    'report_explains_missing_retirement_spending': ('D37', None),
    'health_missing_medicare_lookback_blocks_decision': ('D122', 'returns'),
}
# What the reader says at each cell, so a refusal for another reason at the same cell is not taken for this one.
REASONS = {
    'D53': 'integer outside the supported range.', 'B83:C83': 'move one-time expenses to rows 75–82.',
    'D10': 'expected a finite number.', 'D37': 'expected a finite number.',
    'D122': 'Enter Medicare income for the return before the opening year on Plan Inputs row 49.',
}
# A past return is refused at the cell a person sees (cp5-h5b).
PLACES = {'D122': 'Plan Inputs!D49'}
# The phase 2 cases the release workflow recalculated on the formula workbook (workbook-checks.yml).
WORKFLOW_CASES = (
    'full_horizon_to125_dashboard', 'late_shortfall_reaches_dashboard', 'report_explains_missing_retirement_age',
    'invalid_age126', 'targeting_aca_cliff_preserves_earliest_fundable_branch',
    'wage_growth_includes_inflation_and_stops_at_retirement', 'hsa_uses_its_own_mix_in_both_stages',
    'working_year_cost_uses_roth_ira_basis', 'partial_roth_basis_leaves_visible_spending_obligation',
    'unpaid_spending_rolls_forward_without_double_counting', 'later_cash_repays_prior_spending_before_deposits',
    'confirmed_qualified_workplace_roth_available_while_working', 'legacy_medical_surcharge_allows_negative_joint_magi',
    'legacy_medical_surcharge_allows_negative_single_magi', 'complete_brokerage_liquidation_removes_its_cost_basis',
    'partial_brokerage_sale_retains_only_its_share_of_investment_income',
    'liquidated_brokerage_reopens_with_only_the_new_deposit_basis', 'unsold_brokerage_retains_income_and_new_deposits',
    'social_security_does_not_fall_after_claim_during_deflation', 'existing_social_security_benefit_keeps_its_opening_level',
    'scenario_selector_uses_active_cash_controls',
)
# The comparison sheets show the engine's comparison, which only Calculate plan writes.
COMPARISON = ('Income_Targeting', 'Conversion Detail')
COMPARISON_CASE = 'targeting_aca_cliff_preserves_earliest_fundable_branch'


def cases(phase: int) -> dict[str, Case]:
    """A phase's cases by name."""
    return {case['name']: case for case in FIXTURES[phase]['cases']}


def sheet_of(rule: Mapping[str, Any]) -> str:
    """The sheet an expectation reads."""
    return rule['cell'].rsplit('!', 1)[0] if 'cell' in rule else rule.get('sheet', 'Projection')


def ledger_expectations(case: Case) -> list[dict[str, Any]]:
    """A case's expectations of the five ledgers the engine writes."""
    return [rule for rule in case['expects'] if sheet_of(rule) in LEDGERS]


def report_expectations(case: Case) -> list[dict[str, Any]]:
    """A case's expectations of every other sheet."""
    return [rule for rule in case['expects'] if sheet_of(rule) not in LEDGERS]


def entries(book: Path, phase: int, case: Case, rule: str | None = None) -> Entries:
    """A case's entries as ``xlsx_acceptance.run_case`` selects them, routed to the ordered editor.

    The shared entries come first, then an entry rule's, then the case's own; the Joint
    profile and the case's state are chosen by the acceptance runner's own two functions.
    The fixtures hold the five asset classes of v1.8.0, which a new build takes as funds.
    """
    shared, extra, own = FIXTURES[phase]['common_overrides'], ENTRY_RULES.get(rule or '', {}), case['overrides']
    merged = {sheet: {**shared.get(sheet, {}), **extra.get(sheet, {}), **own.get(sheet, {})}
              for sheet in shared.keys() | extra.keys() | own.keys()}
    inputs = merged.setdefault('Inputs', {})
    for address, value in xlsx_acceptance.joint_fixture_selection(book).items():
        inputs.setdefault(address, value)
    if 'state_jurisdiction' in case:
        xlsx_acceptance.select_fixture_state(book, merged, case['state_jurisdiction'])
    return fund_overlay.with_classes(input_order.route_entries(merged, ordered=True, held=input_order.EXAMPLE_ENTRIES))


def price(book: Path, phase: int, case: Case, rule: str | None = None) -> ledger_view.View:
    """Price a case's entries on the engine build's own, under a rule when one is named."""
    inputs = load_plan_inputs(book, overrides=entries(book, phase, case, rule))
    with ENGINE_RULES.get(rule or '', nullcontext)():
        return base_population.price(inputs)[0]


# Where each ledger address of the fixtures, which name the v1.7.0 workbook's cells, is written now.
WRITTEN_AT = {(item.sheet, item.column): (item.field.sheet, item.field.column) for item in ledger_fields.v170()}


class WrittenSheet:
    """One ledger of the engine's written view, read by address as the acceptance runner reads a worksheet."""

    max_row = ledger_view.LAST_ROW

    def __init__(self, title: str, cells: Mapping[ledger_view.Key, ledger_view.Value]) -> None:
        """Hold the sheet's name and the view's cells."""
        self.title, self.cells = title, cells

    def __getitem__(self, address: str) -> SimpleNamespace:
        """The value now written for a v1.7.0 address such as ``AV6``."""
        place = re.fullmatch(r'([A-Z]+)(\d+)', address)
        if place is None:
            raise KeyError(address)
        sheet, column = WRITTEN_AT[self.title, place[1]]
        return SimpleNamespace(value=self.cells[sheet, int(place[2]), column])


class Written:
    """The engine's written view, read as ``xlsx_acceptance.check_condition`` reads a recalculated workbook."""

    parts: tuple[str, ...] = ()

    def __init__(self, cells: Mapping[ledger_view.Key, ledger_view.Value]) -> None:
        """Hold the view's cells."""
        self.cells = cells

    def __getitem__(self, sheet: str) -> WrittenSheet:
        """One ledger of the view."""
        return WrittenSheet(sheet, self.cells)


def unmet(view: ledger_view.View, case: Case) -> list[str]:
    """The ledger expectations a written view does not meet, in the acceptance runner's own words."""
    found = []
    for rule in ledger_expectations(case):
        try:
            xlsx_acceptance.check_condition(Written(view.cells), rule, TOLERANCE)
        except AssertionError as error:
            found.append(str(error))
    return found


def written_value(view: ledger_view.View, rule: Mapping[str, Any]) -> ledger_view.Value:
    """The written value an expectation reads."""
    book = Written(view.cells)
    return xlsx_acceptance.cell_value(book, rule['cell']) if 'cell' in rule else xlsx_acceptance.row_value(book, rule)


class FixturesOnPython(unittest.TestCase):
    """Every ledger expectation of the phase fixtures, on the Python engine's written rows."""

    book: Path

    @classmethod
    def setUpClass(cls) -> None:
        """Read the fresh engine build."""
        cls.book = fresh_risk_fixture.fresh_risk_workbook()

    def test_phase3_ledger_expectations(self) -> None:
        """The one phase 3 case holds as written: 41 ledger expectations."""
        (name, case), = cases(3).items()
        self.assertEqual(unmet(price(self.book, 3, case), case), [], name)
        self.assertEqual((len(ledger_expectations(case)), len(report_expectations(case))), (41, 1))

    def test_phase2_ledger_expectations(self) -> None:
        """73 of the 93 cases hold as written; the 15 moved and 5 refused cases are counted beside them."""
        every = cases(2)
        self.assertFalse(MOVED.keys() & REFUSED.keys())
        self.assertLessEqual(MOVED.keys() | REFUSED.keys(), every.keys())
        as_written = [name for name in every if name not in MOVED and name not in REFUSED]
        for name in as_written:
            with self.subTest(case=name):
                self.assertEqual(unmet(price(self.book, 2, every[name]), every[name]), [])

        def count(names: Iterable[str]) -> int:
            """The ledger expectations of the named cases."""
            return sum(len(ledger_expectations(every[name])) for name in names)

        self.assertEqual((len(every), len(as_written), len(MOVED), len(REFUSED)), (93, 73, 15, 5))
        # 427 ledger expectations: 337 held as written and 88 under a named rule. The other 2 belong to refused
        # cases, which have no rows to read: the blank opening age of invalid_age126 and the healthcare status
        # of health_missing_medicare_lookback_blocks_decision.
        self.assertEqual((count(as_written), count(MOVED), count(REFUSED)), (337, 88, 2))

    def test_moved_cases_hold_under_the_named_rule(self) -> None:
        """Each moved case holds in full under its rule and not without it; a cent case moves by under a dollar."""
        every = cases(2)
        self.assertEqual(set(MOVED.values()), ENGINE_RULES.keys() | ENTRY_RULES.keys())
        for name, rule in MOVED.items():
            with self.subTest(case=name, rule=rule):
                case = every[name]
                ruled = price(self.book, 2, case, rule)
                self.assertEqual(unmet(ruled, case), [])
                try:
                    walked = price(self.book, 2, case)
                except ScenarioError:
                    self.assertIn(rule, ENTRY_RULES)
                    continue
                self.assertNotEqual(unmet(walked, case), [], 'the case holds as written: take it out of MOVED')
                if rule == 'cent':
                    for expected in ledger_expectations(case):
                        old, new = written_value(ruled, expected), written_value(walked, expected)
                        if isinstance(old, float) and isinstance(new, float):
                            self.assertLess(abs(old - new), 1.0, expected)

    def test_invalid_inputs_are_refused_by_cell(self) -> None:
        """The reader refuses each invalid case at the cell the case is about."""
        every = cases(2)
        for name, (cell, rule) in REFUSED.items():
            with self.subTest(case=name), self.assertRaisesRegex(
                    ScenarioError, '^' + re.escape(f'{PLACES.get(cell, f"Inputs!{cell}")}: {REASONS[cell]}') + '$'):
                load_plan_inputs(self.book, overrides=entries(self.book, 2, every[name], rule))

    def test_comparison_expectations_on_the_python_reference(self) -> None:
        """The workflow's comparison case holds on the Python conversion reference: 11 cells.

        Income_Targeting shows row 59 of Conversion Detail and the custom result of row 57
        (``conversion_layout``). Only Calculate plan writes those rows, so the expectations are
        read from the reference the rows are compared with (``conversion_reference``).
        """
        case = cases(2)[COMPARISON_CASE]
        routed = entries(self.book, 2, case)
        age, amount, limit = (float(routed['Income_Targeting'].get(address, default)) for address, default
                              in zip(conversion_layout.SETTINGS, conversion_reference.DEFAULT, strict=True))
        detail = conversion_reference.detail_cells(load_plan_inputs(self.book, overrides=routed), (age, amount, limit))
        summary = {f'{column}{row}': f'{source}59'
                   for column, letters in zip('BCD', ('ABCDEF', 'GHIJKL', 'MNOPQR'), strict=True)
                   for row, source in enumerate(letters, 24)} | {'C31': 'C57'}
        for address, source in summary.items():
            self.assertIn(f"'{conversion_reference.DETAIL}'!${source[0]}${source[1:]}", conversion_layout._summary()[address])
        expectations = report_expectations(case)
        self.assertEqual(len(expectations), 11)
        self.assertEqual(detail[conversion_reference.DETAIL, 'H58'], 4, 'the custom result is shown only for code 4')
        for rule in expectations:
            sheet, address = rule['cell'].rsplit('!', 1)
            self.assertIn(sheet, COMPARISON)
            shown = detail[conversion_reference.DETAIL, summary[address] if sheet == 'Income_Targeting' else address]
            with self.subTest(cell=rule['cell']):
                xlsx_acceptance.check_condition(Shown({sheet: {address: SimpleNamespace(value=shown)}}), rule, TOLERANCE)


class Shown:
    """A few shown cells, read as ``xlsx_acceptance.check_condition`` reads a workbook."""

    parts: tuple[str, ...] = ()

    def __init__(self, sheets: Mapping[str, Mapping[str, SimpleNamespace]]) -> None:
        """Hold the cells by sheet."""
        self.sheets = sheets

    def __getitem__(self, sheet: str) -> Mapping[str, SimpleNamespace]:
        """The cells of one sheet."""
        return self.sheets[sheet]


class Fixture(unittest.TestCase):
    """The two fixtures the remaining formula checks and every engine check read."""

    def test_formula_fixture_is_the_frozen_publication(self) -> None:
        """The test record survives the release change without a rebuild or a second tracked workbook."""
        fixture = fresh_risk_fixture
        read = fixture.published_workbook.__wrapped__
        original = read()
        data = original.read_bytes()
        self.assertEqual(sha256(data).hexdigest(), fixture.FORMULA_SHA256)
        self.assertEqual(fixture.FORMULA_SHA256[:8], '046192e0')
        with TemporaryDirectory() as folder, patch.dict(os.environ):
            path = Path(folder) / original.name
            path.write_bytes(data)
            with patch.object(fixture, 'FORMULA_PUBLICATION', path):
                with patch.object(fixture.subprocess, 'run', side_effect=AssertionError('Unexpected process')):
                    self.assertEqual(read(), path)
                path.write_bytes(b'new release')
                historical = read()
                self.assertEqual(historical.read_bytes(), data)
                self.assertNotEqual(historical.parent, path.parent)
                self.assertEqual(path.read_bytes(), b'new release')
                with patch.object(fixture.subprocess, 'run', return_value=SimpleNamespace(returncode=1)), \
                        self.assertRaisesRegex(ValueError, 'unavailable'):
                    read()
                with patch.object(fixture.subprocess, 'run', return_value=SimpleNamespace(returncode=0, stdout=b'other')), \
                        self.assertRaisesRegex(ValueError, 'is not the v1.7.0 publication'):
                    read()
            os.environ[fixture.FORMULA_ENVIRONMENT] = str(path)
            with self.assertRaisesRegex(ValueError, 'is not the v1.7.0 publication'):
                fixture.fresh_formula_workbook.__wrapped__()
            os.environ[fixture.FORMULA_ENVIRONMENT] = str(historical)
            self.assertEqual(fixture.fresh_formula_workbook.__wrapped__(), historical)

            # A local checkout cannot fetch. Hosted setup may request only the pinned
            # commit in a shallow checkout, and must verify the resulting bytes.
            import prepare_history
            missing = SimpleNamespace(returncode=1)
            present = SimpleNamespace(returncode=0, stdout=data)
            with patch('subprocess.run', return_value=missing) as git, self.assertRaisesRegex(ValueError, 'Missing'):
                prepare_history.prepare(Path(folder))
            self.assertEqual(git.call_count, 1)
            with patch('subprocess.check_output', return_value=b'true\n'), \
                    patch('subprocess.run', side_effect=[missing, None, present]) as git:
                prepare_history.prepare(Path(folder), hosted=True)
            self.assertEqual(git.call_args_list[1].args[0],
                             ['git', 'fetch', '--no-tags', '--no-write-fetch-head', '--depth=1', 'origin',
                              fixture.FORMULA_COMMIT])
            with patch('subprocess.run', return_value=SimpleNamespace(returncode=0, stdout=b'wrong')) as git, \
                    self.assertRaisesRegex(ValueError, 'incorrect'):
                prepare_history.prepare(Path(folder), hosted=True)
            self.assertEqual(git.call_count, 1)

    def test_banner_is_not_under_a_merge(self) -> None:
        """The banner sits in B1 beside the title on every sheet: a title merge across row 1 is cut back to A1."""
        with TemporaryDirectory() as folder:
            draft = Path(folder) / 'draft.xlsx'
            book = NewWorkbook()
            sheet = book.active
            sheet.title = 'Planning Metrics'
            sheet['A1'], sheet['E1'] = 'Planning metrics', 'Open Summary'
            sheet.merge_cells('A1:C1')
            sheet.merge_cells('A2:C2')
            other = book.create_sheet('Other')
            other['A1'], other['B1'], other['F1'] = 'Title', 'Kept', 'Links'
            other.merge_cells('C1:E1')
            book.save(draft)
            with FormulaView(draft) as view:
                # The title merge is the one the build cuts; the banner then takes B1.
                self.assertEqual(engine_candidate.title_merge(view, 'Planning Metrics'), 'A1:C1')
                self.assertEqual(engine_candidate.banner_cell(view, 'Planning Metrics'), 'B1')
                # A merge that is not the title's still hides its cells: the banner goes past it and past text.
                self.assertIsNone(engine_candidate.title_merge(view, 'Other'))
                self.assertEqual(engine_candidate.banner_cell(view, 'Other'), 'G1')
        found = {}
        with ZipFile(fresh_risk_fixture.fresh_risk_workbook()) as archive:
            for name, part in sheet_parts(archive).items():
                root = etree.fromstring(archive.read(part))
                banners = [cell.get('r') for cell in root.iter(X + 'c') if cell.findtext(X + 'f') == 'Engine_Banner']
                if not banners:
                    continue
                found[name], = banners
                column, row, *_ = range_boundaries(found[name])
                for merge in root.iter(X + 'mergeCell'):
                    left, top, right, bottom = range_boundaries(merge.get('ref'))
                    self.assertFalse(left <= column <= right and top <= row <= bottom, (name, merge.get('ref')))
        self.assertEqual(found, dict.fromkeys(engine_candidate.SHOWN_BANNERS, 'B1'))


# An invalid plan on the engine build: its reports are withheld, every sheet shows one banner and
# Plan Inputs names the entry. Each formula-era Summary text is read where the engine build shows it.
WITHHELD: dict[str, tuple[str, str | None]] = {
    'Summary!B8': ('Summary!B1', engine_context.BANNERS['invalid']),
    'Summary!B9': (f'{input_order.SHEET}!A3', None),
}


class ReportsFromValues(unittest.TestCase):
    """The report-sheet expectations of the cases the release workflow names, recalculated in Calc."""

    def test_report_expectations_from_python_values(self) -> None:
        """Write each case's Python rows on a copy, recalculate its reports and hold the 41 report cells.

        The workflow names 21 phase 2 cases and the phase 3 file: 52 report cells. The 11 of the
        comparison case are held in ``FixturesOnPython``. A refused case cannot be priced: its
        copy is recalculated as entered and the two Summary texts are read where the engine
        build shows them (``WITHHELD``).
        """
        if not parity.calc_required():
            self.skipTest('Full workbook lane requires ENGINE_PARITY_REQUIRE_CALC=1')
        build = fresh_risk_fixture.fresh_risk_workbook()
        named = [(2, name) for name in WORKFLOW_CASES if name != COMPARISON_CASE] + [(3, name) for name in cases(3)]
        self.assertEqual(len(WORKFLOW_CASES), 21)
        held = 0
        with TemporaryDirectory() as folder:
            for phase, name in named:
                case, work = cases(phase)[name], Path(folder).resolve() / name
                work.mkdir()
                rule = REFUSED[name][1] if name in REFUSED else MOVED.get(name)
                routed = entries(build, phase, case, rule if rule in ENTRY_RULES else None)
                with self.subTest(case=name):
                    if name in REFUSED:
                        xlsx_acceptance.prepare_xlsx(build, work / build.name, routed)
                        (work / 'recalculated').mkdir()
                        result = recalculate(work / build.name, work / 'recalculated', work / 'profile',
                                             parity.SOFFICE or 'soffice', 240)
                    else:
                        write_values(build, work / build.name, routed)
                        result = work / 'priced.xlsm'
                        example_values.write_example(work / build.name, result)
                    with Workbook(result) as saved:
                        for expected in report_expectations(case):
                            if name in REFUSED and expected['cell'] in WITHHELD:
                                place, text = WITHHELD[expected['cell']]
                                xlsx_acceptance.check_condition(saved, {'cell': expected['cell'], 'blank': True}, TOLERANCE)
                                expected = {'cell': place, 'equals': text or expected['equals']}
                            xlsx_acceptance.check_condition(saved, expected, TOLERANCE)
                            held += 1
        self.assertEqual(held, 41)


if __name__ == '__main__':
    unittest.main()
