"""Check the shared-state verifier against the saved release run and a changed copy of it."""

from pathlib import Path
from shutil import copyfile
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

import shared_state_verify
from risk_engine import ledger, scenario
from risk_engine.market_batch import MarketTapeReceipt
from six_state_release_matrix import OUTCOMES
from xlsx_read import Workbook
from xlsx_values import write_values
from fresh_risk_fixture import fresh_formula_workbook, fresh_risk_run

# The two fields an engine run has no value for in a plan year, and the two the return's rule reads.
RETURN, WIDTH = ledger.PROJECTION_IMPLIED_PORTFOLIO_RETURN, ledger.CASH_FLOW_DRAW_SEARCH_WIDTH
CLOSE, FLOW = ledger.PROJECTION_TOTAL_PORTFOLIO, ledger.PROJECTION_NET_PORTFOLIO_CASH_FLOW
FIRST_YEAR = ledger.FIRST_ROW + 1


class SharedStateVerifyTests(TestCase):
    """A completed Texas Single 1,000-pair run of the release workbook, compared with itself."""

    @classmethod
    def setUpClass(cls) -> None:
        """Save the run as Excel reports it, and read its length: the example does not run to age 105."""
        directory = TemporaryDirectory()
        cls.addClassCleanup(directory.cleanup)
        # The run is saved as Excel saves a Mac case: an .xlsm, which the runner's identity check reads.
        cls.release = Path(copyfile(fresh_risk_run(), Path(directory.name) / 'release-run.xlsm'))
        cls.excel = Path(directory.name) / 'excel.xlsm'
        copyfile(cls.release, cls.excel)
        with Workbook(cls.release) as book:
            inputs = book['Inputs']
            cls.years = inputs['B53'].value - inputs['B8'].value
            cls.trial = book['Risk_Trials']['G8'].value
            cls.ledger = book['Funding_Path_Data']['D8'].value

    def setUp(self) -> None:
        """Stand in for the reference builder with the saved run under a later run time."""
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.directory = Path(directory.name)
        self.tapes: list[MarketTapeReceipt] = []

        def reference(source: Path, destination: Path, *, soffice: str, timeout: int,
                      tape: MarketTapeReceipt) -> None:
            """Copy the saved run as the reference and price one leg per saved outcome."""
            self.assertEqual(source, self.release)
            with Workbook(self.release) as book:
                stamp = book['Risk_Data']['Z7'].value
            write_values(self.release, destination, {'Risk_Data': {'Z7': int(stamp) + (0.25 if stamp % 1 != 0.25 else 0.5)}})
            for index in range(OUTCOMES):
                tape.record(index, index + 1, ((2026, 1.0),), ((0.0, 0.0, 0.0, 0.0),))
            self.tapes.append(tape)

        self.enterContext(patch.object(shared_state_verify, 'refresh', reference))
        # The release example ends before age 105, so the matrix's year count is the example's here.
        self.enterContext(patch('six_state_release_matrix.SHARED_BASE_YEARS', self.years))

    def verify(self, saved: Path) -> dict:
        """Run the verifier for the release example's state and profile."""
        return shared_state_verify.verify_case(self.release, saved, 'TX', 'Single')

    def test_reports_every_count_the_matrix_audit_requires(self) -> None:
        """A matching save reports outcomes, ranked histories, base years and both tapes."""
        result = self.verify(self.excel)
        self.assertEqual((result['outcomes'], result['ranked_histories'], result['base_years']),
                         (OUTCOMES, 3, self.years))
        self.assertEqual(result['compared_fields'], 595_823)
        self.assertGreater(result['base_compared_fields'], self.years)
        # The count of what whole-dollar requests move left the receipt with unit K-5g: the saved rows are the
        # engine's own, held to the run shown (test_engine_cutover.Cutover.test_shipped_values_equal_python).
        self.assertNotIn('base_known_walk_values_differing', result)
        self.assertEqual({key: result[key] for key in ('return_tape_sha256', 'inflation_tape_sha256')},
                         self.tapes[0].fingerprints(OUTCOMES))

    def test_one_changed_saved_value_fails(self) -> None:
        """A single changed trial or ranked funding value in the save fails the comparison."""
        for sheet, address, value in (('Risk_Trials', 'G8', self.trial), ('Funding_Path_Data', 'D8', self.ledger)):
            with self.subTest(cell=f'{sheet}!{address}'):
                saved = self.directory / f'{sheet}.xlsm'
                write_values(self.excel, saved, {sheet: {address: value + 1}})
                with self.assertRaisesRegex(AssertionError, 'differ from the independent reference'):
                    self.verify(saved)

    def test_requires_the_selected_state_and_profile(self) -> None:
        """The saved run must be for the case's state and profile."""
        for state, profile in (('FL', 'Single'), ('TX', 'Joint')):
            with self.subTest(state=state, profile=profile), self.assertRaises(AssertionError):
                shared_state_verify.verify_case(self.release, self.excel, state, profile)

    def test_checks_kansas_oregon_and_missouri_against_the_reference(self) -> None:
        """Kansas, Oregon and Missouri reach the Python reference; a Texas save fails on its state."""
        for count, state in enumerate(('KS', 'OR', 'MO'), 1):
            with self.subTest(state=state), self.assertRaisesRegex(AssertionError, 'use the requested state'):
                shared_state_verify.verify_case(self.release, self.excel, state, 'Single')
            self.assertEqual(len(self.tapes), count)

    def test_requires_the_full_shared_base_projection(self) -> None:
        """A run that does not cover the matrix's 43 base years cannot pass."""
        with patch('six_state_release_matrix.SHARED_BASE_YEARS', 43):
            with self.assertRaisesRegex(ValueError, 'all 43 years'):
                self.verify(self.excel)

    def test_a_blank_the_engine_leaves_is_read_and_any_other_is_refused(self) -> None:
        """An engine run is read with the two fields it has no value for left blank; any other blank is a missing result."""
        last = FIRST_YEAR + int(self.years) - 1
        with Workbook(self.excel) as book:
            blank = [(field.name, row) for field in (RETURN, WIDTH) for row in range(ledger.FIRST_ROW, last + 1)
                     if book[field.sheet][f'{field.column}{row}'].value in (None, '')]
        self.assertEqual(blank, [(RETURN.name, FIRST_YEAR), *((WIDTH.name, row) for row in range(FIRST_YEAR, last + 1))])
        layouts: list[bool] = []
        refused: list[str] = []
        rows = scenario._model_rows

        def recorded(*args: object, **options: object) -> tuple[scenario.YearSnapshot, ...]:
            """Note the layout the loader passes to the saved-row reader, and read an engine's rows as another layout too."""
            layouts.append(options['engine'])
            if options['engine']:
                try:
                    rows(*args, **{**options, 'engine': False})
                except scenario.ScenarioError as error:
                    refused.append(str(error))
            return rows(*args, **options)

        with patch.object(scenario, '_model_rows', recorded):
            read = scenario.load_state_runtime_scenario(self.excel)
            # The published v1.7.0 workbook fills both fields, and it is read as it was: not as an engine layout.
            published = scenario.load_scenario(fresh_formula_workbook())
        self.assertEqual(layouts, [True, False])
        # The same rows read as any layout but the engine's: the first of those blanks is a missing result.
        self.assertEqual(refused, [f'{RETURN.sheet}!{RETURN.column}{FIRST_YEAR}: missing saved calculation; '
                                   'recalculate the workbook.'])
        self.assertEqual(len(read.years), self.years)
        self.assertEqual({year.projection[RETURN.column] for year in read.years[:1]}
                         | {year.cash[WIDTH.column] for year in read.years}, {None})
        self.assertEqual([value for year in published.years for value in (year.projection[RETURN.column], year.cash[WIDTH.column])
                          if type(value) not in (int, float)], [])
        # Every other blank is refused by cell: the opening row of both fields, the return of a later year with
        # capital, and the fields beside them.
        for field, row in ((RETURN, ledger.FIRST_ROW), (WIDTH, ledger.FIRST_ROW), (RETURN, FIRST_YEAR + 1), (RETURN, last),
                           (FLOW, FIRST_YEAR), (ledger.CASH_FLOW_CASH_BEFORE_PAYMENTS, FIRST_YEAR),
                           (ledger.HEALTHCARE_MARKETPLACE_HOUSEHOLD_MAGI, FIRST_YEAR),
                           (ledger.ROTH_ACCESS_ROTH_NET_TRANSFER, last)):
            cell = f'{field.sheet}!{field.column}{row}'
            with self.subTest(cell=field.name, row=row):
                saved = self.directory / f'{field.name}-{row}.xlsm'
                write_values(self.excel, saved, {field.sheet: {f'{field.column}{row}': None}})
                with self.assertRaisesRegex(scenario.ScenarioError, f'^{cell}: missing saved calculation'):
                    scenario.load_state_runtime_scenario(saved)
        # The rule of the return in a later year is the engine's own: blank only where the capital is zero.
        for close, flow, expected in ((0.0, 0.0, True), (250.5, -250.5, True), (250.5, -250.25, False), (0.0, 1.0, False)):
            with self.subTest(close=close, flow=flow):
                self.assertIs(scenario._engine_blank(RETURN.sheet, RETURN.column, last, {FLOW.column: flow},
                                                     {CLOSE.column: close}), expected)
        self.assertIs(scenario._engine_blank(FLOW.sheet, FLOW.column, FIRST_YEAR, {FLOW.column: 0.0}, {CLOSE.column: 0.0}), False)

    def test_a_filled_cell_at_an_engine_blank_is_still_read(self) -> None:
        """A value in either field of an engine run is read as it stands, and text there is refused."""
        cells = {RETURN: 0.0625, WIDTH: 12.5}
        saved = self.directory / 'filled.xlsm'
        write_values(self.excel, saved, {field.sheet: {f'{field.column}{FIRST_YEAR}': value}
                                         for field, value in cells.items()})
        first = scenario.load_state_runtime_scenario(saved).years[0]
        self.assertEqual((first.projection[RETURN.column], first.cash[WIDTH.column]), (0.0625, 12.5))
        for field in cells:
            with self.subTest(text=field.name):
                worded = self.directory / f'{field.name}-text.xlsm'
                write_values(self.excel, worded, {field.sheet: {f'{field.column}{FIRST_YEAR}': 'none'}})
                with self.assertRaisesRegex(scenario.ScenarioError, f'^{field.sheet}!{field.column}{FIRST_YEAR}: '):
                    scenario.load_state_runtime_scenario(worded)

