"""Check the shared-state verifier against the saved release run and a changed copy of it."""

from pathlib import Path
from shutil import copyfile
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

import shared_state_verify
from risk_engine.market_batch import MarketTapeReceipt
from six_state_release_matrix import OUTCOMES
from xlsx_read import Workbook
from xlsx_values import write_values
from fresh_risk_fixture import fresh_risk_run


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
