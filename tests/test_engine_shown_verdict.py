"""K6 end-state 9. Read the live summary and its year and position controls after CalculatePlan."""

from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import engine_candidate_workbook
import engine_parity
import shown_verdict as verdict
from test_engine_ledger_parity import EDGES


class Offline(unittest.TestCase):
    """Keep the one-cent search edge and the deployed report cell mapping under test."""

    def test_center_and_adjacent_cents(self) -> None:
        """The spending edge is the same Texas plan proved in the ledger lane."""
        self.assertEqual(EDGES['texas-example'], (36, 9198502))
        self.assertEqual(verdict.overrides('texas'), {})
        for case, price in [('subcent', 91985.02), ('short', 91985.03)]:
            self.assertEqual(verdict.overrides(case), {'Plan Inputs': {'D15': 36, 'D31': price}})
        for case in ('following', 'mutant'):
            self.assertEqual(verdict.overrides(case), {'Plan Inputs': {'D15': 37, 'D31': 91985.02}})
        with self.assertRaises(ValueError):
            verdict.overrides('missing')

    def test_every_repointed_reader_and_summary_must_agree(self) -> None:
        """A stale calendar year, an off-by-one position or a dropped summary fails separately."""
        valid = verdict.readers(36, 2, 2027, 36)
        self.assertEqual(valid['Planning_Metrics', 'B25'], 'NO - cash shortfall')
        self.assertEqual(valid['Planning_Metrics', 'B26'], 2027)
        self.assertEqual(valid['Report_Data', 'Q6'], 2)
        self.assertEqual(valid['Summary', 'B8'], 'First shortfall at age 36 (2027).')
        for key in valid:
            with self.subTest(key=key), self.assertRaisesRegex(ValueError, key[1]):
                verdict.match({**valid, key: 'stale'}, valid)
        with self.assertRaisesRegex(ValueError, 'B25'):
            verdict.match(verdict.readers(36, 0, None, None), valid)

    def test_driver_only_resolves_the_sheet_name(self) -> None:
        """Instrument a single anchor. Rejected anchors may never silently omit a report."""
        anchor = '        sheet = mDocument.Sheets.getByName(parts(0))'
        self.assertIn('"Planning Metrics"', verdict.alias(anchor))
        for changed in ('', anchor + anchor):
            with self.assertRaises(ValueError):
                verdict.alias(changed)


class ShownVerdict(unittest.TestCase):
    """Exercise each plan on a separate candidate copy. Check the mutant after ordinary controls."""

    @classmethod
    def setUpClass(cls) -> None:
        """Reuse only the clean candidate, never a calculated document."""
        cls.book = engine_candidate_workbook.candidate()
        cls.digest = verdict.digest(cls.book)
        cls.addClassCleanup(cls.check_origin)

    @classmethod
    def check_origin(cls) -> None:
        """Protect the candidate and any other tests using it."""
        if verdict.digest(cls.book) != cls.digest:
            raise ValueError('Source candidate changed.')

    def check(self, name: str) -> None:
        """A missing or timed-out host cannot satisfy any verdict case."""
        with TemporaryDirectory(prefix='shown-verdict-') as tmp:
            folder = Path(tmp).resolve()
            profile = folder / 'profile'
            outcome = engine_parity.create_profile(profile)
            self.assertEqual(outcome.status, 'done', outcome)
            verdict.install(profile)
            print(verdict.run(self.book, folder, profile, name), flush=True)

    def test_texas_example(self) -> None:
        """The unchanged example is funded."""
        self.check('texas')

    def test_short_plan(self) -> None:
        """One cent above the spending edge leaves a gap of more than one cent."""
        self.check('short')

    def test_sub_cent_unfunded(self) -> None:
        """Less than a cent unpaid still makes the plan short at age 36."""
        self.check('subcent')

    def test_subcent_then_larger_gap(self) -> None:
        """The next year's larger gap must not move the first failure age."""
        self.check('following')

    def test_mutant_age_from_br(self) -> None:
        """The legacy age formula shifts failure to 37 even though the verdict stays NO."""
        self.check('mutant')
