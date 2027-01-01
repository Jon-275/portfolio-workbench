"""Verify the VBA opening and public selection against independently observed Python years."""

from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import engine_parity as parity
import engine_year_opening as opening
import saved_ledger
from engine_fixture import changed_plan, read_ledger
from engine_quote_fixture import PLACE
from test_engine_funding_years import MUTANTS
from parity_fields import OPENING_FIELDS, STATE_PLACES

ENTRY = 'Standard.ParityFunding.ParityFunding_Run'


class OpeningContract(unittest.TestCase):
    """Every comparison must reach the checked public selector."""

    def test_public_entry(self) -> None:
        """The ordinary funding leg steps each pass. This leg must call the packaged entry."""
        source = (Path(__file__).resolve().parents[1] / 'tools/vba/harness/ParityFunding.bas').read_text('ascii')
        body = source.split('Private Function OpeningHousehold(', 1)[1].split('End Function', 1)[0]
        self.assertIn('EngineYear_Select()', body)
        self.assertNotIn('StepYear ', body)
        self.assertNotIn('EngineYear_Load()', body)


class OpeningInCalc(unittest.TestCase):
    """Exercise native year one, isolated later years and rejected state transitions."""

    @classmethod
    def setUpClass(cls) -> None:
        scratch = TemporaryDirectory(prefix='engine-opening-')
        cls.addClassCleanup(scratch.cleanup)
        cls.profile = Path(scratch.name).resolve() / 'profile'
        cls.folder = Path(scratch.name).resolve() / 'fixture'
        result = parity.create_profile(cls.profile)
        verdict, reason = parity.settle(result, required=parity.calc_required())
        if verdict == 'skip':
            raise unittest.SkipTest(reason)
        if verdict != 'run':
            raise AssertionError(reason)
        parity.install_profile(cls.profile, parity.loader_sources())
        households = opening.opening_households()
        cls.short = opening.run_household('ks-single', households['ks-single'])
        cls.oregon = households['audit-other-oregon']

    def execute(self, rejection: str = '', limit: float = 90) -> parity.Outcome:
        """Run with fresh output paths. An explicit rejection must identify its broken invariant."""
        for name in ('actual', 'answered', 'receipt'):
            (self.folder / f'{name}.txt').unlink(missing_ok=True)
        result = parity.run_macro(self.profile, ENTRY, {parity.FOLDER_VARIABLE: str(self.folder)},
                                  done=self.folder / 'done.txt', started=self.folder / 'started.txt', limit=limit)
        if rejection:
            self.assertEqual(result.status, 'failed', result)
            self.assertIn(rejection, result.detail)
            self.assertFalse((self.folder / 'answered.txt').exists())
            self.assertFalse((self.folder / 'receipt.txt').exists())
        else:
            self.assertEqual((result.status, result.detail), ('done', ''))
        return result

    def test_invalid_headers(self) -> None:
        """Neither the host's integer rounding nor a matching total can authorize a bad sequence."""
        for position, ordinal, reason in ((2, 1, 'ordinal'), (2, 3, 'ordinal'), (2, 2.25, 'ordinal'),
                                          (2.25, 2, 'position'), (1, 2, 'position')):
            with self.subTest(position=position, ordinal=ordinal):
                opening.write_opening(self.folder, [self.short])
                path = self.folder / self.short.name / 'years.txt'
                lines = path.read_text('ascii').splitlines(True)
                lines[3] = opening._line('year', (float(self.short.opened[1].calendar_year),
                                                  float(ordinal), float(position)))
                path.write_text(''.join(lines), encoding='ascii')
                self.execute(reason)
        opening.write_opening(self.folder, [self.short])
        lines = path.read_text('ascii').splitlines(True)
        path.write_text('count 3\n' + ''.join(lines[1:7]), encoding='ascii')
        self.execute('horizon')

    def test_native_start_and_failed_check_after_posting(self) -> None:
        """Year one must come from Start. Year two has an invalid loss and cannot post year one's quote."""
        for index in (0, 1):
            opening.write_opening(self.folder, [self.short])
            path = self.folder / self.short.name / 'years.txt'
            lines = path.read_text('ascii').splitlines(True)
            top = list(self.short.opened[index].top)
            top[STATE_PLACES.index('federal_loss')] = -1.0
            lines[2 + 2 * index] = opening._line('state', top)
            path.write_text(''.join(lines), encoding='ascii')
            if index == 0:
                self.execute('opening state')
                continue
            self.execute()
            rows, _ = read_ledger(self.folder / 'actual.txt', OPENING_FIELDS)
            def answers(year: int) -> dict[str, float]:
                """Extract only the public answer, excluding state, vector and walk."""
                return {OPENING_FIELDS[field - 1]: value for (step, item, n, field), value in rows.items()
                        if n == year and OPENING_FIELDS[field - 1].startswith('Solve!')}
            self.assertIn('Solve!requested', answers(1))
            self.assertEqual(answers(2), {'Solve!end': 3, 'Solve!code': 20729, 'Solve!passes': 0})
            self.assertFalse(any(step for step, _, n, _ in rows if n == 2))
            self.assertIn('Solve!requested', answers(3))

    def test_retry_at_the_mandatory_floor(self) -> None:
        """With $10 mandatory, a $100 conversion forfeits the credit. Settle at zero on the second pass.

        The plan has no senior deduction here: since cp5-m1 its lower tax would pay for the conversion on the first pass.
        """
        changes = {8: 74, 9: 74, 10: 74, 26: 246, 47: 100, 50: 75, 52: 199990, 53: 75}
        plans = []
        for name, overrides in (('funded', {}), ('short', {37: 170000})):
            plan = changed_plan(self.oregon, name, {**changes, **overrides})
            household = opening.run_household(name, saved_ledger.without_senior_deduction(plan))
            self.assertEqual(len(household.opened), 1)
            solved = household.opened[0].year
            self.assertEqual(solved.vector[PLACE['MANDATORY'] - 1], 10)
            self.assertEqual(solved.passes, 2)
            plans.append(household)
        opening.write_opening(self.folder, plans)
        self.execute()
        expected, actual = self.folder / 'expected.txt', self.folder / 'actual.txt'
        report = parity.compare(expected, actual, OPENING_FIELDS)
        self.assertTrue(report.exact, report.summary() + str(report.first))
        rows, _ = read_ledger(actual, OPENING_FIELDS)
        fields = ('passes', 'status', 'requested', 'convert', 'conversion', 'margin')
        for year, status, margin in ((1, 1, 12.125), (2, 0, -9924.875)):
            self.assertEqual([rows[0, 0, year, OPENING_FIELDS.index('Solve!' + key) + 1] for key in fields],
                             [2, status, 0, 0, 0, margin])

        # Reuse the precise mutation that survives the isolated K-5d year populations.
        module, before, after = MUTANTS["M quoted again with the first pass's conversion"]
        sources = parity.loader_sources()
        self.assertEqual(sources[module].count(before), 1)
        self.addCleanup(parity.install_profile, self.profile, sources.copy())
        sources[module] = sources[module].replace(before, after)
        parity.install_profile(self.profile, sources)
        self.execute()
        changed, _ = read_ledger(actual, OPENING_FIELDS)
        self.assertEqual(changed[0, 0, 1, OPENING_FIELDS.index('Solve!margin') + 1], -538.625)
        self.assertEqual(changed[0, 0, 1, OPENING_FIELDS.index('Solve!conversion') + 1], 100)

    def test_every_opening(self) -> None:
        """Compare the final walk, public answer, facts and native opening exactly, including subnormals."""
        population = opening.population()
        self.assertEqual([(h.name, y.position) for h in population for y in h.opened if y.year.passes == 2],
                         [('x-tx-single-retry', 3)])
        opening.write_opening(self.folder, population)
        outcome = self.execute(limit=2700)
        self.assertEqual((self.folder / 'answered.txt').read_text('ascii').strip(), '3070')
        counts = opening.receipt(population)
        # The 2,379 funded years of cp5-h1-5 and eight more: cp5-m1 funds the first four years of two Oregon plans.
        self.assertEqual(counts, dict(households=71, years=3070, posted=3070, funded=2387, unfunded=683,
                                     review=0, refused=0, fault=0, second_passes=1, allowance=0, not_ported=0,
                                     signed_zero=0, cent_limit=0, payroll_years=33, places=700287))
        self.assertEqual((self.folder / 'receipt.txt').read_text('ascii'),
                         (self.folder / 'receipt_expected.txt').read_text('ascii'))
        expected = self.folder / 'expected.txt'
        actual = self.folder / 'actual.txt'
        report = parity.compare(expected, actual, OPENING_FIELDS, subnormal_allowed=True)
        self.assertTrue(report.exact, report.summary() + str(report.first))
        # Only the steps of the walk's trace vary in number: 92 fewer since the tasks before cp5-m1, 12 more from it.
        # Each of the 3,070 years holds one more value: the interest that the state leaves untaxed.
        self.assertEqual(report.compared, 984701)
        names = [y.year.name for h in population for y in h.opened]
        rows, _ = read_ledger(actual, OPENING_FIELDS)
        self.assertEqual(opening.subnormal_values(rows, names),
                         {('constructed-signed-zero', 'Vector!value'): 41, ('opening state', 'Start!basis'): 1,
                          ('constructed-signed-zero', 'Solve!basis_sold'): 1})
        print(f'Opening in {outcome.seconds:.1f}s, {report.compared} values equal, {counts}')
