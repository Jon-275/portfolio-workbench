"""``EngineFunds`` gives the refusals and the figures of ``risk_engine.funds``, bit for bit, from the same raw cells."""

from __future__ import annotations

import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

import engine_parity as parity
import fund_layout as layout
import fund_parity
from fund_cases import CASES
from risk_engine import funds

RANDOM_CASES, SEED = 400, 20261230
# One change of the macro at a time, each of which a case must notice.
PLANTED = (
    ('the fee is taken off twice', '(1 - mFigure(r, 2)) - 1', '(1 - mFigure(r, 2)) * (1 - mFigure(r, 2)) - 1'),
    ('closeness is left out', 'x = x * (mClose(i) * mClose(j))', 'x = x * mClose(i)'),
    ('Your figure is ignored', 'If listed > 0 And k <> 2 Then', 'If listed > 99 And k <> 2 Then'),
    ('a gap closes up', '            last = r', 'last = last + 1'),
    ('a missing figure is zero', 'If IsBlank(held) Then Refuse fund & " needs "', 'If IsBlank(held) Then Exit Function: Refuse fund & " needs "'),
    ('the early-loss mark is lost', 'mEarly(r) = 1\n', 'mEarly(r) = 0\n'),
    ('the Treasury mark is lost', 'mExempt(r) = 1\n', 'mExempt(r) = 0\n'),
    ('your state-tax answer is ignored', 'If Not IsBlank(funds(place, COLUMN_YOUR_STATE)) Then held', 'If False Then held'),
    ('an own fund takes the answer of the other column', '    If listed > 0 Then\n        If Not IsBlank(funds(place, COLUMN_YOUR_STATE))',
     '    If place > 0 Then\n        If Not IsBlank(funds(place, COLUMN_YOUR_STATE))'),
    ('a missing state-tax answer is N', 'Refuse fund & " needs Y or N for state tax."', 'mExempt(r) = 0'),
    ('Treasury interest with a qualified yield passes', 'If mFigure(r, 5) <> 0 Then Refuse', 'If mFigure(r, 5) > 9 Then Refuse'),
    ('a share of an empty row passes', 'If x > 0 And Not mUsed(r) Then', 'If x > 9 And Not mUsed(r) Then'),
    ('the total is not checked', 'If Abs(total - 1) > Tolerance() Then', 'If Abs(total - 1) > 99 Then'),
    ('the most closeness is 1', 'top = 99', 'top = 100'),
    ('income above the return passes', '> IncomeTolerance() Then', '> 1 Then'),
    ('capital letters do not count', 'BINARY_COMPARE As Long = 0', 'BINARY_COMPARE As Long = 1'),
    ('a table that is not mirrored passes', 'If x <> mirror Or Abs(x) > 1 Then Refuse damaged', 'If Abs(x) > 1 Then Refuse damaged'),
    ('the accounts change places', 'held(top + account, r) = x', 'held(top + 5 - account, r) = x'),
)


class Offline(unittest.TestCase):
    """What can be held without LibreOffice."""

    def test_the_macro_holds_the_layout_of_the_sheets(self) -> None:
        """The row numbers in the messages and the sizes of the ranges are those of ``fund_layout``."""
        source = parity.loader_sources()['EngineFunds']
        for name, value in (('PLAN_ROW', layout.PLAN_ROW), ('PLAN_FUNDS', layout.PLAN_FUNDS), ('MIX_FIRST', layout.MIX_ROW),
                            ('MIX_STRIDE', layout.MIX_STRIDE), ('MY_MIXES', len(layout.MY_MIXES)), ('MIX_TOTAL', len(layout.MIX_NAMES)),
                            ('STARTER_FUNDS', len(layout.STARTERS)), ('ACCOUNTS', len(layout.ACCOUNTS)), ('LISTED_FUNDS', layout.LISTED),
                            ('FUND_TOTAL', layout.LISTED + layout.OWN), ('COLUMN_TICKER', funds.TICKER + 1), ('COLUMN_TYPE', funds.TYPE + 1),
                            ('COLUMN_RETURN', funds.FIGURES + 1), ('COLUMN_YOURS', funds.YOURS + 1), ('COLUMN_EARLY', funds.EARLY_LOSS + 1),
                            ('COLUMN_LIKE', funds.MOVES_LIKE + 1), ('COLUMN_CLOSENESS', funds.CLOSENESS + 1),
                            ('COLUMN_STATE', funds.STATE_EXEMPT + 1), ('COLUMN_YOUR_STATE', funds.YOUR_STATE_EXEMPT + 1)):
            self.assertIn(f'Private Const {name} As Long = {value}\n', source)

    def test_the_sample_holds_accepted_and_refused_plans(self) -> None:
        """Both kinds are common, or the comparison would show little."""
        answers = [line for line in fund_parity.expected(fund_parity.sampled(RANDOM_CASES, SEED)) if line.startswith('case ')]
        refused = sum(' refused ' in line for line in answers)
        self.assertEqual(len(answers), RANDOM_CASES)
        self.assertGreater(refused, 60)
        self.assertGreater(RANDOM_CASES - refused, 150)

    def test_each_planted_error_changes_the_macro(self) -> None:
        """Each text to change stands in the macro once."""
        source = parity.loader_sources()['EngineFunds']
        for name, old, new in PLANTED:
            self.assertEqual((source.count(old), old != new), (1, True), name)


class InCalc(unittest.TestCase):
    """The macro runs in LibreOffice."""

    @classmethod
    def setUpClass(cls) -> None:
        """Create a disposable profile, or skip where LibreOffice is absent and not required."""
        scratch = TemporaryDirectory(prefix='funds-')
        cls.addClassCleanup(scratch.cleanup)
        cls.folder = Path(scratch.name).resolve()
        cls.profile = cls.folder / 'profile'
        verdict, message = parity.settle(parity.create_profile(cls.profile), required=parity.calc_required())
        if verdict == 'skip':
            raise unittest.SkipTest(message)
        if verdict == 'fail':
            raise AssertionError(message)

    def test_every_case_and_the_sample(self) -> None:
        """No refusal and no figure differs."""
        broken = fund_parity.errors()
        cases = [*CASES, *fund_parity.sampled(RANDOM_CASES, SEED), *broken]
        different = fund_parity.run(self.profile, self.folder / 'cases', cases, parity.loader_sources(), len(broken))
        self.assertEqual({cases[number - 1].name: answers for number, answers in different.items()}, {})

    def test_the_cases_notice_each_planted_error(self) -> None:
        """A comparison that lets a planted error pass would prove nothing."""
        sources = parity.loader_sources()
        for index, (name, old, new) in enumerate(PLANTED):
            with self.subTest(name):
                changed = {**sources, 'EngineFunds': sources['EngineFunds'].replace(old, new)}
                self.assertTrue(fund_parity.run(self.profile, self.folder / f'planted{index}', CASES, changed))


if __name__ == '__main__':
    unittest.main()
