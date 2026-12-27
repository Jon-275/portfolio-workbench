"""Hold which audit cases stage S3 of the precision change moved.

Stage S3 moved the base plan of three audit cases: ``MOVED``, the audit cases among the households that
``tests/golden/precision_moves/MOVES.json`` names. A test here also calculated each of the three in Calc and
compared its ``annual.reconcile`` receipt at S2 and at S3. It ran this tree's engine put back to those stages, which
since the rules of CP5 is neither: the senior deduction (cp5-m1) moves edge/oregon from 2027. The test is retired
(``cutover/dispositions.py``), and what it found stands in ``docs/decisions/engine-architecture.md``.
"""

from __future__ import annotations

from unittest import TestCase

import audit_cases
import precision_moves as moves

# The audit cases whose base plan stage S3 moves.
MOVED = ('edge/oregon', 'other/oregon', 'control/smaller')


def household(case: str) -> str:
    """Name the household an audit case is recorded as."""
    return 'audit-' + case.replace('/', '-')


class ReconcileTests(TestCase):
    """The audit cases that stage S3 moved."""

    def test_the_moved_audit_cases_are_the_households_s3_moved(self) -> None:
        """Every audit case among the households S3 moved is in ``MOVED``, and no other."""
        moved = set(moves.summary()['stages']['S3']['households']['moved_by_plan'])
        cases = {case['id'] for case in audit_cases.load()['cases']}
        self.assertEqual({case for case in cases if household(case) in moved}, set(MOVED))
