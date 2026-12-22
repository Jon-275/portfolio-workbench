"""The live product gate must reject missing, incoherent and falsely successful receipts."""
from __future__ import annotations

from unittest import TestCase
import product_cases as pc


class ProductChecks(TestCase):
    def test_all_publication_boundaries(self) -> None:
        """Exercise all seven sheets, metadata and the context commit."""
        self.assertEqual([action.count for action in pc.CASES if action.stage == 5], [0, 1, 3, 6, 7, 8, 9])
        self.assertEqual([action.count for action in pc.CASES if action.stage == 8], [1, 7, 9])
        self.assertEqual(len(pc.CASES), len({action.name for action in pc.CASES}))
        self.assertEqual(len(pc.AREAS), 10)

    def test_status_cross_product(self) -> None:
        from collections import Counter
        values = pc.precedence()
        self.assertEqual(len(set(values)), 16)
        self.assertEqual(Counter(row.split()[-1] for row in values),
                         {'invalid': 8, 'none': 4, 'stale': 2, 'current': 1, 'review': 1})
        self.assertEqual(pc.commands()[-1], 'precedence')
        self.assertIn('CheckPrecedence', pc.instrument(pc.calc.DRIVER.read_text('ascii')))
        with self.assertRaises(ValueError):
            pc.instrument('')

    def test_order_and_outcomes_are_pinned(self) -> None:
        """A missing, extra, out of order, stale or wrong-reason result fails."""
        lines = []
        for case in pc.CASES:
            if case.stage is not None:
                lines.append(f'run {case.stage} {case.count} -> {case.outcome}|{case.reason}')
            lines.append(f'status {case.name} {case.status}')
        pc.validate(lines)
        for changed in (lines[1:], lines[:-1], lines + [lines[-1]], list(reversed(lines)),
                        [row.replace('cancelled|', 'done|') for row in lines],
                        [row.replace('prior results were restored', '') for row in lines],
                        [row.replace('current', 'stale') for row in lines]):
            with self.assertRaises(ValueError):
                pc.validate(changed)

    def test_one_changed_cell_or_protection_flag_fails_recovery(self) -> None:
        """Rollback must restore both shape and precision."""
        key = ('Projection', 'C5')
        prior = ('protected 11', {key: 1.0})
        pc.unchanged(prior, prior)
        for row in [('protected 10', prior[1]), (prior[0], {}), (prior[0], {key: 1.0000000000000002}),
                    (prior[0], {key: '1'})]:
            with self.assertRaises(ValueError):
                pc.unchanged(prior, row)
