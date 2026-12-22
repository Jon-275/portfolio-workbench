"""Offline controls for the K9 host sensitivity experiment."""
from __future__ import annotations

import math
import sys
import unittest

from cutover.host_sensitivity import Probe, experiment


class Sensitivity(unittest.TestCase):
    """Require attribution to an individual call, independent of other sites."""

    def test_ulp(self) -> None:
        """Move exactly one float step, including at zero and the finite limit."""
        probe = Probe('site')
        for value in (0., -1., 2., sys.float_info.max):
            direction = -math.inf if value == sys.float_info.max else math.inf
            self.assertEqual(probe('site', 'pow', pow, value, 1), math.nextafter(value, direction))
            self.assertEqual(probe('elsewhere', 'pow', pow, value, 1), value)
        self.assertEqual(probe.moved, 4)

    def test_exempt(self) -> None:
        """Preserve exact roots, discrete results and keyword arguments."""
        probe = Probe('site')
        self.assertEqual(probe('site', 'math.sqrt', math.sqrt, 9), 3.)
        self.assertIs(probe('test', 'math.isclose', math.isclose, 1, 2, abs_tol=1), True)
        self.assertIs(type(Probe('power')('power', '**', pow, 2, 4)), int)
        self.assertEqual(probe.moved, 0)

    def test_attribution(self) -> None:
        """Two sites with the same operation must never be moved together."""
        def price(probe: Probe) -> dict:
            return {k: probe(k, '**', pow, 2., 3) for k in ('left', 'right')} | {
                'root': probe('root', 'math.sqrt', math.sqrt, 9)}

        def diff(before: dict, after: dict) -> dict:
            fields = [key for key in before if before[key] != after[key]]
            return dict(fields=fields, changed=len(fields), positions=len(before))

        report = experiment(price, diff)
        self.assertEqual(report['fields'], ['left', 'right'])
        self.assertEqual(report['count'], 2)
        self.assertEqual([s['fields'] for s in report['sites']], [['left'], ['right'], []])
        self.assertEqual([s['moved'] for s in report['sites']], [1, 1, 0])
