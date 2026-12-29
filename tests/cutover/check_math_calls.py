"""K9-1 isolated call-site and fail-closed tests, without a workbook."""

from collections.abc import Callable
from types import CodeType
from typing import Any
from unittest import TestCase

from cutover.math_calls import transform


class MathSites(TestCase):
    """A recording observer makes each transformed call and return observable."""

    def run_snippet(self, source: str) -> tuple[Any, list[tuple[str, str]]]:
        """Use the callback contract of the perturbation loader."""
        events: list[tuple[str, str]] = []

        def observe(site: str, name: str, fn: Callable, *args: Any, **kwargs: Any) -> Any:
            """Leave exact roots and non-floats alone, visibly perturb other floats."""
            events.append((site, name))
            value = fn(*args, **kwargs)
            return value + 1 if type(value) is float and name != 'math.sqrt' else value

        namespace = {'__fm_probe__': observe}
        code = transform(source, 'plan.py')
        self.assertIsInstance(code, CodeType)
        exec(code, namespace)
        return namespace['result'], events

    def test_aliases_keywords_and_site(self) -> None:
        """Count the nested call once, and log the root without perturbing it."""
        result, events = self.run_snippet('''"""Example."""
from __future__ import annotations
import math as m
from math import sqrt as root, pi
from statistics import median as middle
result = (m.isclose(root(4), 2, abs_tol=0), middle([1., 3.]), pi == m.pi)
''')
        self.assertEqual(result, (True, 3., True))
        self.assertEqual(events, [('plan.py:6:20', 'math.sqrt'), ('plan.py:6:10', 'math.isclose'),
                                  ('plan.py:6:44', 'statistics.median')])

    def test_power_forms_and_order(self) -> None:
        """Exercise nested powers, modular pow, builtin aliases and the math function."""
        result, events = self.run_snippet('''import math
from builtins import pow as power
result = (2. ** 2. ** 2, pow(5, 2, 7), power(2., 2), math.pow(2, 2))
''')
        self.assertEqual(result, (33., 4, 5., 5.))
        self.assertEqual([name for _, name in events], ['**', '**', 'pow', 'pow', 'math.pow'])
        self.assertNotEqual(events[0][0], events[1][0])

    def test_local_import_and_lazy_map(self) -> None:
        """The schedule modules use map(isfinite, values) and may short-circuit."""
        result, events = self.run_snippet('''def check():
    from math import isfinite, inf
    return all(map(isfinite, (1, inf, 3)))
result = check()
''')
        self.assertFalse(result)
        self.assertEqual(events, [('plan.py:3:19', 'math.isfinite')] * 2)

    def test_unrelated_calls_and_shadowing(self) -> None:
        """A local parameter or object method is not a library call."""
        result, events = self.run_snippet('''from math import log
def evaluate(log, pow):
    return log(1), pow(2, 3)
result = (evaluate(float, lambda x, y: x + y), 'abc'.upper(), log(1))
''')
        self.assertEqual(result, ((1., 5), 'ABC', 1.))
        self.assertEqual([name for _, name in events], ['math.log'])

    def test_unlisted_calls_fail_before_execution(self) -> None:
        """An uncalled function or indirect lookup cannot hide an unlisted operation."""
        for source in ('import math\ndef planted(): return math.gamma(2)',
                       'from math import erf as lost\nlost(2)',
                       'import statistics as s\ns.variance([1, 2])',
                       'import math as m\ngetattr(m, "gamma")(1)',
                       'from math import *\nlog(1)'):
            with self.subTest(source=source), self.assertRaisesRegex(ValueError, 'plan.py'):
                transform(source, 'plan.py')
