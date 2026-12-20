"""The red end-state tests of unit K-6 (design r3/design-k6.md, end-states 1-3, 5-7 and 9), landed by K-6a.

Each end-state test that needs a part K-6a does not build is landed red: it is marked
``expectedFailure`` and fails only through ``not_built``, which names the part and the unit that
builds it. ``unittest`` counts each such test as an expected failure, never as an error or a
skip. Each red module pins how many red tests it holds (``RED``) and checks, without the
marker, that every one of them fails for that reason alone; the unit that builds the part
removes the marker and the module's count moves with it.
"""

from __future__ import annotations

import unittest
from collections.abc import Callable
from typing import Any

# The parts the red tests wait for, each with the unit that builds it (design-k6 section 8).
PARTS: dict[str, str] = {
    'candidate': 'K-6c: the engine candidate workbook (tools/build_model.sh --engine-candidate) and its builder',
    'ledger': 'K-6b: harness mode ledger (ParityLedger) and EngineLedger',
    'product': 'K-6d: EngineSheetRead, EngineWriter and EngineRunner on the candidate',
}


class NotBuilt(AssertionError):
    """A red end-state test met a part that its unit has not built yet."""


def not_built(part: str) -> None:
    """Fail the calling end-state test: ``part`` is not built (an ``AssertionError``, counted as expected)."""
    raise NotBuilt(f'Not built yet: {PARTS[part]}.')


def red_tests(case: type[unittest.TestCase]) -> list[str]:
    """Return the names of a test class's red tests (``test_red_until_...``), in name order."""
    return sorted(name for name in dir(case) if name.startswith('test_red_until'))


def fails_only_as_not_built(test: unittest.TestCase, case: type[unittest.TestCase], count: int) -> None:
    """Assert ``case`` holds ``count`` red tests and each, run without its marker, fails only as ``NotBuilt``."""
    names = red_tests(case)
    test.assertEqual(len(names), count)
    for name in names:
        method: Callable[..., Any] = getattr(case, name)
        body = getattr(method, '__wrapped__', method)
        test.assertTrue(getattr(method, '__unittest_expecting_failure__', False), name)
        with test.subTest(test=name), test.assertRaises(NotBuilt):
            body(case(name))
