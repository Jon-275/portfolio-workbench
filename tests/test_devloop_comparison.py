"""Run cp3-k8b with explicit IDs. See devloop_selection for full evidence requirements."""
import unittest

import devloop_selection


def load_tests(loader: unittest.TestLoader, tests: unittest.TestSuite, pattern: str | None) -> unittest.TestSuite:
    """Return the complete suite by default and the reviewed subset only on request."""
    return devloop_selection.load(loader, 'cp3-k8b')
