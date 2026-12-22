"""Devloop entry for the k7a mutants cases."""
import time
import unittest

START = time.monotonic_ns()
TASK = 'cp3-k7a'
PART = 'mutants'


def load_tests(loader: unittest.TestLoader, tests: unittest.TestSuite, pattern: str | None) -> unittest.TestSuite:
    """Run this entry's fixed cases in a cold subprocess."""
    import devloop_partition_gate
    return devloop_partition_gate.load(loader, __name__, TASK, PART, START)
