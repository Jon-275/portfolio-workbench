"""Run cp3-k8b with the complete inventory by default and a recorded focused worker on request."""
import os
import unittest
import time

START = time.monotonic_ns()

import devloop_product_union as union
import devloop_selection


def run_focused() -> None:
    """Print the worker receipt for independent retention alongside the task log."""
    pin = union.run('focus')
    elapsed = time.monotonic_ns() - START
    print(f'cp3-k8b elapsed_ns={elapsed} required_s={union.focus_budget(elapsed)}')
    print('focus=' + pin, flush=True)


def load_tests(loader: unittest.TestLoader, tests: unittest.TestSuite, pattern: str | None) -> unittest.TestSuite:
    """Keep the full command exhaustive. Verify the focused selection both here and in the cold child."""
    selected = devloop_selection.load(loader, 'cp3-k8b')
    groups = union.plan()
    if os.environ.get('FM_FOCUSED') == '1':
        if tuple(case.id() for case in devloop_selection.cases(selected)) != groups['focus']:
            raise ValueError('Wrong focused product suite.')
        return devloop_selection.RequiredSuite([unittest.FunctionTestCase(run_focused)])
    if tuple(case.id() for case in devloop_selection.cases(selected)) != tuple(case.id() for case in union.inventory()):
        raise ValueError('Wrong full product suite.')
    return selected
