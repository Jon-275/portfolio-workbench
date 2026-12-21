"""Compare complete annual ledgers across the former California schedule storage limits."""

from collections import Counter
from math import ceil
import unittest

import python_baseline as baseline
from risk_engine import ledger
from risk_engine.plan_inputs import load_plan_inputs
import test_written_rows as rows


class CaliforniaForecastYear(unittest.TestCase):
    """Use only the written-row driver, without inheriting the other host suites."""

    def test_large_california_forecasts(self) -> None:
        """One posting per plan, including both sides of the former 32-bit vector limit."""
        self.addCleanup(rows.WrittenInCalc.doClassCleanups)
        rows.WrittenInCalc.setUpClass()
        driver = rows.WrittenInCalc()
        inputs = baseline.read('ca-single')['entered']['overrides']['Plan Inputs']
        for opening, steps in ((2525, 6059525), (2697, 423587739), (2698, 434177432)):
            with self.subTest(opening=opening):
                entered = {**inputs, 'B8': opening, 'F14': 36, 'F15': 36}
                plan = load_plan_inputs(baseline.WORKBOOK, overrides={'Plan Inputs': entered})
                actual = driver.compare(f'ca-single-{opening}', plan, (None,))

                def read(name: str, offset: int = 0, kind: int = 1) -> float:
                    """Read the matched Calc value by its registered field and row."""
                    return actual[1, kind, ledger.FIRST_ROW + offset, rows.NAMES.index(name) + 1]

                self.assertEqual(read('projection.calendar_year'), opening)
                self.assertEqual(read('funding_detail.year'), opening + 1)
                self.assertEqual(read('checks.reconciliation', 1, 2), rows.CHECK['OK'])
                self.assertEqual(read('year_policy.ca_steps_review'), 0.)
                self.assertEqual(ceil(read('year_policy.ca_credit') / read('year_policy.ca_credit_reduction')), steps)
                population = Counter(rows.FIELDS[j - 1].sheet for _, _, _, j in actual)
                self.assertEqual(dict(population), {
                    'Projection': 171, 'Year_Policy': 145, 'Cash_Flow': 97, 'Roth_Access': 84,
                    'Healthcare': 63, 'Funding_Detail': 43, 'Checks': 26,
                })
