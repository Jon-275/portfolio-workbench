"""Run the published base transaction on all 13 plans in fresh Calc copies of the candidate."""

import json
import math
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import base_population as population
from engine_fixture import encode
from input_order import ENTRIES
from openpyxl.utils.cell import coordinate_to_tuple


class BasePlanParity(unittest.TestCase):
    """Compare each loaded input, in-memory report and saved workbook with its independent expectation."""

    def test_base_plan_end_state(self) -> None:
        """Require complete B7, B8, B11, B12 and whole-workbook checks without any partial runs."""
        with TemporaryDirectory(prefix='base-plans-') as scratch:
            folder = Path(os.environ.get('ENGINE_BASE_EVIDENCE', Path(scratch) / 'population')).resolve()
            population.run(folder, [])
            receipt = json.loads((folder / 'receipt.json').read_text())
            self.assertIs(receipt['complete'], True)
            population.require_full(receipt['reports'])
            self.assertEqual((receipt['years'], receipt['cells'], receipt['differing']), (620, 678132, 0))
            for key in ('host', 'platform', 'tree', 'build', 'tools'):
                self.assertTrue(receipt[key], key)
            print(json.dumps({key: value for key, value in receipt.items() if key != 'reports'}, sort_keys=True))

    def test_three_expenses_and_horizon_edits(self) -> None:
        """Require left-to-right addition through the actual reader and invalidate changes to the end age."""
        amounts = (.1, .2, .3)
        expected = (amounts[0] + amounts[1]) + amounts[2]
        self.assertNotEqual(expected, math.fsum(amounts))
        entries = {ENTRIES[letter + str(r)]: value for r, amount in enumerate(amounts, 75)
                   for letter, value in [('B', 2032), ('C', amount)]}
        with TemporaryDirectory(prefix='base-expenses-') as scratch:
            root = Path(scratch).resolve()
            profile, run, plan = root / 'profile', root / 'captured', root / 'expenses.xlsm'
            population.write_values(population.candidate.candidate(), plan, {'Plan Inputs': entries})
            population.verify_engine_candidate(plan)
            inputs = population.load_plan_inputs(plan)
            self.assertEqual(inputs.one_offs, {2032: expected})
            self.assertEqual(inputs.values[53], 95)
            want = root / 'expected.txt'
            population.fixture.write_blocks(want, population.fixture.base_blocks(inputs))
            self.assertEqual(population.parity.create_profile(profile).status, 'done')
            population.calc_binary.install(profile)
            row, col = coordinate_to_tuple(ENTRIES['D53'])
            commands = ['call CalculatePlan', 'inputs actual.txt', 'status original']
            # Do not calculate an invalid horizon. Check the automatic status and restore the original value.
            for age, tag in ((93, 'shorter'), (125, 'boundary'), (126, 'outside'), (95, 'restored')):
                commands.extend([f'plan {col} {row} n {encode(float(age))}', f'status {tag}'])
            result = population.calc.run_commands(profile, plan, run, commands, limit=360)
            self.assertEqual(result.outcome.status, 'done', result)
            self.assertTrue(any(s.startswith('call CalculatePlan -> done|') for s in result.results), result)
            self.assertEqual((run / 'actual.txt').read_bytes(), want.read_bytes())
            self.assertEqual([s for s in result.results if s.startswith('status ')], [
                'status original current', 'status shorter stale', 'status boundary stale',
                'status outside invalid', 'status restored current'])
            print(f'Separate three-expense control, 2032 total {expected.hex()}.', result.results)


if __name__ == '__main__':
    unittest.main()
