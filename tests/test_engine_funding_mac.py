"""The Excel for Mac funding year driver (unit K-5d, the skeleton), tested up to Excel itself.

Excel is never started here: the route runs with LibreOffice in Excel's place on the year controls, and the
receipt check is held to each reason it gives. The Excel route is run by the lead (``tests/engine_funding_mac.py``).

    PYTHONPATH=tools:tests python -m unittest test_engine_funding_mac
"""

from __future__ import annotations

import copy
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase, main

import engine_funding_mac as driver
import engine_funding_years as years
import engine_parity as parity
from engine_state_mac import SCRIPT


class Driver(TestCase):
    """The packaged route on LibreOffice, the receipt check and the AppleScript verb."""

    def test_the_applescript_runs_the_funding_entry_with_the_fixture_folder(self) -> None:
        script = SCRIPT.read_text(encoding='utf-8')
        self.assertIn('if actionName is "funding" then', script)
        self.assertIn('run VB macro ("\'" & expectedName & "\'!ParityFunding_RunIn") arg1 (item 4 of argv)', script)

    def test_the_full_route_holds_all_controls_and_regressions(self) -> None:
        """A receipt with the previous control count cannot certify the expanded route."""
        route = driver.route_years()
        self.assertEqual(len(route), 19 + 261)
        self.assertEqual(driver.YEARS, len(route))
        self.assertEqual([year.name for year in route[:19]], [year.name for year in years.controls()])
        self.assertEqual([year.name for year in route[19:]], [year.name for year in years.regression()])

    def test_the_packaged_route_runs_the_year_controls_in_libreoffice(self) -> None:
        with TemporaryDirectory(prefix='engine-funding-mac-') as scratch:
            try:
                found = driver.run_route(Path(scratch) / 'out', driver.FundingCalcHost(driver.LIMIT),
                                         years.controls())
            except driver.facts_mac.HostDidNotFinish as stopped:
                verdict, reason = parity.settle(stopped.outcome, required=parity.calc_required())
                if verdict == 'skip':
                    self.skipTest(reason)
                raise
        self.assertEqual((found['outcome'], found['years']), ('done', 19))
        self.assertEqual(found['receipt'], found['receipt_expected'])
        self.assertEqual({name: found['values'][name] for name in ('differing', 'missing', 'extra', 'subnormal')},
                         dict.fromkeys(('differing', 'missing', 'extra', 'subnormal'), 0))
        self.assertGreater(found['values']['compared'], 0)
        # A LibreOffice receipt of the controls is not an Excel receipt of the route.
        self.assertEqual(driver.verify(found), [f"The receipt names 'LibreOffice', not {driver.EXCEL}.",
                                                f'The receipt holds 19 years, not {driver.YEARS}.'])

    def test_the_receipt_check_names_each_reason(self) -> None:
        good = {'host': driver.EXCEL, 'commit': driver.commit(), 'modules': driver.module_hashes(),
                'outcome': 'done', 'detail': '', 'years': driver.YEARS,
                'values': {'compared': 10, 'differing': 0, 'missing': 0, 'extra': 0, 'subnormal': 0},
                'receipt': {'years': driver.YEARS}, 'receipt_expected': {'years': driver.YEARS}}
        self.assertEqual(driver.verify(good), [])
        for change, reason in (
                (lambda r: r.update(commit='0' * 40), 'The receipt names another commit.'),
                (lambda r: r['values'].update(differing=1), 'The values are not all equal by hex'),
                (lambda r: r['values'].update(compared=0), 'The values are not all equal by hex'),
                (lambda r: r.update(outcome='failed', detail='Error 6'), "The run ended 'failed': Error 6"),
                (lambda r: r.update(receipt={'years': 1}), "The run's receipt is not Python's."),
                (lambda r: r.update(modules={}), 'The receipt names other module sources.')):
            bad = copy.deepcopy(good)
            change(bad)
            with self.subTest(reason=reason):
                self.assertEqual(len(driver.verify(bad)), 1)
                self.assertTrue(driver.verify(bad)[0].startswith(reason), driver.verify(bad))


if __name__ == '__main__':
    main()
