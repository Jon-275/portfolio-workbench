"""The Excel for Mac funding year driver (unit K-5d, the skeleton), tested up to Excel itself.

Excel is never started here: the route runs with LibreOffice in Excel's place on the year controls, and the
receipt check is held to each reason it gives. The Excel route is run by the lead (``tests/engine_funding_mac.py``).

    PYTHONPATH=tools:tests python -m unittest test_engine_funding_mac
"""

from __future__ import annotations

import copy
import json
from unittest.mock import patch
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase, main

import engine_funding_mac as driver
import engine_funding_years as years
import engine_parity as parity
from engine_state_mac import SCRIPT


class Driver(TestCase):
    """The packaged route on LibreOffice, the receipt check and the AppleScript verb."""

    def test_close_on_missing_or_unreadable_pid(self) -> None:
        """Do not send another event to a process that no longer owns the disposable workbook."""
        book = Path(__file__)
        for pids, expected in (([None], []), ([OSError('pgrep failed')], []), (['12', '13'], ['open']),
                               (['12', OSError('pgrep failed')], ['open']),
                               (['12', '12', None], ['open', 'funding'])):
            with self.subTest(pids=pids), patch.object(driver.engine_state_mac, 'Excel') as cls:
                excel = cls.return_value
                excel.pid.side_effect = pids
                excel.call.side_effect = ['policy-unchanged|/Excel.app/', 'ran', 'closed']
                host = driver.FundingExcelHost()
                with self.assertRaises((OSError, ValueError)):
                    host.run(book, book.parent)
                self.assertEqual([item.args[0] for item in excel.call.call_args_list], expected)
                self.assertEqual(host.safe_to_discard, not expected)
        with patch.object(driver.engine_state_mac, 'Excel') as cls, patch.object(driver.engine_state_mac, 'excel_build'):
            excel = cls.return_value
            excel.pid.return_value = '12'
            excel.call.side_effect = ['policy-unchanged|/Excel.app/', 'ran', 'closed']
            host = driver.FundingExcelHost()
            host.run(book, book.parent)
            excel.call.assert_any_call('funding', book, str(book.parent), timeout=3660)
            excel.call.assert_called_with('close', book, timeout=660)
            self.assertTrue(host.safe_to_discard)

    def test_legal_guard_is_distinct_from_the_schedule_lookup(self) -> None:
        """Calc can bind a packaged public call to a private helper of a different arity."""
        source = (driver.ROOT / 'tools/vba/engine/EngineLegal.bas').read_text(encoding='ascii')
        self.assertNotRegex(source, r'(?im)^Private (?:Sub|Function) Lookup\(')
        self.assertIn('Private Sub RequireDrawLimit(', source)

    def test_walk_threshold_declaration_is_valid_in_excel(self) -> None:
        """The Scale statement cannot name the argument of a packaged procedure."""
        source = (Path(__file__).resolve().parents[1] / 'tools/vba/engine/EngineWalk.bas').read_text(encoding='ascii')
        self.assertNotRegex(source, r'(?i)\bBy(?:Val|Ref)\s+scale\s+As\b')
        self.assertIn('EngineWalk_RepriceThreshold(ByVal yearSize As Double, ByVal reprice As Double)', source)
        self.assertIn('size = Abs(yearSize)', source)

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
        self.assertIn(f"The receipt names 'LibreOffice', not {driver.EXCEL}.", driver.verify(found))
        self.assertIn(f'The receipt holds 19 years, not {driver.YEARS}.', driver.verify(found))

    def test_incomplete_counts_cannot_pass(self) -> None:
        """Matching missing totals never prove 280 years of parity."""
        partial = {'host': driver.EXCEL, 'commit': driver.commit(), 'modules': driver.module_hashes(),
                   'outcome': 'done', 'detail': '', 'years': driver.YEARS, 'values': {'compared': 1}}
        self.assertTrue(driver.verify(partial))

    def test_receipt_reconstruction(self) -> None:
        """Build fictional output with exact Python answers, then corrupt one item at a time."""
        with TemporaryDirectory() as scratch:
            out = Path(scratch)
            book = driver.facts_mac.package(out)
            folder = out / driver.FIXTURE
            route = driver.route_years()
            years.write_years(folder, route)
            for source, dest in [('expected', 'actual'), ('receipt_expected', 'receipt')]:
                (folder / (dest + '.txt')).write_bytes((folder / (source + '.txt')).read_bytes())
            (folder / 'started.txt').write_text('started', encoding='ascii')
            (folder / 'answered.txt').write_text('280', encoding='ascii')
            (folder / 'done.txt').write_text('done', encoding='ascii')
            (folder / 'host.json').write_text(json.dumps({'host': driver.EXCEL, 'host_build': '16.0',
                                                         'seconds': 2, 'architecture': 'arm64',
                                                         'macos_build': '15.0 (fixture)'}), encoding='utf-8')
            good = driver.receipt(driver.EXCEL, '16.0', book, folder, route, status='done', detail='', seconds=2)
            self.assertEqual(driver.verify(good, out), [])
            self.assertTrue(driver.verify(dict(good, host_build='other'), out))
            self.assertTrue(driver.verify(dict(good, seconds=25), out))
            meta = folder / 'host.json'
            original = meta.read_bytes()
            meta.write_bytes(original.replace(b'15.0 (fixture)', b'not macOS (Linux)'))
            wrong_host = driver.receipt(driver.EXCEL, '16.0', book, folder, route, status='done', detail='', seconds=2)
            self.assertTrue(driver.verify(wrong_host, out))
            meta.write_bytes(original)
            for filename, bad in [('started.txt', 'failed'), ('answered.txt', '279')]:
                path = folder / filename
                data = path.read_bytes()
                for value in (None, bad):
                    if value is None:
                        path.unlink()
                    else:
                        path.write_text(value, encoding='ascii')
                    forged = driver.receipt(driver.EXCEL, '16.0', book, folder, route,
                                            status='done', detail='', seconds=2)
                    self.assertTrue(driver.verify(forged, out))
                    path.write_bytes(data)
            for field in good:
                bad = copy.deepcopy(good)
                del bad[field]
                with self.subTest(field=field):
                    self.assertTrue(driver.verify(bad, out))
            for field in good['values']:
                bad = copy.deepcopy(good)
                bad['values'][field] += 1
                with self.subTest(counter=field):
                    self.assertTrue(driver.verify(bad, out))
            for file in ('receipt.txt', 'actual.txt', 'names.txt', 'expected.txt', 'years.txt'):
                path = folder / file
                data = path.read_bytes()
                lines = data.splitlines(keepends=True)
                with self.subTest(file=file):
                    path.write_bytes(lines[0] + lines[0] + b''.join(lines[2:]))
                    self.assertTrue(driver.verify(good, out))
                    path.write_bytes(data)
            counts = folder / 'receipt.txt'
            counts.write_bytes(counts.read_bytes() * 2)
            with self.assertRaises(ValueError):
                driver.receipt(driver.EXCEL, '16.0', book, folder, route, status='done', detail='', seconds=2)
            path = out / 'receipt.json'
            path.write_text('{"host":"wrong",' + json.dumps(good)[1:], encoding='utf-8')
            self.assertEqual(driver.main(['--verify', str(path)]), 1)

    def test_cli_rejects_a_short_comparison(self) -> None:
        """The command must fail even with no differing values if one is missing."""
        with TemporaryDirectory() as scratch:
            partial = dict(host=driver.EXCEL, outcome='done', years=280, receipt={}, seconds=2,
                           values={'compared': 1, 'differing': 0, 'missing': 1})
            with patch.object(driver, 'run_route', return_value=partial):
                self.assertEqual(driver.main([scratch]), 1)


if __name__ == '__main__':
    main()
