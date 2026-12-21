"""The Mac driver of the market modes (unit K-7a): what a receipt must hold to pass, and the route in LibreOffice.

The Excel half of M19 is run by the lead (no agent drives Excel); these tests hold the driver's checks. The route
test runs the whole driver with LibreOffice in Excel's place (``--calc``), about four minutes; it is skipped by name
without ``soffice`` and failed then with ``ENGINE_PARITY_REQUIRE_CALC=1``.

    PYTHONPATH=tools:tests python -m unittest test_engine_market_mac
"""

from __future__ import annotations

import json
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any
from unittest import TestCase
from unittest.mock import patch

import engine_market_mac as driver
import engine_parity as parity
from engine_state_mac import commit, module_hashes

SKIPPED: list[str] = []


def tearDownModule() -> None:
    """Print the skips, so a figure in a description comes from a run."""
    print(f'\ntest_engine_market_mac: {len(SKIPPED)} skipped' + ''.join(f'\n  {reason}' for reason in SKIPPED))


def passing() -> dict[str, Any]:
    """A receipt that passes ``verify`` with the fixture digest ``F``."""
    return {'commit': commit(), 'host': driver.EXCEL, 'host_build': '16.0', 'macos_build': '25A', 'architecture':
            'arm64', 'mode': 'hostmath', 'modules': module_hashes(), 'sources': driver.source_hashes(),
            'workbook': 'W', 'fixture': 'F', 'outcome': 'done', 'detail': '', 'seconds': 1.0,
            'probes': {'expected': driver.PROBES, 'compared': driver.PROBES, 'differing': 0, 'missing': 0,
                       'extra': 0, 'repeated': 0, 'by_class': {}, 'differing_by_class': {}, 'differences': []}}


class Verify(TestCase):
    """What ``verify`` refuses."""

    def test_a_passing_receipt_passes(self) -> None:
        self.assertEqual(driver.verify(passing(), fixture=lambda: 'F'), [])

    def test_each_fault_is_named(self) -> None:
        cases = {
            'host': ('host', 'LibreOffice'), 'commit': ('commit', '0' * 40), 'mode': ('mode', 'words'),
            'modules': ('modules', {}), 'sources': ('sources', {}), 'fixture': ('fixture', 'G'),
            'outcome': ('outcome', 'failed'), 'build': ('host_build', ''),
        }
        for name, (key, value) in cases.items():
            with self.subTest(fault=name):
                found = {**passing(), key: value}
                self.assertEqual(len(driver.verify(found, fixture=lambda: 'F')), 1)
        for count in ('differing', 'missing', 'extra', 'repeated'):
            with self.subTest(count=count):
                found = passing()
                found['probes'] = {**found['probes'], count: 1}
                self.assertEqual(driver.verify(found, fixture=lambda: 'F'), [f'1 probes {count}.'])
        found = passing()
        found['probes'] = {**found['probes'], 'compared': driver.PROBES - 1}
        self.assertEqual(len(driver.verify(found, fixture=lambda: 'F')), 1)

        with TemporaryDirectory() as root:
            folder = Path(root)
            classes = ['first'] * 20 + ['late'] * 3
            expected = {(0, 1, n, 1): 0.0 for n in range(1, len(classes) + 1)}
            actual = {(0, 1, n, 1): -0.0 for n in range(1, len(classes))}
            actual[(0, 1, 24, 1)] = 0.0
            driver.engine_fixture.write_ledger(folder / 'expected.txt', expected)
            driver.engine_fixture.write_ledger(folder / 'actual.txt', actual)
            with (folder / 'actual.txt').open('a', encoding='ascii') as out:
                out.write(driver.engine_fixture.ledger_line((0, 1, 21, 1), 0.0))
            result = driver.counts(folder, classes)
            self.assertEqual((result['missing'], result['extra'], result['repeated']), (1, 1, 1))
            self.assertEqual((result['differing'], len(result['differences'])), (22, 20))
            self.assertEqual(result['differing_by_class'], {'first': 20, 'late': 2})

    def test_the_pinned_count_is_the_parity_test_s(self) -> None:
        import test_engine_market_parity

        self.assertEqual(driver.PROBES, test_engine_market_parity.HOST_PROBES)

    def test_the_script_runs_only_the_market_entry(self) -> None:
        script = (Path(driver.__file__).parent / 'engine_state_mac.applescript').read_text(encoding='utf-8')
        self.assertIn('if actionName is "market" then', script)
        self.assertEqual(script.count("!ParityMarket_RunIn\") arg1 (item 4 of argv)"), 1)
        book = Path(__file__)
        for pid in (None, '71'):
            with self.subTest(pid=pid), patch('engine_state_mac.Excel') as cls, patch('engine_state_mac.excel_build'):
                excel = cls.return_value
                excel.pid.return_value = pid
                excel.call.side_effect = ['policy-unchanged|/Excel.app/', 'ran', 'closed']
                host = driver.ExcelHost()
                if pid is None:
                    with self.assertRaises(ValueError):
                        host.run(book, book.parent)
                    excel.call.assert_not_called()
                else:
                    host.run(book, book.parent)
                    excel.call.assert_any_call('market', book, str(book.parent), timeout=1860)
                    excel.call.assert_called_with('close', book, timeout=660)
                    self.assertTrue(host.safe_to_discard)


class RouteInLibreOffice(TestCase):
    """The whole driver with LibreOffice in Excel's place."""

    def test_the_calc_route_writes_a_receipt_its_evidence_holds(self) -> None:
        with TemporaryDirectory(prefix='engine-market-mac-test-') as scratch:
            out = Path(scratch) / 'evidence'
            try:
                found = driver.run_route(out, driver.CalcHost(driver.CALC_LIMIT))
            except driver.engine_facts_mac.HostDidNotFinish as error:
                verdict, reason = parity.settle(error.outcome, required=parity.calc_required())
                if verdict == 'skip':
                    SKIPPED.append(f'{self.id()}: {reason}')
                    self.skipTest(reason)
                self.fail(reason)
            self.assertEqual(driver.check_evidence(out, found), [])
            problems = driver.verify(found, fixture=lambda: found['fixture'])
            self.assertEqual(problems, [f'The receipt is from LibreOffice, not {driver.EXCEL}.'])
            self.assertEqual((found['probes']['compared'], found['probes']['differing']), (driver.PROBES, 0))
            (out / 'receipt.json').write_text(json.dumps(found), encoding='utf-8')
            print(f'\nmarket Mac driver in LibreOffice: {found["probes"]["compared"]:,} probes, '
                  f'{found["probes"]["differing"]} differing, in {found["seconds"]} s')
