"""A market publication owns six output ranges and one final key.

Cancelling or rolling back preserves the prior batch exactly. An interrupted
write can leave trial data but cannot leave a current key. No market action
may replace the base plan, its live status, or unrelated workbook data.
"""

import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import calc_binary
import engine_candidate_workbook
import engine_parity as parity
from fund_overlay import with_classes
from input_order import ENTRIES
import market_transaction as market


class LiveMarketTransaction(unittest.TestCase):
    def test_market_publication_and_recovery(self) -> None:
        """Use the real product macros, including hooks on both sides of the write boundary."""
        if not parity.calc_required():
            self.skipTest('Full workbook lane requires ENGINE_PARITY_REQUIRE_CALC=1')
        book = engine_candidate_workbook.candidate()
        if target := os.environ.get('MARKET_TRANSACTION_DIR'):
            root = Path(target).resolve()
            root.mkdir(parents=True, exist_ok=False)
            print(market.run(book, root))
        else:
            with TemporaryDirectory() as tmp:
                print(market.run(book, Path(tmp).resolve()))


class RankReload(unittest.TestCase):
    """Check the raw trial order, the actual saved file, and a forced 15-digit round trip."""

    AREAS = ('?Risk_Data!Z1', '?Risk_Data!Z5', 'Risk_Data!Z12:Z14', '?Risk_Data!AX5:AX7',
             'Funding_Path_Data!A8:A10', 'Risk_Trials!G8:G9', '?Summary!K22', '?Summary!F12')

    def check_capture(self, folder: Path, *, mismatch: bool = False) -> list[float]:
        """The trial IDs must agree across the raw rank, audit and displayed path."""
        _, observed = market.parse((folder / 'ranks.txt').read_text('ascii').splitlines(), self.AREAS)
        balances = [observed.pop(('Risk_Trials', key)) for key in ('G8', 'G9')]
        expected = {('Risk_Data', 'Z5'): 'current', ('Risk_Data', 'Z1'): 'incomplete' if mismatch else 'current'}
        for i, code in enumerate((2., 1., 1.)):
            expected['Funding_Path_Data', f'A{i + 8}'] = code
            expected['Risk_Data', f'Z{i + 12}'] = 1. if mismatch else code
            if not mismatch:
                expected['Risk_Data', f'AX{i + 5}'] = code
        expected['Summary', 'K22'] = ('The risk run is incomplete. Run it again.' if mismatch
                                      else 'Risk results are current.')
        if not mismatch:
            count = observed.pop(('Summary', 'F12'))
            self.assertRegex(count, r'^[012] of 2 paths$')
        market.identical(folder.name, expected, observed)
        self.assertTrue(all(isinstance(v, float) for v in balances))
        return balances

    def test_two_pair_rank_survives_save(self) -> None:
        """A saved tie must not reorder ranks, and a mismatched witness must hide them."""
        if not parity.calc_required():
            self.skipTest('Full workbook lane requires ENGINE_PARITY_REQUIRE_CALC=1')
        from market_full import _expected
        from risk_engine.report import ending_cents
        from v170_precision import saved_precision

        # LibreOffice 24.2 misreads a number with more than 17 decimal places, so B31 has 17.
        with TemporaryDirectory() as tmp:
            root = Path(tmp).resolve()
            plan, profile, first = root / 'plan.xlsm', root / 'profile', root / 'run'
            market.write_values(engine_candidate_workbook.candidate(), plan, with_classes({
                'Plan Inputs': {ENTRIES['D53']: 36}, 'Risk_Settings': {'B29': 2, 'B30': 19, 'B31': 1.77866056326e-06, 'B32': 0}}))
            market.verify_engine_candidate(plan)
            expected, _ = _expected(market.load_plan_inputs(plan))
            balances = [expected[1, i, 0, 6] for i in (1, 2)]
            self.assertEqual(list(map(ending_cents, balances)), [6737232, 6737231])
            self.assertEqual([expected[6, i, 0, 1] for i in (1, 2, 3)], [2, 1, 1])
            created = parity.create_profile(profile)
            self.assertEqual(created.status, 'done', created)
            calc_binary.install(profile, market=True)
            capture = ' '.join(('capture', 'ranks', *self.AREAS))
            run = market.calc.run_commands(profile, plan, first, [
                'call CalculatePlan', 'call CalculateMarket', capture, 'save market.xlsx'], limit=600)
            self.assertEqual(run.outcome.status, 'done', run)
            self.assertEqual([line.split('|')[0] for line in run.results[:2]],
                             ['call CalculatePlan -> done', 'call CalculateMarket -> done'])
            self.assertEqual(len(run.results), 3)
            self.assertEqual(run.results[-1], 'save market.xlsx -> automatic calculation True')
            market.check_success(run.results[0], 'CalculatePlan')
            market.check_success(run.results[1], 'CalculateMarket')
            self.assertEqual(self.check_capture(first), balances)

            # The saved .xlsx has no VBA. Recalculate without a writer or any rerun of the market.
            driver = market.calc.DRIVER.read_text('ascii')
            anchor = '        Case "save"'
            self.assertEqual(driver.count(anchor), 1)
            driver = driver.replace(anchor, """        Case "capture"
            mDocument.calculateAll()
            MarketCapture words
""" + anchor)
            driver += '\n' + Path(__file__).with_name('calc_market_reports.bas').read_text('ascii')
            parity.install_profile(profile, {'ParityCodec': parity.harness_sources()['ParityCodec'],
                                             'EngineStateDriver': driver})
            saved, rounded, wrong = first / 'market.xlsx', root / 'rounded.xlsx', root / 'wrong.xlsx'
            tied = [saved_precision(v) for v in balances]
            self.assertEqual(list(map(ending_cents, tied)), [6737232, 6737232])
            market.write_values(saved, rounded, {'Risk_Trials': dict(zip(('G8', 'G9'), tied, strict=True))})
            market.write_values(rounded, wrong, {'Risk_Data': {'Z12': 1}})
            for book in (saved, rounded, wrong):
                with self.subTest(reopen=book.name):
                    folder = root / book.stem
                    result = market.calc.run_commands(profile, book, folder, [capture], limit=180)
                    self.assertEqual(result.outcome.status, 'done', result)
                    actual = self.check_capture(folder, mismatch=book == wrong)
                    for amount, raw, rounded_value in zip(actual, balances, tied, strict=True):
                        self.assertIn(amount, (raw, rounded_value) if book == saved else (rounded_value,))


class MarketControls(unittest.TestCase):
    def test_profile_extension_only_reads(self) -> None:
        """The Calc profile registers one extra command without altering workbook code."""
        with patch.object(parity, 'install_profile') as install:
            calc_binary.install(Path('unused'))
            normal = install.call_args.args[1]['EngineStateDriver']
            calc_binary.install(Path('unused'), market=True)
            driver = install.call_args.args[1]['EngineStateDriver']
        self.assertNotIn('MarketCapture', normal)
        self.assertIn('Case "capture"', driver)
        self.assertEqual(normal.split('Private Sub RunCommand')[0], driver.split('Private Sub RunCommand')[0])
        extra = driver.split('Private Sub MarketCapture', 1)[1]
        self.assertIn('queryContentCells(23)', extra)
        for forbidden in ('calculateAll', 'CallEngine', 'setValue', 'setString', 'clearContents', 'storeToURL'):
            self.assertNotIn(forbidden, extra)

    def test_terminal_hooks_are_reached_and_distinct(self) -> None:
        """A generic error, dropped command, early cancellation or cleanup problem must fail."""
        commands = market.commands()
        for command in ('call CalculatePlan', 'run 103 2', 'run 103 39', 'run 102 2',
                        'run 105 6', 'run 105 7', 'run 106 3', 'run 108 7'):
            self.assertEqual(commands.count(command), 1)
        self.assertEqual(commands.count('call CalculateMarket'), 3)
        lines = [f'{s.action} -> {s.outcome}|' + ' '.join(s.required) for s in market.STEPS if s.outcome]
        lines += [f'yields {tag} 1' for tag in ('first', 'last', 'retry', 'final')]
        market.outcomes(lines)
        for old, new in [('yields last 1', 'yields last 0'), ('run 103 39', 'run 103 2'), ('after path 1.', 'before the first path.'),
                         ('Injected fault before market path 1001.', 'Bad type.'),
                         ('the context was written.', 'the write stopped after 6 sheets.'),
                         ('done|', 'done|Could not refresh the workbook.')]:
            with self.subTest(change=old), self.assertRaises(ValueError):
                market.outcomes([line.replace(old, new) for line in lines])
        with self.assertRaises(ValueError):
            market.outcomes(lines[:-1])

    def test_live_receipt_rejects_truncation_extra_or_duplicate_values(self) -> None:
        """A block receipt is required even when the entire rectangle was blank."""
        area = 'Risk_Trials!A8:JZ42'
        rows = ['protected 110', area, '8 1 n 0 67108864 0 -52', '8 2 t native-risk-v6|x', 'end']
        self.assertEqual(market.parse(rows, [area])[1]['Risk_Trials', 'B8'], 'native-risk-v6|x')
        for change in (rows[:-1], rows[:1] + rows[2:], rows[:-1] + rows[-2:], rows + ['end'],
                       rows[:2] + ['8 287 t outside', 'end']):
            with self.subTest(change=change), self.assertRaises(ValueError):
                market.parse(change, [area])

    def test_success_with_cleanup_warning_is_refused(self) -> None:
        """Allow only the known Calc notice for the affected action."""
        prefix = 'call CalculateMarket -> done|'
        notice = ('The detailed protection settings of 3 sheets could not be read, '
                  'so they were protected again without them.')
        for details in ('', notice):
            market.check_success(prefix + details, 'CalculateMarket')
        for extra in (' Could not refresh.', ' Excel settings could not be restored.',
                      ' Results are marked as not current.', ' Unknown warning.'):
            with self.assertRaises(ValueError):
                market.check_success(prefix + notice + extra, 'CalculateMarket')
        with self.assertRaises(ValueError):
            market.check_success(prefix + notice.replace('3 sheets', '1 sheets'), 'CalculateMarket')

    def test_saved_rank_receipt_checks_display_and_funding_ids(self) -> None:
        """A correct status alone cannot hide a stale report or substituted funding path."""
        one, two = (market.fixture.encode(v) for v in (1., 2.))
        lines = ['protected 11', '?Risk_Data!Z1', '1 26 t current', '?Risk_Data!Z5', '5 26 t current',
                 'Risk_Data!Z12:Z14', f'12 26 n {two}', f'13 26 n {one}', f'14 26 n {one}',
                 '?Risk_Data!AX5:AX7', f'5 50 n {two}', f'6 50 n {one}', f'7 50 n {one}',
                 'Funding_Path_Data!A8:A10', f'8 1 n {two}', f'9 1 n {one}', f'10 1 n {one}',
                 'Risk_Trials!G8:G9', f'8 7 n {two}', f'9 7 n {one}',
                 '?Summary!K22', '22 11 t Risk results are current.', '?Summary!F12', '12 6 t 2 of 2 paths', 'end']
        with TemporaryDirectory() as tmp:
            folder = Path(tmp)
            file = folder / 'ranks.txt'
            file.write_text('\n'.join(lines), 'ascii')
            self.assertEqual(RankReload().check_capture(folder), [2., 1.])
            for i in (6, 10, 14):
                changed = lines.copy()
                changed[i] = changed[i].replace(two, one)
                file.write_text('\n'.join(changed), 'ascii')
                with self.subTest(line=i), self.assertRaises(ValueError):
                    RankReload().check_capture(folder)

    def test_rollbacks_are_exact_and_a_failed_restore_must_drop_the_key(self) -> None:
        """A one-bit change, missing result or a misleading current status cannot pass."""
        prior = {('Risk_Data', 'Z8'): 'prior', ('Risk_Trials', 'G8'): 1.,
                 ('Funding_Path_Data', 'C10'): 1., ('Risk_Data', 'Z11'): 137., ('Risk_Data', 'Z12'): 1.}
        for mutation in ({('Risk_Trials', 'G8'): 1.0000000000000002},
                         {('Risk_Trials', 'G8'): '1'}, {('Risk_Data', 'Z11'): 138.}, {('Risk_Data', 'Z12'): 2.},
                         {('Funding_Path_Data', 'C10'): 0.}, {('Risk_Trials', 'C42'): 1.}):
            with self.assertRaises(ValueError):
                market.identical('rollback', prior, prior | mutation)
        staged = {k: v for k, v in prior.items() if k != ('Risk_Data', 'Z8')}
        with self.assertRaises(ValueError):
            market.identical('interrupted', staged, prior)
