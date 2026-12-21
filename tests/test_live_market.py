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

    def test_rollbacks_are_exact_and_a_failed_restore_must_drop_the_key(self) -> None:
        """A one-bit change, missing result or a misleading current status cannot pass."""
        prior = {('Risk_Data', 'Z8'): 'prior', ('Risk_Trials', 'G8'): 1.,
                 ('Funding_Path_Data', 'C10'): 1., ('Risk_Data', 'Z11'): 137.}
        for mutation in ({('Risk_Trials', 'G8'): 1.0000000000000002},
                         {('Risk_Trials', 'G8'): '1'}, {('Risk_Data', 'Z11'): 138.},
                         {('Funding_Path_Data', 'C10'): 0.}, {('Risk_Trials', 'C42'): 1.}):
            with self.assertRaises(ValueError):
                market.identical('rollback', prior, prior | mutation)
        staged = {k: v for k, v in prior.items() if k != ('Risk_Data', 'Z8')}
        with self.assertRaises(ValueError):
            market.identical('interrupted', staged, prior)
