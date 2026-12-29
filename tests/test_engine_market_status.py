"""Candidate-only market freshness. Exercise dependencies separately from batch pricing."""
from __future__ import annotations

from unittest import TestCase

from openpyxl import Workbook, load_workbook

import engine_market_layout as layout
import engine_market_status as status
import native_results
import test_engine_status_formulas as calc

RANKS = ('Z12=1', 'Z13=2', 'Z14=2')
KEY = 'native-risk-v6|' + 'a' * 15200 + 'Plan'


def prior() -> dict[str, str]:
    """Read precisely the prior status and completeness rules before any candidate transformations."""
    entries: dict[str, str] = {}
    native_results._status(lambda cell, formula, style: entries.update({cell: formula[1:]}))
    return entries


class Binding(TestCase):
    def test_candidate_replaces_the_decision_only(self) -> None:
        """Check the exact set, helper size and all 26 original literal addresses."""
        old = prior()
        formulas = status.formulas(old['Z1'], RANKS)
        self.assertEqual(set(formulas), {'Z1', *(f'Z{r}' for r in range(15, 45))})
        self.assertTrue(all(0 < len(f) <= 800 for f in formulas.values()))
        ordered = (*range(5, 10), *range(29, 37), *range(14, 27))
        self.assertEqual(tuple(layout.SETTING_ROWS), ordered)
        for row, source in enumerate(layout.SETTING_ROWS, 15):
            rule = formulas[f'Z{row}']
            address = f'Risk_Settings!$B${source}'
            self.assertTrue(rule.startswith(f'IF(ISERROR({address}),"B{source}",'), rule)
            self.assertIn(f'ISNUMBER({address})', rule)
            self.assertIn(f'ISFORMULA({address})', rule)
            self.assertIn(f'SIGN({address}-TEXT({address}', rule)
        self.assertIn('Engine_BaseStatus', formulas['Z1'])
        self.assertIn('Z5', formulas['Z44'])
        self.assertNotIn('Risk_Trials!', formulas['Z1'])
        with self.assertRaises(ValueError):
            status.formulas(old['Z1'] + '+0', RANKS)
        with self.assertRaises(ValueError):
            status.formulas(old['Z1'], RANKS[:-1])


class Live(calc.CalcTestCase):
    def test_selected_trial_is_a_literal(self) -> None:
        """A formula returning the correct fixed ID is not an independent trial record."""
        import engine_market_ranks
        book = Workbook()
        sheet = book.active
        trials = book.create_sheet('Risk_Trials')
        funding = book.create_sheet('Funding_Path_Data')
        sheet['Z10'] = 3
        for row, rule in enumerate(engine_market_ranks.rank_checks(), 1):
            trials[f'A{7 + row}'] = '=2' if row == 2 else row
            funding[f'A{7 + row}'] = row
            sheet[f'Z{11 + row}'] = row
            sheet[f'Z{40 + row}'] = '=' + rule
        path = self.scratch / 'fixed-trials.xlsx'
        book.save(path)
        read = load_workbook(self.recalculated(path), data_only=True)
        self.assertEqual([read.active[f'Z{r}'].value for r in (41, 42, 43)], [True, False, True])

    def test_precedence_and_invalid_equal_value_edits(self) -> None:
        """Recalculate a long context and every independent cause of noncurrent results."""
        book = Workbook()
        paths = book.active
        paths.title = 'Engine_State'
        paths['BB3'], paths['AL3'] = KEY, 'OK'
        audits = book.create_sheet('Funding_Path_Data')
        for row in range(8, 11):
            audits[f'B{row}'], audits[f'GBH{row}'], audits[f'C{row}'] = KEY, KEY, 1
        values = {r: (r - 14) / 100 if 14 <= r <= 26 else 1 for r in layout.SETTING_ROWS}
        values.update({29: 2, 30: 137})
        cases = [('current', {}), ('stale', {'Y1': 'stale'}), ('stale', {'Y1': 'review'}),
                 ('stale', {'Y1': 'none'}), ('invalid', {'Y1': 'invalid'}), ('stale', {'Z8': KEY.lower()}),
                 ('incomplete', {'Z5': 'incomplete'}), ('incomplete', {'Z12': 2}),
                 ('missing', {'Z6': None}), ('missing', {'Y1': 'none', 'Z6': None}),
                 *((x, {'Y1': 'invalid', 'Z6': x}) for x in ('running', 'failed', 'cancelled')),
                 ('invalid', {'B30': True}), ('invalid', {'B30': '137'}), ('invalid', {'B30': None}),
                 ('invalid', {'B24': -1}),
                 *(('invalid', {f'B{row}': '=1/0'}) for row in layout.SETTING_ROWS),
                 *(('invalid', {f'B{row}': f'={values[row]}'}) for row in layout.SETTING_ROWS)]
        rules = status.formulas(prior()['Z1'], RANKS)
        for i, (_, changes) in enumerate(cases):
            sheet = book.create_sheet(f'Trial{i}')
            settings = book.create_sheet(f'Assumptions{i}')
            for row, literal in values.items():
                settings[f'B{row}'] = literal
            for key, value in {'Y1': 'current', 'Z5': 'current', 'Z6': 'complete', 'Z8': KEY,
                               'Z10': 2, 'Z11': 137, 'Z12': 1, 'Z13': 2, 'Z14': 2, **changes}.items():
                (settings if key.startswith('B') else sheet)[key] = value
            for key, rule in rules.items():
                sheet[key] = '=' + rule.replace('Risk_Settings!', settings.title + '!').replace('Engine_BaseStatus', '$Y$1')
        path = self.scratch / 'market-status.xlsx'
        book.save(path)
        read = load_workbook(self.recalculated(path), data_only=True)
        for i, (expected, changes) in enumerate(cases):
            with self.subTest(case=i, edits=list(changes)):
                trial = read[f'Trial{i}']
                self.assertEqual(trial['Z1'].value, expected)
                for slot, source in enumerate(layout.SETTING_ROWS, 15):
                    address = f'B{source}'
                    marker = trial[f'Z{slot}'].value
                    if changes.get(address) == '=1/0':
                        self.assertEqual(marker, address)
                    else:
                        self.assertIs(type(marker), bool)


class LiveMarketFreshness(TestCase):
    """Ensure a stale base or an equal-value market formula withholds the real product outputs."""

    @staticmethod
    def figure(address: str) -> float:
        """Return one law figure of the candidate."""
        import engine_candidate_workbook
        from workbook_formulas import FormulaView

        with FormulaView(engine_candidate_workbook.candidate()) as view:
            value = view.cell('Tax_Tables', address).value
        return float(str(value))

    def test_displays_follow_edits_without_a_second_batch(self) -> None:
        from pathlib import Path
        from tempfile import TemporaryDirectory

        import calc_binary
        import engine_candidate_workbook
        import engine_parity
        import engine_state_calc
        import market_transaction as market
        import view_transaction as view

        if not engine_parity.calc_required():
            self.skipTest('Full workbook lane requires ENGINE_PARITY_REQUIRE_CALC=1')
        book = engine_candidate_workbook.candidate()
        areas = ('?Engine_State!B2', '?Risk_Data!Z1', '?Risk~Results!B3', '?Risk~Results!F31',
                 '?Risk_Data!AG5', '?Summary!K22', '?Summary!F12', '?Path_Ledger!H3', 'Risk_Data!Z8', 'Risk_Data!Z12:Z14')
        steps = (
            ('priced', 'call ViewPath', 'current', 'current'),
            ('rename', 'plan 4 11 t Alternate', 'stale', 'stale'),
            ('restore', 'plan 4 11 t Example%20plan', 'current', 'current'),
            ('seed', engine_state_calc.command(('set', 'Risk_Settings', 'B30', 138)), 'current', 'stale'),
            ('typed', engine_state_calc.command(('formula', 'Risk_Settings', 'B30', '=137')), 'current', 'invalid'),
            ('undo', market.UNDO, 'current', 'current'),
            # An entry row and a law figure of v1.8.0: the plan is calculated again and the batch is not.
            ('share', f'plan 4 45 n {engine_state_calc.encode(0.5)}', 'current', 'stale'),
            ('share-undo', f'plan 4 45 n {engine_state_calc.encode(0.0)}', 'current', 'current'),
            ('law', engine_state_calc.command(('set', 'Tax_Tables', 'C413', 1.0)), 'current', 'stale'),
            ('law-undo', engine_state_calc.command(('set', 'Tax_Tables', 'C413', self.figure('C413'))), 'current', 'current'),
        )
        commands = ['call CalculatePlan', 'call CalculateMarket']
        for tag, action, _, _ in steps:
            again = ['call CalculatePlan'] if tag.startswith(('share', 'law')) else []
            commands.extend((action, *again, f'capture {tag} ' + ' '.join(areas)))
        # Input order is B5..9, B29..36, B14..26. A stale base must win over bad settings.
        error = '="x"+1'
        commands.extend((
            'capture baseline ' + ' '.join(view.AREAS),
            'plan 4 11 t Alternate',
            engine_state_calc.command(('formula', 'Risk_Settings', 'B14', error)),
            engine_state_calc.command(('formula', 'Risk_Settings', 'B29', error)),
            'run 100 0', 'plan 4 11 t Example%20plan', 'run 100 0',
            engine_state_calc.command(('set', 'Risk_Settings', 'B29', 1.0)),
            'run 200 0',
        ))
        with TemporaryDirectory() as tmp:
            root = Path(tmp).resolve()
            profile, plan, folder = root / 'profile', root / 'plan.xlsm', root / 'observed'
            risk = market.plan_copy(book, plan).risk
            self.assertFalse(risk.vary_inflation)
            commands.extend((
                engine_state_calc.command(('set', 'Risk_Settings', 'B14', risk.stress_returns[0])),
                engine_state_calc.command(('formula', 'Risk_Settings', 'B33', error)),
                'run 100 0',
                engine_state_calc.command(('set', 'Risk_Settings', 'B33', risk.inflation_sd)),
                'capture recovered ' + ' '.join(view.AREAS),
                # A damaged check must stop both actions before their read-stage fault.
                engine_state_calc.command(('formula', 'Risk_Data', 'Z28', '=1/0')),
                'run 101 0', 'run 201 0',
            ))
            created = engine_parity.create_profile(profile)
            self.assertEqual(created.status, 'done', created)
            calc_binary.install(profile, market=True)
            result = engine_state_calc.run_commands(profile, plan, folder, commands, limit=600)
            self.assertEqual(result.outcome.status, 'done', result)
            self.assertEqual(result.results[7:], (
                'run 100 0 -> failed|Calculation stopped. Calculate the plan before the market results.',
                'run 100 0 -> failed|Calculation stopped. Calculation error at Risk_Settings!B29',
                'run 200 0 -> failed|Calculation stopped. Calculation error at Risk_Settings!B14',
                'run 100 0 -> failed|Calculation stopped. Calculation error at Risk_Settings!B33',
                'run 101 0 -> failed|Calculation stopped. Check the market input diagnostics.',
                'run 201 0 -> failed|Calculation stopped. Check the market input diagnostics.',
            ))
            calls = [action for action in commands if action.startswith('call ')]
            for action, line in zip(calls, result.results[:7], strict=True):
                market.check_success(line, action.split()[1])
            snapshots = {}
            for tag, _, base, market_state in steps:
                flags, cells = market.parse((folder / (tag + '.txt')).read_text('utf-8').splitlines(), areas)
                snapshots[tag] = flags, cells
                self.assertEqual(cells['Engine_State', 'B2'], base, tag)
                self.assertEqual(cells['Risk_Data', 'Z1'], market_state, tag)
                self.assertEqual(cells['Path_Ledger', 'H3'], 'current' if market_state == 'current' else 'stale', tag)
                self.assertTrue(cells['Risk_Data', 'Z8'], tag)
                for row in (8, 12, 13, 14):
                    key = 'Risk_Data', 'Z' + str(row)
                    self.assertEqual(cells[key], snapshots['priced'][1][key], tag)
                current = market_state == 'current'
                self.assertEqual(('Risk_Data', 'AG5') in cells, current, tag)
                self.assertEqual(('Risk Results', 'F31') in cells, current, tag)
                messages = {'current': 'Risk results are current.',
                            'stale': 'Risk results are out of date. Run market risk to update them.',
                            'invalid': 'Risk results are unavailable. Review the plan and risk assumptions.'}
                self.assertEqual(cells.get(('Summary', 'K22')), messages[market_state] if base == 'current' else None, tag)
                if current:
                    self.assertRegex(cells['Summary', 'F12'], r'^[01] of 1 paths$')
                else:
                    self.assertNotIn(('Summary', 'F12'), cells, tag)
                # The plan's banner comes first, then what is wrong with the batch.
                self.assertRegex(cells['Risk Results', 'B3'], '^Scenario ' if current else 'Calculate[.]$' if base == 'stale'
                                 else messages[market_state], tag)
            self.assertEqual(snapshots['restore'], snapshots['priced'])
            for tag in ('share-undo', 'law-undo'):
                self.assertEqual(snapshots[tag], snapshots['priced'], tag)
            before, after = (market.parse((folder / f'{tag}.txt').read_text('ascii').splitlines(), view.AREAS)
                             for tag in ('baseline', 'recovered'))
            self.assertEqual(before[0], after[0])
            market.identical('recovered', before[1], after[1])
            self.assertEqual(snapshots['undo'], snapshots['priced'])
