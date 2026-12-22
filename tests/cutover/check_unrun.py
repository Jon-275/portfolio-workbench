"""P2 makes an unrun market distinct from partial evidence. P1 remains the default."""
from __future__ import annotations

from unittest import TestCase

from lxml import etree

import engine_candidate as builder
import engine_market_ranks as ranks
import engine_market_status as status
import engine_view_layout as view
import native_results
import risk_presentation as reports


def release() -> dict[str, str]:
    """Start from the two status formulas authored in the draft."""
    found = {}
    native_results._status(lambda address, formula, style: found.update({address: formula[1:]}))
    return found


class UnrunMarket(TestCase):
    """Structural controls for paths to be exercised with Calc at the switch."""

    def test_unrun_requires_empty_captures(self) -> None:
        """Every written rectangle and both saved identities must be empty."""
        source = release()
        args = source['Z1'], ranks.rank_checks()
        original = status.formulas(*args)
        self.assertNotIn('"none"', original['Z1'])
        changed = status.formulas(*args, trial_status=source['Z5'])
        self.assertEqual(changed['Z1'].replace('IF(Engine_MarketEmpty,"none","missing")', '"missing"'),
                         original['Z1'])
        self.assertEqual(changed['Z45'], 'COUNTA(Engine_Out_MarketTrials,Engine_Out_MarketIDs,'
                         'Engine_Out_MarketHeader,Engine_Out_MarketDetails,Engine_Out_MarketPaths,'
                         'Engine_Out_MarketPathIDs,Engine_MarketContext,Engine_Out_Path_Ledger,Engine_ViewContext)=0')
        trial = changed['Z5']
        for key, cell in [('Engine_PairIDsValid', 'Z46'), ('Engine_StressIDsValid', 'Z47')]:
            self.assertEqual(status.HELPERS[key], f'Risk_Data!${cell[0]}${cell[1:]}')
            trial = trial.replace(key + '=TRUE', changed[cell].removeprefix('IFERROR(AND(').removesuffix('),FALSE())'))
        self.assertEqual(trial, source['Z5'])
        self.assertNotIn('Z8', trial)
        self.assertLess(max(map(len, changed.values())), 800)
        with self.assertRaises(ValueError):
            status.formulas(*args, trial_status='TRUE')

    def test_view_validation(self) -> None:
        """The helper expansion must recover all original tests in the same order."""
        style = dict.fromkeys(('title', 'header', 'money', 'integer', 'grey', 'request', 'marker'), 0)
        sheet = etree.fromstring(view.worksheet(style, split_checks=True))
        formulas = {c.get('r'): c.findtext(view.X + 'f') for c in sheet.iter(view.X + 'c')
                    if c.find(view.X + 'f') is not None}
        expanded = formulas['H3']
        for name, address in view.HELPERS.items():
            rule = formulas[address.split('!')[1].replace('$', '')]
            expanded = expanded.replace(name + '=TRUE', rule.removeprefix('IFERROR(AND(').removesuffix('),FALSE())'))
        self.assertEqual(expanded, view.status_formula())
        self.assertLess(max(map(len, formulas.values())), 800)

    def test_prompts(self) -> None:
        """A partial run must show the incomplete message instead of inviting a first run."""
        for prompt in (reports.status_message(), reports.short_status()):
            result = builder._distinguish_unrun(prompt)
            self.assertIn('OR(Risk_Data!$Z$1="incomplete",Risk_Data!$Z$1="missing")', result)
            self.assertEqual(builder._distinguish_unrun(result), result)
