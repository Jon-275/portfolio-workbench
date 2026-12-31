"""K9-1 inspection gate ownership without workbook construction."""
from hashlib import sha256
from itertools import product
import sys
from unittest import TestCase
from unittest.mock import patch


class ScenarioGates(TestCase):
    """Read the same authored checks before and after removing the trial generator."""

    def test_reader_has_no_generator_dependency(self) -> None:
        """Both state modes must be readable when the trial generator is unavailable."""
        with patch.dict(sys.modules, {'native_risk': None, 'native_random': None}):
            from risk_engine import scenario
            for catalog in (False, True):
                gates = scenario.catalog_trial_gates(with_state_catalog=catalog)
                self.assertEqual(len(gates), 1)
                self.assertIn('Risk_Settings!B30<=4294967295', next(iter(gates)))
            self.assertEqual(scenario.BATCH_HISTORY_HORIZON, 'MAX(Inputs!$B$53,105)')

    def test_generator_preserves_authored_checks(self) -> None:
        """Compare both base validations and every filing mode with their pre-move text."""
        import native_risk as generator
        import market_validation as rules

        self.assertIs(generator.filing_inspection_formula, rules.filing_inspection_formula)
        self.assertIs(generator._validation, rules.validation_formula)
        self.assertEqual(generator.BATCH_HISTORY_HORIZON, rules.BATCH_HISTORY_HORIZON)
        rows = [generator._validation(with_state_policy=state, with_funds=False) for state in (False, True)]
        rows.extend(generator.filing_inspection_formula(
            with_state_policy=p, with_irmaa_history=h, with_state_filing=f, with_state_catalog=c,
            with_state_table=t, with_funds=False) for p, h, f, c, t in product((False, True), repeat=5))
        # The exact expression text authored at 01c782af, before the move. Task cp6-u2 changed one text in it, put back here.
        self.assertEqual(sum(rules.LONGER_PLAN in row for row in rows), len(rows))
        authored = '\n'.join(rows).replace(rules.LONGER_PLAN, rules.V1_LONGER_PLAN)
        self.assertEqual(sha256(authored.encode()).hexdigest(),
                         '517ae16c5afed8987f98fda2a80c9e566dd77e5685f4a2845532f8c12fa41ecb')
