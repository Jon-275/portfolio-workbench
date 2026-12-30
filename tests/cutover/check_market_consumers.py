"""Retained K9 market readers must work without loading the retired formula modules."""
import ast
from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[2]
# tests/native_capture_acceptance.py left this list with cutover unit K9-4: its one mode left reads the saved
# pairs of a run and prices nothing, so it no longer imports the batch.
READERS = ('market_record', 'market_batch_probes', 'market_rerun_probes', 'market_transaction',
           'native_transactions', 'view_transaction', 'baseline_diff', 'native_excel_acceptance',
           'test_market_path_run', 'test_risk_no_calculated_reads',
           'test_native_capture_from_inputs', 'test_native_shared_state_verify', 'test_written_rows',
           'test_risk_market', 'test_risk_typed_guards')


class MarketConsumers(unittest.TestCase):
    """The order of trial and audit output fields belongs to the engine."""

    def test_pricing_readers(self):
        for name in READERS:
            path = ROOT / 'tests' / (name + '.py')
            imports = set()
            for node in ast.walk(ast.parse(path.read_text())):
                if isinstance(node, ast.ImportFrom):
                    imports.add(node.module)
                    if node.module == 'risk_engine':
                        imports.update('risk_engine.' + a.name for a in node.names)
                elif isinstance(node, ast.Import):
                    imports.update(a.name for a in node.names)
            self.assertNotIn('native_bootstrap', imports, name)
            self.assertIn('risk_engine.market_batch', imports, name)

    def test_physical_layout(self):
        from risk_engine.market_layout import funding_paths, trial
        import parity_fields
        import engine_market_layout
        import engine_market_status

        self.assertIs(parity_fields._funding, funding_paths)
        self.assertIs(engine_market_layout.trial, trial)
        self.assertIs(engine_market_layout.funding, funding_paths)
        self.assertIs(engine_market_status.funding, funding_paths)

    def test_retained_headers(self):
        from cutover.generator_headers import resolve_market_header
        from risk_engine import market_batch
        from collections import Counter
        import re

        names = Counter()
        for path in (ROOT / 'tools/vba/engine').glob('*.bas'):
            for key in re.findall(r"^' Python: (native_bootstrap:\w+)", path.read_text(), re.M):
                names[key] += 1
                self.assertIs(resolve_market_header(key), getattr(market_batch, key.split(':')[1]))
        self.assertEqual(sum(names.values()), 26)
        self.assertEqual(len(names), 6)
        with self.assertRaises(ValueError):
            resolve_market_header('native_bootstrap:bootstrap')
