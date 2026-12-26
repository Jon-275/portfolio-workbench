"""I15 offline map controls. Read declarations only, without importing a recorder test."""
from __future__ import annotations

import ast
from pathlib import Path
import shutil
from tempfile import TemporaryDirectory
from unittest import TestCase

from cutover.audit_chain import audit_chain

ROOT = Path(__file__).resolve().parents[2]


class AuditChain(TestCase):
    """Enumerate concrete methods in the recorded modules as a small stand-in for the catalog."""

    @classmethod
    def setUpClass(cls) -> None:
        """Obtain IDs directly from their definitions without executing checks."""
        cls.ids = {f'{path.stem}.{group.name}.{method.name}'
                   for pattern in ('test_risk_*_record.py', 'test_policy_*.py') for path in (ROOT / 'tests').glob(pattern)
                   for group in ast.parse(path.read_bytes()).body if isinstance(group, ast.ClassDef)
                   for method in group.body if isinstance(method, ast.FunctionDef) and method.name.startswith('test_')}

    def test_chain(self) -> None:
        """Both multi-section records and S1c's shared base are explicit."""
        result = audit_chain(ROOT, self.ids)
        self.assertFalse(result['entry_accepted'])
        pairs = result['pairs']
        self.assertEqual(len(pairs), 8)
        self.assertEqual(pairs[0]['before'], 'python_v170')
        self.assertEqual(pairs[0]['sections'], ['S1a', 'S1b'])
        self.assertEqual(pairs[4]['sections'], ['S4a', 'S4b', 'S4c'])
        self.assertEqual(pairs[1]['base_record'], 'python_s1b')
        self.assertEqual(pairs[1]['test'], 'test_risk_market_record.RecordTests.'
                          'test_the_record_agrees_with_the_movement_file_and_the_pins')
        self.assertIn('s1b_market_with_the_s1c_movement', pairs[1]['market_test'])
        self.assertEqual([p['after'] for p in pairs[:-1]], [p['before'] for p in pairs[1:]])
        self.assertEqual(pairs[-1]['after'], 'python_ls')
        self.assertEqual(result['engine']['machine'], 'darwin-arm64')
        self.assertEqual(result['engine']['test'], 'test_policy_h1_1.Movement.test_chain_is_the_engine_now')
        for item in [*pairs, result['engine']]:
            with self.subTest(item=item['stage']), self.assertRaisesRegex(ValueError, item['stage']):
                audit_chain(ROOT, self.ids - {item['test']})

    def test_unregistered_snapshot(self) -> None:
        """A later re-record requires its own registered predecessor and test."""
        with TemporaryDirectory() as folder:
            root = Path(folder)
            for path in (ROOT / 'tests/golden').glob('python_*/MANIFEST.json'):
                dest = root / path.relative_to(ROOT)
                dest.parent.mkdir(parents=True)
                shutil.copyfile(path, dest)
            (root / 'tests/golden/python_k8').mkdir()
            with self.assertRaisesRegex(ValueError, 'python_k8'):
                audit_chain(root, self.ids)
