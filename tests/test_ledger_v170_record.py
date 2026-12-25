"""The v1.7.0 saved-ledger record (``tests/golden/ledger_v170``): its recorder, its pins, and its use by v1.7.0.

The record is end-state 4's oracle for the formula fields of the 52 recorded plans (unit K-6a,
council finding: the Texas Example alone left 72 of the 126 new fields zero or blank in every
compared year). It is recorded by the v1.7.0 tree only, into an empty folder; and the shared
recorder module ``python_baseline`` must still import and run there, so a household can still be
added by the v1.7.0 engine (the recorder rule of build-common).
"""

from __future__ import annotations

import builtins
import importlib
import json
import sys
import types
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any

from openpyxl import Workbook

import ledger_v170_record as record_module
import python_baseline
from risk_engine import ledger

ROOT = Path(__file__).resolve().parents[1]
# The manifest's hash; it names the hash of every household file. A new recording changes it in a reviewed change.
MANIFEST_DIGEST = 'fe237bbd1f3eb2cd95c791e2179a654e6a02d56b2593d6e91b2adbde4c00947c'


class RecorderTests(unittest.TestCase):
    """What the recorder refuses, and what it stores."""

    def test_only_the_v170_tree_clean_into_an_empty_folder(self) -> None:
        """Another tools tree, an uncommitted tools change or a folder that holds files is refused."""
        with TemporaryDirectory() as temporary:
            folder = Path(temporary)
            tree = python_baseline.ENGINE_TREE
            self.assertIn('v1.7.0 tree', record_module.refusal('0' * 40, '', folder))
            self.assertIn('uncommitted', record_module.refusal(tree, ' M tools/x.py', folder))
            self.assertIsNone(record_module.refusal(tree, '', folder))
            (folder / 'a.json.gz').write_bytes(b'')
            self.assertIn('empty folder', record_module.refusal(tree, '', folder))

    def test_capture_keeps_types_and_drops_trailing_blanks(self) -> None:
        """Numbers are stored as hex floats, text as text, trailing blanks dropped; ``saved`` reads them back."""
        with TemporaryDirectory() as temporary:
            path = Path(temporary) / 'book.xlsx'
            book = Workbook()
            sheet = book.active
            sheet.title = 'Projection'
            sheet['A5'], sheet['A6'], sheet['B5'], sheet['B7'] = 0.1, 2.5, 'Start', 'OK'
            book.save(path)
            household = python_baseline.Household('h', 'constructed', 'h')
            stored = record_module.capture(path, household, {'Projection': ('A', 'B', 'C')}, 5, 9)
        self.assertEqual(stored['cells']['Projection'], {'A': [(0.1).hex(), (2.5).hex()], 'B': ['Start', None, 'OK'],
                                                         'C': []})
        self.assertEqual(record_module.saved(stored), {('Projection', 5, 'A'): 0.1, ('Projection', 6, 'A'): 2.5,
                                                       ('Projection', 5, 'B'): 'Start', ('Projection', 7, 'B'): 'OK'})
        self.assertEqual(record_module.counts(stored), {'cells': 4, 'numbers': 2})

    def test_the_field_list_is_the_registrys_release_fields(self) -> None:
        """The recorder reads the 222 v1.7.0 fields of the five release ledgers, in the registry's order."""
        columns = record_module.release_fields()
        self.assertEqual(sum(map(len, columns.values())), 222)
        self.assertEqual(columns, {sheet: tuple(item.v170_column for item in ledger.COLUMNS[sheet] if item.v170_column)
                                   for sheet in record_module.RELEASE_SHEETS})


class SharedRecorderTests(unittest.TestCase):
    """``python_baseline`` and ``funding_seam`` still work on the v1.7.0 engine, which has no recorded solver."""

    def test_funding_seam_imports_without_the_funding_record(self) -> None:
        """``funding_seam`` imports where ``risk_engine.funding`` has no ``FundingRecord`` (the v1.7.0 engine)."""
        real = importlib.import_module('risk_engine.funding')
        older = types.ModuleType('risk_engine.funding')
        setattr(older, 'FundingResult', real.FundingResult)
        saved = {name: sys.modules.get(name) for name in ('risk_engine.funding', 'funding_seam')}
        sys.modules['risk_engine.funding'] = older
        sys.modules.pop('funding_seam', None)
        try:
            seam = importlib.import_module('funding_seam')
            self.assertTrue(callable(seam.observed))
        finally:
            for name, module in saved.items():
                if module is None:
                    sys.modules.pop(name, None)
                else:
                    sys.modules[name] = module

    def test_the_solver_seam_follows_the_engine(self) -> None:
        """On an engine with ``solve_funding_recorded`` the run observes it; on v1.7.0's, ``solve_funding``."""
        found: list[Any] = []
        v170 = types.SimpleNamespace(solve_funding=lambda *arguments: 'result')
        name, solver = python_baseline.observed_solver(v170, found.append)
        self.assertEqual((name, solver(1, 2), found), ('solve_funding', 'result', ['result']))
        found.clear()
        recorded = types.SimpleNamespace(solve_funding_recorded=lambda *arguments: ('result', 'record'),
                                         solve_funding=builtins.print)
        name, solver = python_baseline.observed_solver(recorded, found.append)
        self.assertEqual((name, solver(1), found), ('solve_funding_recorded', ('result', 'record'), ['result']))


class RecordTests(unittest.TestCase):
    """The stored record: 52 households, written by the v1.7.0 tree, every file named by the pinned manifest."""

    def test_the_manifest_is_pinned_and_names_every_file(self) -> None:
        """The manifest's digest is pinned; it names each household file's hash and the v1.7.0 tree and fields."""
        import hashlib
        self.assertEqual(record_module.manifest_digest(), MANIFEST_DIGEST)
        manifest = json.loads((record_module.GOLDEN / record_module.MANIFEST_FILE).read_text())
        baseline = json.loads((python_baseline.GOLDEN / python_baseline.MANIFEST_FILE).read_text())
        self.assertEqual((manifest['engine_commit'], manifest['tools_tree']),
                         (baseline['engine_commit'], python_baseline.ENGINE_TREE))
        self.assertEqual(manifest['fields_digest'], record_module.fields_digest(record_module.release_fields()))
        self.assertEqual([entry['household'] for entry in manifest['households']],
                         [household.name for household in python_baseline.households()])
        for entry in manifest['households']:
            path = record_module.GOLDEN / f'{entry["household"]}.json.gz'
            self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(), entry['sha256'])
            self.assertEqual(record_module.counts(record_module.read(entry['household'])),
                             {'cells': entry['cells'], 'numbers': entry['numbers']})
        print(f'\nledger_v170: {manifest["totals"]}')


if __name__ == '__main__':
    unittest.main()
