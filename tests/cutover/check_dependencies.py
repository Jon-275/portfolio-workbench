"""Adversarial fixtures for the disposable dependency preview. Run this file explicitly with -I."""

from __future__ import annotations

from hashlib import sha256
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from dependency_inventory import compare, inventory, replay  # noqa: E402
from holder_challenges import declared_holders, divergences, site_counts, wrapper_sites  # noqa: E402


SOURCES = {
    'tools/native_bootstrap.py': 'def planned_openings(): pass\n',
    'tools/native_random.py': 'def next_word(): pass\n',
    'tests/probe.py': 'import native_bootstrap as host\n\ndef caller():\n    return host.planned_openings()\n',
    'tests/export.py': 'from probe import host as source\n',
    'tests/reader.py': 'from export import source\nclass Tape(source.MarketTapeReceipt): pass\n',
    'tests/later.py': 'def call():\n    from native_random import next_word\n    return next_word()\n',
    'tests/plugin.py': 'from importlib import import_module as load\nload("native_bootstrap")\nload(name)\n',
    'tools/build_model.sh': '"$python" "$dir/native_bootstrap.py"\n',
    'tests/test_reader.py': '# native_bootstrap\nprint("native_bootstrap.py")\n',
}

CENT = """from workbook_cent_requests import cent_run
from risk_engine.annual import reconcile
import h2_undone
import funding_s3

def show(model):
    walk = model.run(model.baseline_returns, audit=True)
    with cent_run():
        with h2_undone.undone():
            old = reconcile(model, model.run(model.baseline_returns, audit=True))
    with funding_s3.undone():
        previous = model.run(model.baseline_returns, audit=True)
    with cent_run():
        held = model.run(model.baseline_returns, audit=True)
        receipt = reconcile(model, held)
    return walk.years, old, previous, receipt
"""


class Challenge(unittest.TestCase):
    def test_routes(self) -> None:
        counts = inventory(SOURCES)
        graph = counts['reach']['native_bootstrap']
        self.assertEqual(graph['direct'], ['tests/plugin.py', 'tests/probe.py', 'tools/build_model.sh'])
        self.assertEqual(graph['indirect'], ['tests/export.py', 'tests/reader.py'])
        self.assertIn('tests/later.py', counts['reach']['native_random']['direct'])
        self.assertIn('native_bootstrap.MarketTapeReceipt', str(counts['uses']['tests/reader.py']))
        self.assertIn('lazy', str(counts['imports']['tests/later.py']))
        self.assertIn('load(name)', str(counts['unresolved']))
        self.assertEqual({entry[1] for entry in counts['mentions']['native_bootstrap']['tests/test_reader.py']},
                         {'comment', 'control-string'})
        compare(counts, inventory(dict(reversed(list(SOURCES.items())))))

    def test_script_and_late_access(self) -> None:
        launcher = "subprocess.run([sys.executable, str(tools / 'native_bootstrap.py')])"
        source = ("import native_bootstrap as b\nvia = b\n"
                  "def call(): return getattr(via, 'build_captures')()")
        got = inventory({**SOURCES, 'tests/cli.py': launcher, 'tests/get.py': source})
        self.assertIn('tests/cli.py', got['reach']['native_bootstrap']['direct'])
        self.assertIn('build_captures', str(got['dynamic_attributes']['tests/get.py']))
        self.assertEqual(got['exports']['get.via'], 'native_bootstrap')
        self.assertIn('tests/get.py', got['uses'])

    def test_dynamic_module_registry(self) -> None:
        source = ("import sys as runtime\nfrom sys import modules as all_modules\n"
                  "for name in ('native_bootstrap', 'other'):\n    mod = runtime.modules[name]\n"
                  "mod = all_modules.get(name)\nfor name, mod in tuple(runtime.modules.items()): pass\n")
        result = inventory({**SOURCES, 'tests/test_pilot.py': source})
        routes = result['registry']['tests/test_pilot.py']
        self.assertEqual([r[2] for r in routes],
                         ['runtime.modules[name]', 'all_modules.get(name)', 'runtime.modules.items()'])
        self.assertIn('tests/test_pilot.py', result['mentions']['native_bootstrap'])
        self.assertNotIn('tests/test_pilot.py', result['reach']['native_bootstrap']['direct'])

    def test_evidence_roundtrip(self) -> None:
        import json
        evidence = inventory(SOURCES)
        blob = json.dumps(evidence, sort_keys=True, separators=(',', ':')).encode() + b'\n'
        digest = sha256(blob).hexdigest()
        replay(blob, digest, evidence)
        with self.assertRaisesRegex(ValueError, 'digest'):
            replay(blob, '0' * 64, evidence)
        for bad in (b' ' + blob, b'{"imports":{},' + blob[1:]):
            with self.subTest(size=len(bad)), self.assertRaisesRegex(ValueError, 'canonical'):
                replay(bad, sha256(bad).hexdigest(), evidence)
        with self.assertRaisesRegex(ValueError, 'drift'):
            replay(blob, digest, {**evidence, 'tree': 'another'})

    def test_graph_mutants(self) -> None:
        manifest = inventory(SOURCES)
        for before, after, reason in [
            ('import native_bootstrap as host', '# native_bootstrap', 'imports'),
            ('caller()', 'renamed()', 'uses'),
            ('caller()', 'caller(host)', 'shadow'),
            ('return host', 'host = other\n    return host', 'shadow'),
            ('planned_openings()', 'run()', 'uses'),
        ]:
            with self.subTest(reason=reason, mutation=after):
                src = SOURCES['tests/probe.py'].replace(before, after)
                with self.assertRaisesRegex(ValueError, reason):
                    compare(manifest, inventory({**SOURCES, 'tests/probe.py': src}))
        with self.assertRaisesRegex(ValueError, 'imports'):
            compare(manifest, inventory({**SOURCES, 'tests/export.py': 'source = None'}))

    def test_wrapper_scope(self) -> None:
        expected = [('show', 'reconcile', 'h2'), ('show', 'reconcile', 'cent')]
        wrapper_sites(CENT, expected, {'show': 'walk'})
        for old, new in [
            ('    with cent_run():\n        held = model.run(model.baseline_returns, audit=True)',
             '    held = model.run(model.baseline_returns, audit=True)\n    with cent_run():'),
            ('        receipt =', '    with cent_run():\n        receipt ='),
            ('        receipt =', '        reconcile(model, held)\n        receipt ='),
            ('        receipt =', '        held = walk\n        receipt ='),
            ('model, held', 'model, walk'),
            ('model, held', 'other, held'),
            ('        receipt =', '        model = other\n        receipt ='),
            ('        receipt =', '        with funding_s3.undone(): pass\n        receipt ='),
            ('    return walk.years', '    with cent_run(): pass\n    return walk.years'),
            ('    with cent_run():\n        with h2_undone.undone():',
             '    with h2_undone.undone():\n        with cent_run():'),
            ('with h2_undone.undone():', 'if True:'),
            ('with funding_s3.undone():', 'with cent_run(), funding_s3.undone():'),
            ('    return walk.years', '    return held.years'),
            ('show(model)', 'show(model, cent_run)'),
            ('audit=True', 'audit=False'),
            ('    walk =', '    alias = reconcile\n    walk ='),
            ('workbook_cent_requests', 'impostor'),
            ('        receipt =', '        from risk_engine.annual import reconcile as extra\n'
                                    '        extra(model, held)\n        receipt ='),
        ]:
            with self.subTest(after=new), self.assertRaises(ValueError):
                wrapper_sites(CENT.replace(old, new), expected, {'show': 'walk'})

    def test_delegated_reconciliation(self) -> None:
        sample = ("from workbook_cent_requests import cent_run\n"
                  "from multi_state_native_acceptance import reconcile_current\n"
                  "def wrapper(a, b):\n    with cent_run():\n        return reconcile_current(a, b)\n")
        expected = [('wrapper', 'reconcile_current', 'cent')]
        wrapper_sites(sample, expected, {})
        with self.assertRaises(ValueError):
            wrapper_sites(sample.replace('with cent_run():', 'if True:'), expected, {})

    def test_declared_holders(self) -> None:
        text = (Path(__file__).parents[1] / 'test_risk_reconcile_walk_undone.py').read_text()
        roles = declared_holders(text)
        self.assertEqual(len(roles), 39)
        self.assertEqual(sum('RECONCILE' in v for v in roles.values()), 14)
        self.assertIn('ENGINE', roles['tests/market_history.py'])
        with self.assertRaises(ValueError):
            declared_holders(text.replace('tests/california_policy_parity.py', 'tests/florida_policy_parity.py'))

    def test_divergence_controls(self) -> None:
        text = (Path(__file__).parents[1] / 'test_risk_reconcile_walk_undone.py').read_text()
        self.assertEqual((len(divergences(text)), sum(divergences(text).values())), (6, 1496))
        for edit in ("'or-single': 90", "'audit-control-smaller': 39", "'x-ks-joint-survivor-health': 934"):
            with self.subTest(case=edit), self.assertRaises(ValueError):
                divergences(text.replace(edit, edit.split(':')[0] + ': 0'))

    def test_distinct_sites(self) -> None:
        tree, book = 'a' * 40, 'b' * 64
        expected = {str(i): ('c' * 62 + f'{i:02x}', (float(i).hex(),)) for i in range(13)}
        rows = [(name, tree, book, tape, cells) for name, (tape, cells) in expected.items()]
        site_counts(tree, book, expected, rows, 13, 13)
        for index, changed in enumerate(['unknown', 'e' * 40, 'd' * 64, rows[1][3], ('-0x0.0p+0',)]):
            bad = [*rows[0]]
            bad[index] = changed
            with self.subTest(field=index), self.assertRaises(ValueError):
                site_counts(tree, book, expected, [tuple(bad), *rows[1:]], 13, 13)
        for subset, left, right in [(rows[1:], 12, 12), ([*rows, rows[1]], 14, 14),
                                    ([rows[1], *rows[1:]], 13, 13), (rows, 12, 13),
                                    (rows, 13, 13.0), (rows, 13, 14), ([], 0, 0)]:
            with self.subTest(size=len(subset), left=left, right=right), self.assertRaises(ValueError):
                site_counts(tree, book, expected, subset, left, right)
        with self.assertRaises(ValueError):
            site_counts(tree, book, {}, [], 0, 0)
        with self.assertRaises(ValueError):
            site_counts(tree, book, {'0': expected['0']}, [rows[0]], 1, 1)


if __name__ == '__main__':
    unittest.main()
