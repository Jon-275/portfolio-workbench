"""Adversarial fixtures for the disposable dependency preview. Run this file explicitly with -I."""

from __future__ import annotations

from hashlib import sha256
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from dependency_inventory import PREVIEW as PREVIEW_FILES  # noqa: E402
from dependency_inventory import compare, git, inventory, replay  # noqa: E402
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


PROFILE = """from workbook_cent_requests import cent_run
from risk_engine.annual import first_yielding_sale, reconcile

def verify_profile(model):
    rollforward = model.run(model.baseline_returns, audit=True)
    assert first_yielding_sale([y.audit['Projection'] for y in rollforward.years]) == 1
    with cent_run():
        receipt = reconcile(model, model.run(model.baseline_returns, audit=True))
    return receipt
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

    def test_wrapper_must_execute_and_use_the_walk(self) -> None:
        """An unused attribute, unreachable site or indirect call does not satisfy a holder."""
        expected = [('show', 'reconcile', 'h2'), ('show', 'reconcile', 'cent')]
        for old, new in [
            ('        receipt =', '        receipt = {}\n        if False: receipt ='),
            ('        receipt =', '        return None\n        receipt ='),
            ('    return walk.years', '    unused = walk.years\n    return held.years'),
            ('    return walk.years', '    if False: print(walk.years)\n    return held.years'),
            ('    return walk.years', '    return held.years, walk.years'),
            ('        receipt =', '        from risk_engine import annual as a\n'
                                 '        other = a.reconcile\n        other(model, held)\n        receipt ='),
            ('        receipt =', "        getattr(other, 'reconcile')(model, held)\n        receipt ="),
            ('        receipt =', '        receipt = False and'),
        ]:
            with self.subTest(edit=new), self.assertRaises(ValueError):
                wrapper_sites(CENT.replace(old, new), expected, {'show': 'walk'})

    def test_single_profile_needs_an_independent_first_sale_check(self) -> None:
        """The second year is position one. A receipt count cannot prove the displayed walk."""
        expected = [('verify_profile', 'reconcile', 'cent')]
        wrapper_sites(PROFILE, expected, {'verify_profile': 'rollforward'})
        with self.assertRaises(ValueError):
            wrapper_sites(PROFILE, expected, {})
        for old, new in [('rollforward.years', 'held.years'), ('== 1', '== 2'), ('== 1', '== True'),
                         ('assert first_', 'if False: assert first_'), ('assert first_', 'unused = first_'),
                         ('first_yielding_sale, ', ''), ('Projection', 'Healthcare')]:
            with self.subTest(edit=new), self.assertRaises(ValueError):
                wrapper_sites(PROFILE.replace(old, new), expected, {'verify_profile': 'rollforward'})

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


PREVIEW = 'tests/test_cutover_market_preview.py'
# Explicit additions since the independently frozen 0ca65223 census.
ADDED_CALLERS = {PREVIEW, 'tests/test_port_paths.py', 'tests/test_port_state.py', 'tests/test_port_transport.py',
                 'tests/nightly_b3.py', 'tests/nightly_b3_pilot.py'}


class RouteReview(unittest.TestCase):
    """Review actual declarations without importing or running their referenced modules."""

    @classmethod
    def setUpClass(cls) -> None:
        """Use working sources for mutation tests. Release capture separately requires a clean commit."""
        root = Path(__file__).resolve().parents[2]
        cls.sources = {path: (root / path).read_text() for path in git('ls-files', '--', 'tools', 'tests').splitlines()
                       if path.endswith(('.py', '.bas', '.sh')) and path not in PREVIEW_FILES}
        cls.raw = inventory(cls.sources)
        cls.calls = cls.raw['unresolved']

    def test_diagnostic_sibling(self) -> None:
        """An isolated test imports the adjacent resource observer after inserting its directory."""
        from dependency_routes import review_routes
        caller = 'tests/cutover/check_fresh_diagnostic.py'
        target = 'tests/cutover/fresh_diagnostic.py'
        setup = 'sys.path.insert(0, str(Path(__file__).resolve().parent))'
        load = 'import fresh_diagnostic as obs'
        source = self.sources[caller]
        line, = [i for i, text in enumerate(source.splitlines(), 1) if text.startswith(load)]
        routes = review_routes(self.sources, self.calls)
        self.assertEqual([row[:3] for row in routes['siblings'] if row[0] == caller], [[caller, line, target]])
        for edit in (source.replace(setup, setup.replace('parent', 'parents[1]')),
                     source.replace(load, 'import other as obs'),
                     source.replace(setup, 'if False:\n    ' + setup),
                     source.replace(load, 'sys.path.clear()\n' + load),
                     source + '\n' + load):
            with self.subTest(edit=edit.splitlines()[10:14]), self.assertRaises(ValueError):
                review_routes({**self.sources, caller: edit}, self.calls)
        for path in (caller, target):
            with self.subTest(missing=path), self.assertRaises(ValueError):
                review_routes({p: text for p, text in self.sources.items() if p != path}, self.calls)

    def test_current_dynamic_and_command_routes(self) -> None:
        """Keep possible command routes separate from imports, static reads and work by task."""
        from dependency_routes import review_routes
        report = review_routes(self.sources, self.calls)
        self.assertEqual(len(self.calls), 10)
        links = {(p, target) for p, _, target, _ in report['resolved']}
        self.assertEqual((len(links), len({t for _, t in links})), (34, 18))
        for collection, source, target in (
                ('commands', 'tools/build_model.sh', 'tools/engine_candidate.py'),
                ('commands', 'tests/desktop_benchmark.py', 'tools/package_model.py'),
                ('commands', 'tests/test_state_table_required.py', 'tools/model_plan.py'),
                ('commands', 'tests/six_state_release_matrix.py', 'tests/shared_state_verify.py'),
                ('reads', 'tests/test_engine_sum_sites.py', 'tools/native_bootstrap.py'),
                ('reads', 'tests/test_engine_market_refusals.py', 'tools/native_random.py'),
                ('reads', 'tests/test_market_transaction.py', 'tools/vba/engine/EngineWriter.bas'),
                ('selectors', 'tests/test_devloop_market.py', 'tests/test_engine_market_parity.py'),
                ('selectors', 'tests/test_devloop_k6b_base.py', 'tests/test_engine_ledger_parity.py')):
            self.assertIn((source, target), {(p, t) for p, _, t, _ in report[collection]})
        self.assertEqual([target for caller, _, target, _ in report['selectors']
                          if caller == 'tests/test_engine_ci_wiring.py'],
                         ['tests/test_devloop_tasks.py', 'tests/test_devloop_partition.py',
                          'tests/test_devloop_product_union.py'])
        self.assertEqual(report['bindings']['solver'][1], 'annual.solve_funding_recorded')
        self.assertEqual(report['bindings']['rollforward'][1], 'receipt only')

    def test_unlisted_and_aliased_holders(self) -> None:
        """A new reconciliation cannot disappear just because the literal marker is missing."""
        from dependency_inventory import reconciliation_sites
        found = reconciliation_sites(self.raw)
        self.assertEqual(sum(len(rows) for path, rows in found.items() if path.startswith('tests/')), 16)
        self.assertEqual(sum(len(rows) for path, rows in found.items() if path.startswith('tools/')), 3)
        for source in ('from risk_engine import annual as a\nother = a.reconcile\nother(m,b)',
                       'from multi_state_native_acceptance import reconcile_current as other\nother(m,b)',
                       'from risk_engine.annual import reconcile\nreconcile (m,b)'):
            with self.subTest(source=source), self.assertRaises(ValueError):
                reconciliation_sites(inventory({'tests/changed_reader.py': source}))

    def assert_reviewed_reach(self, reach: dict[str, dict[str, list[str]]], imports: list[str]) -> None:
        """Check the original consumer census and the separate bounded preview."""
        self.assertEqual(imports, [
            'tests/engine_candidate_workbook.py', 'tests/engine_fixture.py', 'tests/engine_market_export.py',
            'tests/market_b3_pilot.py', 'tests/market_full.py', 'tests/market_matrix.py', 'tests/market_thousand.py',
            'tools/input_order.py', 'tools/package_macro.py', 'tools/risk_engine/__init__.py',
            'tools/risk_engine/plan_inputs.py',
        ])
        self.assertEqual({target for target, rows in reach.items() if PREVIEW in rows['direct']}, set())
        self.assertEqual({target for target, rows in reach.items() if PREVIEW in rows['indirect']}, {
            'native_bootstrap', 'native_random', 'native_capture_layout', 'native_capture', 'native_funding_paths',
            'native_results', 'prepare_native_cache', 'market_batch_probes', 'risk_engine.annual',
            'risk_engine.report', 'risk_engine.workbook_cent_requests',
        })
        # Preserve the three 0ca65223 populations by sorted path, including all 320 previous indirect callers.
        for target, kind, count, digest in (
            ('native_bootstrap', 'direct', 27, '2069884fc911a5bab4e5732c1010da57f8a7f0eba4218482846b15a9307f83d8'),
            ('native_bootstrap', 'indirect', 320, '06bab438471669cffa19ef54ba9415b3537bc80c3d1fd2d43f14e0ba33060de5'),
            ('native_random', 'direct', 8, '35da35889860551646abbdd92e9ee39421aa2b6fb7371a45048a25867abe0a09'),
        ):
            callers = reach[target][kind]
            additions = ADDED_CALLERS if kind == 'indirect' else set()
            self.assertEqual(set(callers) & ADDED_CALLERS, additions, (target, kind))
            self.assertEqual(len(callers), count + len(additions), (target, kind))
            previous = [path for path in callers if path not in additions]
            self.assertEqual(sha256('\n'.join(previous).encode()).hexdigest(), digest, (target, kind))

    def test_effective_reach_and_openings(self) -> None:
        """Protect the original import totals, then name added consumers by route kind."""
        from collections import Counter
        from copy import deepcopy
        from dependency_inventory import supplemental
        report = supplemental(self.sources, self.raw)
        reach = self.raw['reach']
        imports = self.raw['edges'][PREVIEW]
        self.assert_reviewed_reach(reach, imports)
        for target, kind in (('native_bootstrap', 'direct'), ('native_bootstrap', 'indirect'),
                             ('native_random', 'direct'), ('market_batch_probes', 'indirect')):
            changed = deepcopy(reach)
            callers = changed[target][kind]
            index = callers.index(PREVIEW) if target == 'market_batch_probes' else 0
            callers[index] = 'tests/other.py'
            callers.sort()
            with self.subTest(target=target, kind=kind), self.assertRaises(AssertionError):
                self.assert_reviewed_reach(changed, imports)
        with self.assertRaises(AssertionError):
            self.assert_reviewed_reach(reach, [*imports[:-1], 'tools/unrelated.py'])
        for target in ('engine_market_layout', 'engine_view_layout', 'native_layout'):
            self.assertIn('tools/build_model.sh', report['additional'][target])
        self.assertIn('tests/test_devloop_market.py', report['additional']['market_batch_probes'])
        self.assertEqual(report['additional']['native_bootstrap'], [])
        self.assertEqual(Counter(kind for _, _, kind, _ in report['openings']),
                         {'bootstrap': 9, 'method': 19, 'test helper': 5, 'keyword': 13, 'string': 6})
        self.assertIn('tests/shared_state_verify.py', report['bootstrap_callers'])
        self.assertIn('tests/release_example_run.py', report['bootstrap_callers'])

    def test_missing_or_retargeted_routes(self) -> None:
        """Match declarations, live calls and counterpart bindings independently."""
        from dependency_routes import review_routes
        for file, old, new in [
            ('tools/build_model.sh', 'engine_candidate.py', 'elsewhere.py'),
            ('tests/test_audit_record_figures.py', "_load('cash')", "_load('law')"),
            ('tests/test_audit_record_figures.py', "sys.modules['law'] = law", "sys.modules['law'] = wrong"),
            ('tests/desktop_benchmark.py', "'package_model.py'", "'model_plan.py'"),
            ('tests/test_state_table_required.py', 'tools/model_plan.py', 'tools/other.py'),
            ('tests/six_state_release_matrix.py', "case['verify'], log", "case['other'], log"),
            ('tests/devloop_partition_gate.py', 'test_devloop_k6b_base', 'test_devloop_k6b_rest'),
            ('tests/devloop_selection.py', "('test_engine_market_parity',)", "('test_market_rows',)"),
            ('tests/test_engine_ci_wiring.py', "'test_market_rows':", "'foreign':"),
            ('tests/test_risk_input_cap.py', "counting('scenario')", "counting('plan_inputs')"),
            ('tests/test_engine_sum_sites.py', "'native_bootstrap.py'", "'native_random.py'"),
            ('tests/test_market_transaction.py', 'EngineWriter.bas', 'EngineWalk.bas'),
            ('tests/test_engine_ci_wiring.py', "'test_devloop_partition': 20", "'test_engine_market_parity': 20"),
            # Keep line numbers stable so the later import_module site cannot reject these by accident.
            ('tests/test_engine_ci_wiring.py', 'in counts.items():', 'in other.items():'),
            ('tests/test_engine_ci_wiring.py', "'test_devloop_product_union': 14}",
             "'test_devloop_product_union': 14}; counts.update(other)"),
            ('tests/test_engine_ci_wiring.py', 'if module in line]', 'if module in loader.loadTestsFromNames(other)]'),
            ('tests/test_engine_ci_wiring.py', 'loader = unittest.TestLoader()',
             'module, loader = other, unittest.TestLoader()'),
            ('tests/test_engine_ci_wiring.py', 'suite = loader.loadTestsFromName(module)',
             'suite = loader.loadTestsFromName(module) or loader.loadTestsFromName(other)'),
            ('tests/test_engine_sum_sites.py', 'for name in FILES', 'for name in FILES[:1]'),
            ('tests/devloop_selection.py', "name + '.ProductState'", "name + '.Other'"),
            ('tests/devloop_partition.py', 'loader.loadTestsFromNames(MODULES[task])', 'loader.loadTestsFromNames([])'),
            ('tests/test_risk_input_cap.py', 'check = module.refuse_entries_above_cap', 'check = other.value'),
            ('tests/test_devloop_tasks.py', 'import_module(stage.wrapper)', 'import_module(other)'),
            ('tests/test_devloop_partition.py', 'gates.ROUTES.items()', 'other.ROUTES.items()'),
            ('tests/test_audit_record_figures.py', 'importlib.util.module_from_spec(spec)', 'other()'),
            ('tools/risk_engine/annual.py', 'record = solve_funding_recorded(', 'record = solve_funding('),
            ('tools/risk_engine/annual.py', "row['V'] > tolerance", "row['V'] >= tolerance"),
            ('tests/funding_s3.py', "'solve_funding_recorded'", "'solve_funding'"),
            ('tests/single_profile_acceptance.py', 'reconcile(model, rollforward)', 'reconcile(model, other)'),
        ]:
            self.assertIn(old, self.sources[file])
            changed = {**self.sources, file: self.sources[file].replace(old, new)}
            with self.subTest(file=file, after=new), self.assertRaises(ValueError):
                review_routes(changed, self.calls)
        for edits in ({}, {**self.calls, 'tests/new.py': [[1, '', 'load(x)']]}):
            with self.assertRaises(ValueError):
                review_routes(self.sources, edits)


if __name__ == '__main__':
    unittest.main()
