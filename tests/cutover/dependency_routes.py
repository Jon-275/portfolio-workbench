"""Review the finite indirect routes on this checkout without importing a referenced module.

These are reviewed shapes, not a general Python or shell interpreter. Record exact source
locations and keep data readers and selector ownership distinct from ordinary imports.
"""

from __future__ import annotations

import ast
from functools import cache
import re
from typing import Any

PARTITION = 'tests/devloop_partition.py'
SELECTION = 'tests/devloop_selection.py'
TASKS = 'tests/test_devloop_tasks.py'
GATE = 'tests/devloop_partition_gate.py'
CI = 'tests/test_engine_ci_wiring.py'
PROFILES = 'tests/single_profile_acceptance.py'
ANNUAL = 'tools/risk_engine/annual.py'
WORK = {
    'cp3-k6b': ('test_engine_ledger_parity',),
    'cp3-k7a': ('test_engine_sum_sites', 'test_engine_market_refusals', 'test_engine_market_parity'),
    'cp3-k7': ('test_engine_market_parity',),
    'cp3-k8b': ('test_engine_conversion_workbook', 'test_engine_product_state', 'test_conversion_transaction'),
}


def check(ok: bool, issue: str) -> None:
    """Keep checks active under optimized Python too."""
    if not ok:
        raise ValueError(issue)


def review_routes(sources: dict[str, str], unresolved: dict[str, list]) -> dict[str, Any]:
    """Resolve the ten import sites and derive the other recorded route kinds independently."""
    report: dict[str, Any] = {k: [] for k in ('resolved', 'commands', 'reads', 'selectors', 'siblings')}
    seen = set()

    @cache
    def nodes(path: str) -> list[ast.AST]:
        """Parse the trusted checkout as data only."""
        return list(ast.walk(ast.parse(sources[path], filename=path)))

    def at(path: str, expression: str) -> int:
        """Require one occurrence of a reviewed expression or statement, excluding comments and text."""
        needle = ast.parse(expression).body[0]
        if isinstance(needle, ast.Expr):
            needle = needle.value
        text = ast.unparse(needle)
        matches = [n.lineno for n in nodes(path) if type(n) is type(needle) and ast.unparse(n) == text]
        check(len(matches) == 1, f'{path}: expected one {expression}, found {matches}')
        return matches[0]

    def assignment(path: str, name: str) -> ast.expr:
        """Read a single assignment without evaluating names or calling the constructor."""
        values = [n.value for n in nodes(path) if isinstance(n, ast.Assign) and len(n.targets) == 1
                  and ast.unparse(n.targets[0]) == name]
        check(len(values) == 1, f'{path}: changed {name} declaration')
        return values[0]

    def edge(kind: str, path: str, line: int, target: str, reason: str) -> None:
        """Bind every edge to a tracked destination file."""
        check(target in sources, f'{path}:{line}: missing {target}')
        report[kind].append([path, line, target, reason])

    def resolve(path: str, call: str, targets: tuple[str, ...], why: str) -> None:
        """Pair the observed call with the independently checked targets for this one site."""
        line = at(path, call)
        rows = unresolved.get(path, [])
        check(len(rows) == 1 and rows[0][0] == line and rows[0][2] == call, f'{path}: changed dynamic call')
        seen.add(path)
        for target in targets:
            edge('resolved', path, line, target, why)

    def references() -> None:
        """Check the private loaders and temporary assignment of the bare sibling name."""
        specs = {
            'brokerage_reference_check': ("'brokerage_reference_for_engine_check', REFERENCE", ('brokerage',)),
            'test_audit_record_figures': ("f'audit_figures_{name}', REFERENCE / f'{name}.py'", ('law', 'cash')),
            'test_oregon_dor_basis': ("'oregon_reference_law', ROOT / 'tests' / 'reference' / 'law.py'", ('law',)),
            'test_reference_tables': ("'reference_law', REFERENCE / 'law.py'", ('law',)),
            'test_risk_facts_reference': ("'reference_facts', Path(__file__).parent / 'reference' / 'facts.py'",
                                          ('facts',)),
        }
        for name, (arguments, modules) in specs.items():
            path = f'tests/{name}.py'
            resolve(path, f'importlib.util.spec_from_file_location({arguments})',
                    tuple(f'tests/reference/{m}.py' for m in modules), 'private reference')
            at(path, 'module = importlib.util.module_from_spec(spec)')
            at(path, 'spec.loader.exec_module(module)')
            at(path, 'sys.modules[spec.name] = module')
        at('tests/brokerage_reference_check.py',
           "REFERENCE = Path(__file__).resolve().parent / 'reference' / 'brokerage.py'")
        for path in ('tests/test_audit_record_figures.py', 'tests/test_reference_tables.py'):
            at(path, "REFERENCE = ROOT / 'tests' / 'reference'")
        audit = 'tests/test_audit_record_figures.py'
        for statement in ("law = _load('law')", "cash = _load('cash')", "sys.modules['law'] = law",
                          "del sys.modules['law']", "sys.modules['law'] = held"):
            at(audit, statement)
        cash = 'tests/reference/cash.py'
        edge('siblings', cash, at(cash, 'from law import Law'), 'tests/reference/law.py', audit)
        for name in ('cash', 'law', 'facts', 'brokerage'):
            path = f'tests/reference/test_{name}.py'
            for node in nodes(path):
                if isinstance(node, (ast.Import, ast.ImportFrom)):
                    names = [node.module] if isinstance(node, ast.ImportFrom) else [n.name for n in node.names]
                    for sibling in names:
                        if sibling in ('cash', 'law', 'facts', 'brokerage'):
                            edge('siblings', path, node.lineno, f'tests/reference/{sibling}.py', 'isolated tests')

    def diagnostic_sibling() -> None:
        """The isolated observer test prepends its own directory to find the resource diagnostic."""
        path = 'tests/cutover/check_fresh_diagnostic.py'
        check(path in sources, f'Missing {path}')
        setup = at(path, 'sys.path.insert(0, str(Path(__file__).resolve().parent))')
        load = at(path, 'import fresh_diagnostic as obs')
        body = ast.parse(sources[path]).body
        check(any(isinstance(a, ast.Expr) and isinstance(b, ast.Import)
                  and (a.lineno, b.lineno) == (setup, load) for a, b in zip(body, body[1:])),
              f'{path}: expected adjacent directory setup and diagnostic import')
        edge('siblings', path, load, 'tests/cutover/fresh_diagnostic.py', 'isolated tests')

    def ci_controls() -> None:
        """Bind every named CI loader to its actual loop, with no intervening retargeting."""
        controls = {'test_devloop_tasks': 25, 'test_devloop_partition': 20, 'test_devloop_product_union': 14}
        at(CI, f'counts = {controls!r}')
        expected = ast.parse(f"""counts = {controls!r}
self.assertEqual(commands, [f"python -m unittest discover -s tests -p '{{name}}.py'" for name in counts])
for module, total in counts.items():
    loader = unittest.TestLoader()
    suite = loader.loadTestsFromName(module)
    self.assertEqual(loader.errors, [])
    self.assertEqual(suite.countTestCases(), total)
""")
        callers = [node for node in nodes(CI) if isinstance(node, ast.FunctionDef)
                   and node.name == 'test_receipt_controls_run_without_requiring_private_host_evidence']
        check(len(callers) == 1 and [ast.dump(node) for node in callers[0].body[-3:]]
              == [ast.dump(node) for node in expected.body], 'Changed CI control selectors or binding')
        line = at(CI, 'loader.loadTestsFromName(module)')
        loaders = [node.lineno for node in nodes(CI) if isinstance(node, ast.Attribute)
                   and node.attr in ('loadTestsFromName', 'loadTestsFromNames')]
        check(loaders == [line], 'Unreviewed named CI loader')
        for suite in controls:
            edge('selectors', CI, line, f'tests/{suite}.py', 'CI controls')

    def selectors() -> None:
        """Check each wrapper against its own task, independent owner table and module list."""
        routes = ast.literal_eval(assignment(GATE, 'ROUTES'))
        stages = assignment(TASKS, 'STAGES')
        check(isinstance(stages, ast.Dict) and len(stages.keys) == len(routes) == 7, 'Changed route count')
        for key, value in zip(stages.keys, stages.values, strict=True):
            check(isinstance(value, ast.Call) and ast.unparse(value.func) == 'Stage', 'Changed stage declaration')
            task, part, wrapper = map(ast.literal_eval, value.args[:3])
            check(routes.get((task, part)) == (ast.literal_eval(key), wrapper), 'Changed stage routing')
        wrappers = tuple(f'tests/{w}.py' for _, w in routes.values())
        check(len(set(wrappers)) == 7, 'Duplicate wrapper')
        for path in ('tests/preview_crosswalk.py', TASKS):
            at(path, 'stage = STAGES[key]')
            resolve(path, 'import_module(stage.wrapper)', wrappers, 'discovery')
        at('tests/test_devloop_partition.py', 'gates.ROUTES.items()')
        resolve('tests/test_devloop_partition.py', 'importlib.import_module(module)', wrappers, 'selection controls')
        for (task, part), (_, wrapper) in routes.items():
            path = f'tests/{wrapper}.py'
            check((ast.literal_eval(assignment(path, 'TASK')), ast.literal_eval(assignment(path, 'PART'))) == (task, part),
                  f'{path}: wrong task or part')
            line = at(path, 'devloop_partition_gate.load(loader, __name__, TASK, PART, START)')
            for module in WORK[task]:
                edge('selectors', path, line, f'tests/{module}.py', f'{task}/{part}')
        for path, keys in ((PARTITION, ('cp3-k6b', 'cp3-k7a')), (SELECTION, ('cp3-k7', 'cp3-k8b'))):
            check(ast.literal_eval(assignment(path, 'MODULES')) == {k: WORK[k] for k in keys}, f'{path}: wrong inventory')
        at(PARTITION, 'loader.loadTestsFromNames(MODULES[task])')
        at(SELECTION, "[name + '.ProductState' if name == 'test_engine_product_state' else name for name in MODULES[task]]")
        at(SELECTION, 'loader.loadTestsFromNames(modules)')
        for task, wrapper in (('cp3-k7', 'market'), ('cp3-k8b', 'comparison')):
            path = f'tests/test_devloop_{wrapper}.py'
            line = at(path, f"devloop_selection.load(loader, '{task}')")
            for module in WORK[task]:
                edge('selectors', path, line, f'tests/{module}.py', task)
        union = 'tests/devloop_product_union.py'
        modules = ast.literal_eval(assignment(union, 'modules'))
        check(modules == ('test_engine_conversion_workbook', 'test_engine_product_state.ProductState',
                          'test_conversion_transaction'), 'Wrong product union')
        line = at(union, 'loader.loadTestsFromNames(modules)')
        for name in modules:
            edge('selectors', union, line, f'tests/{name.split(".")[0]}.py', name)
        market = tuple(ast.literal_eval(assignment(CI, 'ownership')))
        check(market == ('test_engine_market_parity', 'test_engine_market_mac', 'test_market_path_run',
                         'test_market_rows', 'test_market_transaction'), 'Changed market CI readers')
        resolve(CI, 'import_module(name)', tuple(f'tests/{m}.py' for m in market), 'CI class inventory')
        ci_controls()
        reader = 'tests/test_risk_input_cap.py'
        at(reader, 'check = module.refuse_entries_above_cap')
        for site in ('plan_inputs', 'scenario'):
            at(reader, f"counting('{site}')")
        resolve(reader, "importlib.import_module(f'risk_engine.{site}')",
                ('tools/risk_engine/plan_inputs.py', 'tools/risk_engine/scenario.py'), 'count original check')
        check(seen == unresolved.keys(), f'Unreviewed dynamic sites {sorted(seen ^ unresolved.keys())}')

    def commands_and_reads() -> None:
        """Identify commands and source-text checks separately from Python imports."""
        build = 'tools/build_model.sh'
        executable = re.compile(r'^\s*(?:PYTHONPATH="\$tool_dir" )?"\$python_bin" (?:-S -B )?"\$tool_dir/([^"]+\.py)"')
        commands = [(i, m[1]) for i, line in enumerate(sources[build].splitlines(), 1) if (m := executable.match(line))]
        scripts = ['model_plan.py', 'author_model.py', 'package_model.py']
        check([s for _, s in commands] == scripts + ['native_bootstrap.py', '../tests/model_acceptance.py',
              'engine_candidate.py', 'package_macro.py', 'check_workbook_commit.py', 'package_macro.py',
              'check_workbook_commit.py'], 'Build command order or membership changed')
        for i, script in commands:
            edge('commands', build, i, script[3:] if script.startswith('../') else 'tools/' + script, 'build')
        desktop = 'tests/desktop_benchmark.py'
        loops = [n for n in nodes(desktop) if isinstance(n, ast.For) and ast.unparse(n.target) == '(script, arguments)']
        check(len(loops) == 1 and isinstance(loops[0].iter, ast.Tuple)
              and all(isinstance(n, ast.Tuple) and n.elts for n in loops[0].iter.elts)
              and [ast.literal_eval(n.elts[0]) for n in loops[0].iter.elts] == scripts, 'Desktop scripts')
        line = at(desktop, 'subprocess.run([sys.executable, str(tools / script), *map(str, arguments)], check=True)')
        for script in scripts:
            edge('commands', desktop, line, 'tools/' + script, 'desktop')
        recipe = 'tests/six_state_release_matrix.py'
        at(recipe, "verifier = Path(__file__).resolve().with_name('shared_state_verify.py')")
        at(recipe, "[sys.executable, '-u', str(verifier), '{input}', '{saved}', state, profile]")
        line = at(recipe, "run_comparison(bundle, directory, case['verify'], log)")
        edge('commands', recipe, line, 'tests/shared_state_verify.py', 'ordinary shared cases')
        control = 'tests/test_state_table_required.py'
        program = assignment(control, 'WITHOUT_TABLE')
        check("runpy.run_path('tools/model_plan.py', run_name='__main__')" in
              [ast.unparse(n) for n in ast.walk(ast.parse(ast.literal_eval(program))) if isinstance(n, ast.Call)]
              and any(isinstance(n, ast.Name) and n.id == 'WITHOUT_TABLE' and isinstance(n.ctx, ast.Load)
                      for n in nodes(control)), 'Changed missing-table launcher')
        edge('commands', control, program.lineno, 'tools/model_plan.py', 'disabled table writer')
        common = ('risk_engine/paths.py', 'risk_engine/native_paths.py', 'risk_engine/market.py', 'native_random.py')
        sums = 'tests/test_engine_sum_sites.py'
        for path, files in ((sums, common + ('native_bootstrap.py', 'risk_engine/annual.py')),
                            ('tests/test_engine_market_refusals.py', common)):
            reader = 'sites' if path == sums else 'raises'
            at(path, f"[site for name in FILES for site in {reader}((TOOLS / name).read_text(encoding='utf-8'), name)]")
            value = assignment(path, 'FILES')
            check(ast.literal_eval(value) == files, f'Changed AST readers in {path}')
            for script in files:
                edge('reads', path, value.lineno, 'tools/' + script, 'AST')
        at(sums, "REPORT = 'risk_engine/report.py'")
        edge('reads', sums, at(sums, "(TOOLS / REPORT).read_text(encoding='utf-8')"), 'tools/risk_engine/report.py', 'AST')
        writer = 'tests/test_market_transaction.py'
        for name in ('EngineWriter.bas', 'EngineRunner.bas'):
            edge('reads', writer, at(writer, f"(ENGINE / '{name}').read_text(encoding='ascii')"),
                 'tools/vba/engine/' + name, 'VBA contract')

    def live_bindings() -> None:
        """Identify the live recorded solver and avoid crediting a missing first-sale check."""
        at(ANNUAL, 'from .funding import FundingInputs, FundingRecord, FundingResult, solve_funding_recorded')
        solver = at(ANNUAL, 'funding, record = solve_funding_recorded(period.year_tax, income, cash)')
        at('tests/funding_s3.py', "mock.patch.object(annual, 'solve_funding_recorded', unrecorded(solve_funding))")
        at('tests/python_baseline.py', 'funding_seam.observed(engine.solve_funding_recorded, keep)')
        at(ANNUAL, "row['V'] > tolerance and (row['AC'] != 0 or row['AF'] != 0)")
        at(PROFILES, 'rollforward = model.run(model.baseline_returns, audit=True)')
        sale = at(PROFILES, 'receipt = reconcile(model, rollforward)')
        check([n.lineno for n in nodes(PROFILES) if isinstance(n, ast.Name) and isinstance(n.ctx, ast.Load)
               and n.id == 'rollforward'] == [sale], 'Reassess independent first-sale use')
        report['bindings'] = {'solver': [solver, 'annual.solve_funding_recorded'], 'rollforward': [sale, 'receipt only']}

    references()
    diagnostic_sibling()
    selectors()
    commands_and_reads()
    live_bindings()
    return report
