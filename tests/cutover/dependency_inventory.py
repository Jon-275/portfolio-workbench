"""Disposable B1/B2 source census, never a freeze or authorization to move a consumer.

Read tracked tools and tests without importing or executing them. Compare snapshots only
against the very same clean commit. An unresolved edge is for manual review, not clearance.
Run with python -I -B tests/cutover/dependency_inventory.py capture NEW_EXTERNAL_PATH.
"""

from __future__ import annotations

import argparse
import ast
from collections import defaultdict
from hashlib import sha256
import io
import json
from pathlib import Path
import re
import subprocess
import sys
import tokenize
from typing import Any

sys.path.insert(0, str(Path(__file__).resolve().parent))
from dependency_routes import review_routes  # noqa: E402
from holder_challenges import bindings, declared_holders, divergences  # noqa: E402

ROOT = Path(__file__).resolve().parents[2]
PREVIEW = {'tests/cutover/' + name for name in
           ('dependency_inventory.py', 'dependency_routes.py', 'holder_challenges.py', 'check_dependencies.py')}
MODULES = ('native_bootstrap', 'native_random', 'native_capture_layout', 'native_capture',
           'native_funding_paths', 'native_layout', 'native_results', 'engine_market_layout',
           'engine_view_layout', 'prepare_native_cache', 'market_batch_probes',
           'risk_engine.annual', 'risk_engine.report', 'risk_engine.workbook_cent_requests')
TERMS = (*MODULES, 'planned_openings', 'MarketTapeReceipt', 'Tape', 'build_captures', 'known_walk',
         'workbook_cent_requests', 'reconcile', 'reconcile_current', 'reconciled_runs', 'total_runs')
HOLDER = ('audit=True', 'validate_trial(', 'compare_h2_rows(', 'reconcile(', 'reconcile_current(')
DYNAMIC = ('__import__', 'import_module', 'run_module', 'spec_from_file_location', 'run_path')
SCOPES = (ast.ClassDef, ast.FunctionDef, ast.AsyncFunctionDef)
Report = dict[str, Any]


def module(path: str) -> str:
    """Resolve names on the repository's tools:tests Python path."""
    return path.split('/', 1)[1].removesuffix('.py').replace('/', '.').removesuffix('.__init__')


def dotted(node: ast.AST) -> str:
    """Extract a dotted name without running code."""
    if isinstance(node, ast.Name):
        return node.id
    if isinstance(node, ast.Attribute):
        root = dotted(node.value)
        return f'{root}.{node.attr}' if root else ''
    return ''


def links(node: ast.Import | ast.ImportFrom, path: str) -> list[tuple[str, str, str]]:
    """Return bound name, potential re-export and containing module."""
    if isinstance(node, ast.Import):
        return [(a.asname or a.name.split('.')[0], a.name if a.asname else a.name.split('.')[0], a.name)
                for a in node.names]
    package = module(path).split('.')
    if node.level:
        count = node.level - int(path.endswith('/__init__.py'))
        package = package[:len(package) - count]
    else:
        package = []
    base = '.'.join([*package, *([node.module] if node.module else [])])
    return [(a.asname or a.name, f'{base}.{a.name}', base) for a in node.names]


def roles(path: str, text: str, report: Report) -> None:
    """Census literal locations separately from executable dependency edges."""
    terms = [t for t in TERMS if t in text]
    if not terms:
        return
    kinds: dict[int, str] = {}
    if path.endswith('.py'):
        control = 'control-' if Path(path).name.startswith('test_') else ''
        for tok in tokenize.generate_tokens(io.StringIO(text).readline):
            if tok.type in (tokenize.COMMENT, tokenize.STRING):
                for i, line in enumerate(tok.string.splitlines()):
                    if any(term in line for term in terms):
                        kinds[tok.start[0] + i] = 'comment' if tok.type == tokenize.COMMENT else control + 'string'
    for i, line in enumerate(text.splitlines(), 1):
        for term in terms:
            if term not in line:
                continue
            role = 'record'
            if path.endswith('.py'):
                role = kinds.get(i, control + 'code')
            elif path.endswith('.sh'):
                role = 'comment' if line.lstrip().startswith('#') else 'script'
            elif path.endswith(('.bas', '.fragment')):
                role = 'comment' if line.lstrip().startswith("'") else 'VBA'
            elif path.endswith('.md'):
                role = 'documentation'
            report['mentions'][term].setdefault(path, []).append([i, role, line.count(term)])
            if role == 'comment' and 'Python:' in line:
                report['headers'].setdefault(path, []).append([i, term, sha256(line.encode()).hexdigest()])


def python_file(path: str, text: str, report: Report, graph: dict[str, set[str]],
                modules: dict[str, str], exports: dict[str, str], references: dict[str, list]) -> None:
    """Record static, lazy and dynamic edges, possible bindings, audited runs and their context."""
    tree = ast.parse(text, filename=path)
    parents = {item: n for n in ast.walk(tree) for item in ast.iter_child_nodes(n)}
    nodes = sorted(ast.walk(tree), key=lambda n: (getattr(n, 'lineno', 0), getattr(n, 'col_offset', 0)))
    aliases: dict[str, set[str]] = defaultdict(set)
    scopes: dict[ast.AST, str] = {}

    def scope(node: ast.AST) -> str:
        """Name the lexical caller, including lazy imports in branch-local helpers."""
        if node not in scopes:
            parent = parents.get(node)
            prefix = scope(parent) if parent else ''
            scopes[node] = '.'.join(filter(None, (prefix, parent.name))) if isinstance(parent, SCOPES) else prefix
        return scopes[node]

    def edge(target: str) -> None:
        """Include package initializers as well as the actual import."""
        while target:
            if target in modules and modules[target] != path:
                graph[path].add(modules[target])
            target = target.rpartition('.')[0]

    def record(key: str, node: ast.AST, *fields: str) -> None:
        """Preserve each occurrence separately, including scope and exact source line."""
        report[key].setdefault(path, []).append([node.lineno, scope(node), *fields])

    for node in nodes:
        if isinstance(node, (ast.Import, ast.ImportFrom)):
            for local, target, base in links(node, path):
                record('imports', node, 'lazy' if scope(node) else 'module', local, target, base)
                edge(base)
                edge(target)
                aliases[local].add(target)
                if local == '*':
                    record('unresolved', node, ast.unparse(node))
                elif not scope(node):
                    exports[f'{module(path)}.{local}'] = target
    for node in nodes:
        if isinstance(node, ast.Assign) and len(node.targets) == 1 and isinstance(node.targets[0], ast.Name):
            root, dot, tail = dotted(node.value).partition('.')
            if root in aliases and len(aliases[root]) == 1:
                local = node.targets[0].id
                target = next(iter(aliases[root])) + dot + tail
                aliases[local].add(target)
                if not scope(node):
                    exports[f'{module(path)}.{local}'] = target
        if not isinstance(node, (ast.Import, ast.ImportFrom)):
            for name in bindings(node):
                if name in aliases:
                    record('shadow', node, name, type(node).__name__)
        if isinstance(node, (ast.Name, ast.Attribute)) and isinstance(node.ctx, ast.Load):
            name = dotted(node)
            root, dot, suffix = name.partition('.')
            for target in sorted(aliases.get(root, ())):
                bound = target + dot + suffix
                if bound == 'sys.modules':
                    # An already loaded module may be inspected without a new import.
                    access = node
                    while isinstance(parents[access], (ast.Attribute, ast.Subscript)):
                        access = parents[access]
                    parent = parents[access]
                    if isinstance(parent, ast.Call) and parent.func is access:
                        access = parent
                    record('registry', node, ast.unparse(access))
                if not isinstance(parents[node], ast.Attribute):
                    references[path].append([node.lineno, scope(node), name, bound])
        if isinstance(node, ast.Constant) and isinstance(node.value, str) and node.value.endswith('.py'):
            if node.value.removesuffix('.py') in MODULES:
                parent = parents[node]
                while parent in parents and not (isinstance(parent, ast.Call)
                                                 and dotted(parent.func).startswith('subprocess.')):
                    parent = parents[parent]
                if isinstance(parent, ast.Call):
                    edge(node.value.removesuffix('.py'))
                    record('scripts', node, node.value)
        if not isinstance(node, ast.Call):
            continue
        name = dotted(node.func)
        targets = {name.split('.')[-1], *(x.split('.')[-1] for x in aliases.get(name, ()))}
        if targets.intersection(DYNAMIC) and ('run_path' not in targets or name.startswith('runpy.')
                                             or 'runpy.run_path' in aliases.get(name, ())):
            arg = node.args[0] if node.args else None
            if (isinstance(arg, ast.Constant) and isinstance(arg.value, str)
                    and arg.value in modules and not targets.intersection(('spec_from_file_location', 'run_path'))):
                record('imports', node, 'dynamic', name, arg.value, arg.value)
                edge(arg.value)
            else:
                record('unresolved', node, ast.unparse(node))
        if 'getattr' in targets and node.args and dotted(node.args[0]).split('.')[0] in aliases:
            record('dynamic_attributes', node, ast.unparse(node))
        audit = any(k.arg == 'audit' and isinstance(k.value, ast.Constant) and k.value.value is True
                    for k in node.keywords)
        if audit or targets.intersection(('reconcile', 'reconcile_current', 'bootstrap',
                                           'compare_h2_rows', 'validate_trial', 'cent_run')):
            contexts = []
            parent = parents[node]
            while parent in parents and not isinstance(parent, SCOPES):
                if isinstance(parent, ast.With):
                    contexts.append(', '.join(ast.unparse(item.context_expr) for item in parent.items))
                parent = parents[parent]
            record('sites', node, name, 'audit' if audit else 'call', ' / '.join(reversed(contexts)),
                   ast.unparse(node))


def closure(start: str, graph: dict[str, set[str]]) -> set[str]:
    """Compute all reachable files, retaining cycles only once."""
    seen = {start}
    pending = [start]
    while pending:
        for path in graph.get(pending.pop(), ()):
            if path not in seen:
                pending.append(path)
                seen.add(path)
    return seen - {start}


def inventory(sources: dict[str, str]) -> Report:
    """Compute conservative path-level closure with line-level evidence for each edge."""
    modules = {module(p): p for p in sources if p.endswith('.py')}
    if len(modules) != sum(path.endswith('.py') for path in sources):
        raise ValueError('Ambiguous Python source root')
    graph: dict[str, set[str]] = defaultdict(set)
    exports: dict[str, str] = {}
    references: dict[str, list] = defaultdict(list)
    report: Report = {k: {} for k in ('imports', 'shadow', 'scripts', 'unresolved', 'uses', 'reach',
                                       'headers', 'dynamic_attributes', 'registry', 'sites', 'holders', 'sha256')}
    report['mentions'] = {t: {} for t in TERMS}
    for path, text in sorted(sources.items()):
        report['sha256'][path] = sha256(text.encode()).hexdigest()
        roles(path, text, report)
        if path.endswith('.sh'):
            for target in MODULES:
                if any(f'{target}.py' in line and not line.lstrip().startswith('#') for line in text.splitlines()):
                    if target in modules:
                        graph[path].add(modules[target])
        if path.endswith('.py'):
            python_file(path, text, report, graph, modules, exports, references)
            if not Path(path).name.startswith('test_') and any(marker in text for marker in HOLDER):
                report['holders'][path] = {k: text.count(k) for k in HOLDER if k in text}
    report['exports'] = {k: v for k, v in exports.items() if v.split('.')[0] in modules}
    for path, entries in references.items():
        for line, caller, name, target in entries:
            chain = []
            visited = set()
            while target not in chain:
                chain.append(target)
                matches = [t for t in ('.'.join(target.split('.')[:i]) for i in range(2, target.count('.') + 2))
                           if t in exports]
                if not matches:
                    break
                key = matches[-1]
                if key in visited:
                    report['unresolved'].setdefault(path, []).append([line, caller, 'cyclic export ' + key])
                    break
                visited.add(key)
                target = exports[key] + target[len(key):]
            if any(target == t or target.startswith(t + '.') for t in MODULES) or target.endswith('.planned_openings'):
                report['uses'].setdefault(path, []).append([line, caller, name, chain])
    reverse: dict[str, set[str]] = defaultdict(set)
    for path, dependencies in graph.items():
        for dependency in dependencies:
            reverse[dependency].add(path)
    report['edges'] = {p: sorted(v) for p, v in graph.items()}
    for target in MODULES:
        if target in modules:
            path = modules[target]
            direct = reverse[path]
            report['reach'][target] = {'direct': sorted(direct), 'indirect': sorted(closure(path, reverse) - direct),
                                       'requires': sorted(closure(path, graph))}
    return report


def reconciliation_sites(report: Report) -> dict[str, list[int]]:
    """Check executable non-unit calls against the separate literal holder census."""
    sites: dict[str, list[int]] = {}
    for path, rows in report['sites'].items():
        if Path(path).name.startswith('test_'):
            continue
        for line, _, name, kind, *_ in rows:
            if kind != 'call' or name in ('bootstrap', 'validate_trial', 'compare_h2_rows', 'cent_run'):
                continue
            if name not in ('reconcile', 'reconcile_current') or path not in report['holders']:
                raise ValueError(f'Unlisted or indirect holder at {path}:{line} ({name})')
            sites.setdefault(path, []).append(line)
    return sites


def supplemental(sources: dict[str, str], report: Report) -> Report:
    """Record reviewed dependencies without reclassifying text readers as executable imports."""
    routes = review_routes(sources, report['unresolved'])
    reverse: dict[str, set[str]] = defaultdict(set)
    for caller, targets in report['edges'].items():
        for target in targets:
            reverse[target].add(caller)
    for kind in ('resolved', 'commands', 'selectors', 'siblings'):
        for caller, _, target, _ in routes[kind]:
            reverse[target].add(caller)
    modules = {module(path): path for path in sources if path.endswith('.py')}
    routes['additional'] = {
        name: sorted(closure(modules[name], reverse) - set(group['direct']) - set(group['indirect']))
        for name, group in report['reach'].items()
    }
    routes['reconciliations'] = reconciliation_sites(report)
    routes['bootstrap_callers'] = {
        path: [n for n, _, name, *_ in rows if name == 'bootstrap']
        for path, rows in report['sites'].items() if any(r[2] == 'bootstrap' for r in rows)
    }
    openings = []
    for path in sorted(report['mentions']['planned_openings']):
        if not path.endswith('.py'):
            continue
        imported = {(line, name) for line, _, name, chain in report['uses'].get(path, [])
                    if chain[-1] == 'native_bootstrap.planned_openings'}
        for node in ast.walk(ast.parse(sources[path])):
            if isinstance(node, ast.Call) and isinstance(node.func, (ast.Name, ast.Attribute)):
                target = ast.unparse(node.func)
                if target.split('.')[-1] != 'planned_openings':
                    continue
                if (node.lineno, target) in imported or (path == 'tools/native_bootstrap.py'
                                                         and target == 'planned_openings'):
                    kind = 'bootstrap'
                elif isinstance(node.func, ast.Attribute):
                    kind = 'method'
                elif path == 'tests/test_risk_market.py':
                    kind = 'test helper'
                else:
                    raise ValueError(f'Unclassified opening at {path}:{node.lineno}')
            elif isinstance(node, ast.keyword) and node.arg == 'planned_openings':
                kind, target = 'keyword', ast.unparse(node.value)
            elif isinstance(node, ast.Constant) and node.value == 'planned_openings':
                kind, target = 'string', node.value
            else:
                continue
            openings.append([path, node.lineno, kind, target])
    routes['openings'] = sorted(openings)
    return routes


def compare(expected: Report, found: Report) -> None:
    """Refuse semantic substitutions before the final byte and commit identity check."""
    for key in ('shadow', 'imports', 'uses', 'sites', 'holders', 'reach', 'edges', 'registry', 'mentions', 'sha256'):
        if expected[key] != found[key]:
            changed = [p for p in sorted(set(expected[key]) | set(found[key]))
                       if expected[key].get(p) != found[key].get(p)]
            raise ValueError(f'Drift in {key}: {changed[:5]}')
    if expected != found:
        raise ValueError('Manifest or provenance drift')


def canonical(value: Report) -> bytes:
    """Require deterministic JSON, including exactly one final newline."""
    return json.dumps(value, sort_keys=True, separators=(',', ':')).encode() + b'\n'


def replay(blob: bytes, digest: str, current: Report) -> None:
    """Bind to separately retained evidence and rederive all fields."""
    if sha256(blob).hexdigest() != digest:
        raise ValueError('Manifest digest mismatch')
    receipt = json.loads(blob)
    if canonical(receipt) != blob:
        raise ValueError('Noncanonical manifest')
    compare(receipt, current)


def git(*args: str) -> str:
    """Only inspect this source checkout."""
    return subprocess.check_output(['git', '-C', str(ROOT), *args], text=True).strip()


def source_report() -> Report:
    """Read all tracked UTF-8 files under tests and tools, with exclusions named and hashed."""
    head = git('rev-parse', 'HEAD')
    tree = git('rev-parse', 'HEAD^{tree}')
    if git('status', '--porcelain'):
        raise ValueError('A clean tree is required')
    sources, excluded = {}, {}
    for path in git('ls-files', '-z', '--', 'tests', 'tools').rstrip('\0').split('\0'):
        source = ROOT / path
        if source.is_symlink():
            raise ValueError(f'Unexpected linked file {path}')
        blob = source.read_bytes()
        if path in PREVIEW or path.endswith('.gz'):
            excluded[path] = sha256(blob).hexdigest()
        else:
            sources[path] = blob.decode('utf-8')
    if not PREVIEW <= excluded.keys():
        raise ValueError('Incomplete preview')
    report = inventory(sources)
    report['routes'] = supplemental(sources, report)
    census = sources['tests/test_risk_reconcile_walk_undone.py']
    report['declared'] = declared_holders(census)
    if report['declared'].keys() != report['holders'].keys():
        raise ValueError(f"Unmapped holder changes: {sorted(report['declared'].keys() ^ report['holders'].keys())}")
    report.update(head=head, tree=tree, excluded=excluded, kind='dependency-preview-only',
                  historical=divergences(census))
    if git('status', '--porcelain') or git('rev-parse', 'HEAD') != head:
        raise ValueError('Tree changed during inventory')
    return report


def main() -> None:
    """Capture outside the repository or independently recompute a captured manifest."""
    parser = argparse.ArgumentParser(description=__doc__)
    verbs = parser.add_subparsers(required=True, dest='verb')
    verbs.add_parser('capture').add_argument('path', type=Path)
    verify = verbs.add_parser('verify')
    verify.add_argument('path', type=Path)
    verify.add_argument('digest')
    args = parser.parse_args()
    if args.path.resolve().is_relative_to(ROOT):
        parser.error('Use disposable external evidence')
    report = source_report()
    data = canonical(report)
    if args.verb == 'capture':
        with args.path.open('xb') as stream:
            stream.write(data)
    else:
        replay(args.path.read_bytes(), args.digest, report)
    print(report['kind'], report['head'], report['tree'], sha256(data).hexdigest())
    print(len(report['sha256']), 'sources,', len(report['holders']), 'holder files,',
          len(report['unresolved']), 'dynamic callers reviewed,', len(report['routes']['resolved']), 'caller-target pairs')
    print('Base graph only. Additional callers, ownership and static reads are listed separately under routes.')
    for target, group in report['reach'].items():
        print(target, len(report['mentions'][target]), 'literal files,',
              len(group['direct']), 'direct,', len(group['indirect']), 'indirect')


if __name__ == '__main__':
    main()
