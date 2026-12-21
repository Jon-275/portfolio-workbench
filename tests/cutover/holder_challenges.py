"""Offline B1 migration challenges. No product imports, patches, execution or receipt approval."""

from __future__ import annotations

import ast
import math
import re
from collections import Counter

HISTORICAL = {
    'audit-edge-oregon': 168, 'audit-other-oregon': 85, 'audit-control-smaller': 39,
    'or-single': 90, 'or-joint': 180, 'x-ks-joint-survivor-health': 934,
}


def declared_holders(source: str) -> dict[str, list[str]]:
    """Read the legacy declarations without evaluating a comprehension or importing its test."""
    declarations = {node.targets[0].id: node.value for node in ast.parse(source).body
                    if isinstance(node, ast.Assign) and isinstance(node.targets[0], ast.Name)}
    holders = declarations['HOLDERS']
    if not isinstance(holders, ast.Dict) or holders.keys[0] is not None or ast.unparse(
            holders.values[0]) != '{name: (ENGINE,) for name in ENGINE_ROUTES}':
        raise ValueError('Review holder declaration format')
    routes = declarations['ENGINE_ROUTES']
    if not isinstance(routes, ast.Dict):
        raise ValueError('Review engine route format')
    roles = {ast.literal_eval(key): ['ENGINE'] for key in routes.keys}
    for key, value in zip(holders.keys[1:], holders.values[1:], strict=True):
        if not isinstance(value, ast.Tuple) or not value.elts:
            raise ValueError('Missing holder role')
        roles[ast.literal_eval(key)] = [ast.unparse(item) for item in value.elts]
    if len(roles) != len(routes.keys) + len(holders.keys) - 1:
        raise ValueError('Duplicate holder')
    return roles


def divergences(source: str) -> dict[str, int]:
    """Cross-check both historical declarations. This is not the required K5g repricing."""
    for name in ('PINNED', 'OLD_RULE_REFUSED'):
        values = [n.value for n in ast.parse(source).body if isinstance(n, ast.Assign)
                  and any(isinstance(t, ast.Name) and t.id == name for t in n.targets)]
        if len(values) != 1 or not isinstance(values[0], ast.Dict):
            raise ValueError(f'Historical table missing or ambiguous: {name}')
        data = ast.literal_eval(values[0])
        if len(data) != len(values[0].keys) or (name == 'OLD_RULE_REFUSED' and set(data) != HISTORICAL.keys()):
            raise ValueError(f'Historical set changed: {name}')
        for case, count in HISTORICAL.items():
            value = data.get(case)
            if name == 'PINNED' and isinstance(value, tuple):
                value = value[4]
            if type(value) is not int or value != count:
                raise ValueError(f'Historical divergence changed: {name} {case}')
    return dict(HISTORICAL)


def bindings(node: ast.AST) -> list[str]:
    """List local bindings including argument, match, exception and import aliases."""
    if isinstance(node, ast.Name) and not isinstance(node.ctx, ast.Load):
        return [node.id]
    if isinstance(node, ast.arg):
        return [node.arg]
    if isinstance(node, (ast.Import, ast.ImportFrom)):
        return [item.asname or item.name.split('.')[0] for item in node.names]
    if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef, ast.ExceptHandler,
                         ast.MatchAs, ast.MatchStar)) and node.name:
        return [node.name]
    if isinstance(node, ast.MatchMapping) and node.rest:
        return [node.rest]
    return []


def run(call: ast.expr, model: str) -> bool:
    """Only accept the explicit audited baseline shape in the proposed holder pattern."""
    return (isinstance(call, ast.Call) and ast.unparse(call.func) == f'{model}.run'
            and [ast.unparse(arg) for arg in call.args] == [f'{model}.baseline_returns']
            and len(call.keywords) == 1 and call.keywords[0].arg == 'audit'
            and isinstance(call.keywords[0].value, ast.Constant) and call.keywords[0].value.value is True)


def direct_site(call: ast.Call, parents: dict[ast.AST, ast.AST]) -> tuple[ast.FunctionDef, list[ast.With]]:
    """Accept a direct statement in a top-level wrapper with no conditional or earlier exit."""
    statement = parents[call]
    if not isinstance(statement, (ast.Assign, ast.Return, ast.Expr)) or statement.value is not call:
        raise ValueError('Conditional or indirect reconciliation')
    stack = []
    while isinstance(owner := parents[statement], ast.With):
        if any(not isinstance(n, ast.Assign) for n in owner.body[:owner.body.index(statement)]):
            raise ValueError('Unexpected control flow before reconciliation')
        stack.append(owner)
        statement = owner
    if not stack or not isinstance(owner, ast.FunctionDef):
        raise ValueError('Unscoped reconciliation')
    for n in owner.body[:owner.body.index(statement)]:
        if any(isinstance(child, (ast.Return, ast.Raise, ast.Yield, ast.YieldFrom)) for child in ast.walk(n)):
            raise ValueError('Early exit before reconciliation')
    return owner, stack


def check_walk(owner: ast.FunctionDef, wrapper: ast.With, walk: str, model: str, names: Counter[str]) -> None:
    """Check the assumed return slot, or the explicit second-year sale in the profile fixture."""
    before = owner.body[:owner.body.index(wrapper)]
    assignments = [i for i, n in enumerate(before) if isinstance(n, ast.Assign) and len(n.targets) == 1
                   and ast.unparse(n.targets[0]) == walk and run(n.value, model)]
    if names[walk] != 1 or len(assignments) != 1:
        raise ValueError('Missing separate walk')
    if owner.name == 'verify_profile':
        expected = f"assert first_yielding_sale([y.audit['Projection'] for y in {walk}.years]) == 1"
        if names['first_yielding_sale'] != 1 or not any(
                ast.unparse(n) == expected for n in before[assignments[0] + 1:]):
            raise ValueError('Missing independent first yielding sale on the walk')
        return
    output = owner.body[-1]
    if not isinstance(output, ast.Return) or output.value is None:
        raise ValueError('Missing displayed output')
    value = output.value.elts[0] if isinstance(output.value, ast.Tuple) and output.value.elts else output.value
    if ast.unparse(value) != f'{walk}.years' or sum(isinstance(n, ast.Return) for n in ast.walk(owner)) != 1:
        raise ValueError('The displayed years must come from the walk')


def wrapper_sites(source: str, expected: list[tuple[str, str, str]], displayed: dict[str, str]) -> None:
    """Challenge a narrow proposed K5g shape independently of today's unwrapped product.

    Check exact ordered sites per holder, not just a count of with-statements. A named base must
    be a single assignment in that very with-body. Delegations require separate callee coverage.
    """
    tree = ast.parse(source)
    parents = {item: n for n in ast.walk(tree) for item in ast.iter_child_nodes(n)}
    imports = {'cent_run': 'workbook_cent_requests', 'reconcile': 'risk_engine.annual',
               'first_yielding_sale': 'risk_engine.annual',
               'reconcile_current': 'multi_state_native_acceptance', 'h2_undone': '', 'funding_s3': ''}
    nodes = sorted(ast.walk(tree), key=lambda n: (getattr(n, 'lineno', 0), getattr(n, 'col_offset', 0)))
    names = Counter(name for node in nodes for name in bindings(node))
    calls = {'reconcile', 'reconcile_current'}
    seen = []
    wrappers = set()
    for node in nodes:
        if isinstance(node, ast.ImportFrom) and any(a.name in calls and a.asname for a in node.names):
            raise ValueError('Renamed reconciliation')
        for name in set(bindings(node)) & imports.keys():
            if isinstance(node, ast.ImportFrom) and not node.level and node.module == imports[name]:
                if any(a.name == name and not a.asname for a in node.names):
                    continue
            if isinstance(node, ast.Import) and not imports[name] and any(
                    a.name == name and not a.asname for a in node.names):
                continue
            if name == 'reconcile_current' and isinstance(node, ast.FunctionDef):
                continue
            raise ValueError(f'Shadowed or foreign {name}')
        if (isinstance(node, ast.Attribute) and node.attr in calls
                or isinstance(node, ast.Constant) and isinstance(node.value, str) and node.value in calls):
            raise ValueError('Attribute or string reconciliation alias')
        if isinstance(node, ast.Name) and node.id in calls and isinstance(node.ctx, ast.Load):
            parent = parents[node]
            if not isinstance(parent, ast.Call) or parent.func is not node:
                raise ValueError('Indirect reconciliation')
        if isinstance(node, ast.With):
            contexts = [ast.unparse(item.context_expr) for item in node.items]
            if 'cent_run()' in contexts:
                if len(contexts) != 1 or any(isinstance(n, ast.With) and any(
                        ast.unparse(i.context_expr) == 'funding_s3.undone()' for i in n.items)
                        for n in ast.walk(node)):
                    raise ValueError('Mixed wrapper')
                wrappers.add(node)
        if not isinstance(node, ast.Call) or ast.unparse(node.func).split('.')[-1] not in calls:
            continue
        kind = ast.unparse(node.func)
        if kind not in calls or names[kind] != 1 or names['cent_run'] != 1:
            raise ValueError('Unknown reconciliation or wrapper binding')
        owner, stack = direct_site(node, parents)
        chain = [ast.unparse(item.context_expr) for block in reversed(stack) for item in block.items]
        if chain not in (['cent_run()'], ['cent_run()', 'h2_undone.undone()']):
            raise ValueError('Missing or inverted wrapper')
        if len(chain) == 2 and names['h2_undone'] != 1:
            raise ValueError('Unknown H2 binding')
        wrappers.discard(stack[-1])
        seen.append((owner.name, kind, 'h2' if len(chain) == 2 else 'cent'))
        if kind == 'reconcile_current':
            continue
        if len(node.args) != 2 or node.keywords or not isinstance(node.args[0], ast.Name):
            raise ValueError('Unknown reconciliation arguments')
        model, base = node.args[0].id, node.args[1]
        if sum(model in bindings(n) for n in ast.walk(owner)) != 1:
            raise ValueError('Model rebound')
        if isinstance(base, ast.Name):
            values = [n.value for n in stack[0].body if isinstance(n, ast.Assign)
                      and n.lineno < node.lineno and len(n.targets) == 1 and ast.unparse(n.targets[0]) == base.id]
            if len(values) != 1 or names[base.id] != 1:
                raise ValueError('Base assigned outside same wrapper or rebound')
            base = values[0]
        if not run(base, model):
            raise ValueError('Wrong model or unaudited base')
        if owner.name == 'verify_profile' and owner.name not in displayed:
            raise ValueError('The first-sale witness needs its own walk')
        if owner.name in displayed:
            check_walk(owner, stack[-1], displayed[owner.name], model, names)
    if wrappers or not expected or seen != expected or not set(displayed) <= {entry[0] for entry in seen}:
        raise ValueError(f'Reconciliation site drift: {seen}')


Cells = tuple[str, ...]


def site_counts(tree: str, book: str, oracle: dict[str, tuple[str, Cells]],
                rows: list[tuple[str, str, str, str, Cells]], reconciled: int, total: int) -> None:
    """Compare complete case-specific tapes and ordered numeric hex fixtures to an external oracle.

    A caller must separately authenticate raw Mac captures, case definitions and oracle origins.
    These controls exercise the count derivation only. They cannot qualify a release.
    """
    if not re.fullmatch('[a-f0-9]{40}', tree) or not re.fullmatch('[a-f0-9]{64}', book):
        raise ValueError('Malformed identity')
    if len(oracle) != 13:
        raise ValueError('The B1 challenge requires the release base and twelve market cases')
    seen = set()
    for name, revision, artifact, tape, cells in rows:
        if not name.strip() or name in seen or name not in oracle:
            raise ValueError(f'Missing, repeated or substituted case ID {name}')
        if ((tree, book) != (revision, artifact) or not re.fullmatch('[a-f0-9]{64}', tape)
                or not cells or oracle[name] != (tape, cells)):
            raise ValueError(f'Case provenance or parity drift for {name}')
        for cell in cells:
            number = float.fromhex(cell)
            if not math.isfinite(number) or number.hex() != cell:
                raise ValueError(f'Noncanonical evidence for {name}')
        seen.add(name)
    if not seen or seen != oracle.keys() or any(type(n) is not int or n != len(seen) for n in (reconciled, total)):
        raise ValueError('Site requires the exact positive count of distinct verified cases')
