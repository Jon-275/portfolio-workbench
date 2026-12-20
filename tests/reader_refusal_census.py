"""The census of the product reader's refusals (unit K-6a; design r3/design-k6.md, B7b, scope item 6).

Every place ``plan_inputs`` and ``scenario`` refuse a plan: each ``raise``, and each call of
``scenario``'s refusal helpers (``_invalid``, ``_integer``, ``_number``). A site is named by
its module, its enclosing function, its kind and the first words of its message, never by
its line, so the census moves only when a refusal is added, removed or reworded.

Each site is mapped in ``tests/reader_refusal_census.json`` to exactly one of:

- ``invalid``: the candidate's ``Inputs!B70 = 0`` (the existing validation formulas);
- ``vba``: a named VBA refusal in ``EngineSheetRead`` or ``EnginePlan_LoadBase``, with its cell;
- ``unreachable``: cannot be reached on the candidate, with the reason;
- ``unmatched``: not mapped yet, counted and named (K-6d maps them with ``EngineSheetRead``).

    python tests/reader_refusal_census.py            prints the census
    python tests/reader_refusal_census.py --write    writes new sites into the JSON as unmatched
"""

from __future__ import annotations

import ast
import json
import sys
from collections import Counter
from collections.abc import Sequence
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MODULES = ('tools/risk_engine/plan_inputs.py', 'tools/risk_engine/scenario.py')
HELPERS = frozenset({'_invalid', '_integer', '_number'})
MAPPINGS = frozenset({'invalid', 'vba', 'unreachable', 'unmatched'})
CENSUS = ROOT / 'tests' / 'reader_refusal_census.json'
WORDS = 8


def _words(node: ast.AST | None) -> str:
    """Return the first words of a message: its literal text, with each formatted part written as ``{}``."""
    if node is None:
        return ''
    if isinstance(node, ast.Constant) and isinstance(node.value, str):
        text = node.value
    elif isinstance(node, ast.JoinedStr):
        text = ''.join(part.value if isinstance(part, ast.Constant) else '{}' for part in node.values)
    elif isinstance(node, ast.BinOp) and isinstance(node.op, ast.Add):
        text = _words(node.left) + _words(node.right)
    else:
        text = '{}'
    return ' '.join(text.split()[:WORDS])


def sites() -> list[str]:
    """Return every refusal site of the reader modules as ``module:function:kind:words``, in source order."""
    found: list[str] = []
    for module in MODULES:
        tree = ast.parse((ROOT / module).read_text(encoding='utf-8'))
        name = Path(module).stem

        def visit(node: ast.AST, function: str) -> None:
            """Record the refusals under ``node``, naming the innermost function."""
            for child in ast.iter_child_nodes(node):
                inner = child.name if isinstance(child, (ast.FunctionDef, ast.AsyncFunctionDef)) else function
                if isinstance(child, ast.Raise) and child.exc is not None:
                    exc = child.exc
                    kind = exc.func.id if isinstance(exc, ast.Call) and isinstance(exc.func, ast.Name) else 'reraise'
                    message = exc.args[0] if isinstance(exc, ast.Call) and exc.args else None
                    found.append(f'{name}:{function}:{kind}:{_words(message)}')
                elif (isinstance(child, ast.Call) and isinstance(child.func, ast.Name) and child.func.id in HELPERS
                      and function not in HELPERS):
                    message = child.args[1] if child.func.id == '_invalid' and len(child.args) > 1 else (
                        child.args[1] if len(child.args) > 1 else None)
                    found.append(f'{name}:{function}:{child.func.id}:{_words(message)}')
                visit(child, inner)

        visit(tree, '<module>')
    return found


def census() -> dict[str, dict[str, str]]:
    """Return the committed census: each site's count, mapping and reason."""
    return json.loads(CENSUS.read_text(encoding='utf-8'))['sites']


def tally(mapped: dict[str, dict[str, str]]) -> Counter[str]:
    """Count the census's sites by mapping."""
    return Counter(entry['mapping'] for entry in mapped.values())


def main(arguments: Sequence[str]) -> int:
    """Print the census, or with ``--write`` keep the committed mappings and add new sites as unmatched."""
    found = Counter(sites())
    if '--write' in arguments:
        kept = census() if CENSUS.exists() else {}
        written = {site: {'count': count, **{key: value for key, value in kept.get(site, {}).items() if key != 'count'}}
                   for site, count in found.items()}
        for entry in written.values():
            entry.setdefault('mapping', 'unmatched')
            entry.setdefault('reason', 'mapped by K-6d with EngineSheetRead')
        CENSUS.write_text(json.dumps({'schema': 1, 'modules': list(MODULES), 'sites': written}, indent=1,
                                     sort_keys=False) + '\n', encoding='utf-8')
    for site, count in found.items():
        print(count, site)
    print(f'{sum(found.values())} refusal sites, {len(found)} distinct')
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
