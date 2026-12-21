"""The census of the product reader's refusals (unit K-6a; design r3/design-k6.md, B7b, scope item 6).

The census covers each raise in ``plan_inputs`` and ``scenario``, both money checks and each call of
``scenario``'s refusal helpers (``_invalid``, ``_integer``, ``_number``). A site is named by
its module, its enclosing function, its kind and the first words of its message, never by
its line. Repeated keys have a source-order suffix to preserve individual coverage.

Each site is mapped in ``tests/reader_refusal_census.json`` to exactly one of:

- ``invalid``: the candidate's ``Inputs!B70 = 0`` (the existing validation formulas);
- ``vba``: a named VBA refusal in ``EngineSheetRead`` or ``EnginePlan_LoadBase``, with its cell;
- ``unreachable``: cannot be reached on the candidate, with the reason;
- ``unmatched``: counted and named until mapped. Unmatched sites fail the gate.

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


def locations() -> dict[str, tuple[str, int, int]]:
    """Keep unambiguous line and column ranges for matching the actual Python traceback."""
    found: list[tuple[str, str, ast.AST]] = []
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
                    found.append((f'{name}:{function}:{kind}:{_words(message)}', name, child))
                elif isinstance(child, ast.Call):
                    target = child.func
                    method = target.id if isinstance(target, ast.Name) else (
                        target.attr if isinstance(target, ast.Attribute) else '')
                    if method in HELPERS or method in ('check_fields', 'refuse_entries_above_cap'):
                        message = child.args[1] if len(child.args) > 1 else None
                        found.append((f'{name}:{function}:{method}:{_words(message)}', name, child))
                visit(child, inner)

        visit(tree, '<module>')
    totals = Counter(key for key, _, _ in found)
    seen: Counter[str] = Counter()
    result = {}
    for key, name, node in found:
        seen[key] += 1
        unique = key if totals[key] == 1 else f'{key} [{seen[key]}]'
        result[unique] = (name, node.lineno, node.col_offset)
    return result


def sites() -> list[str]:
    """Return one key per raise or call, in source order."""
    return list(locations())


def census() -> dict[str, dict[str, str]]:
    """Return the committed census: each site's count, mapping and reason."""
    data = json.loads(CENSUS.read_text(encoding='utf-8'))
    if data['schema'] != 2 or tuple(data['modules']) != MODULES:
        raise ValueError('Unexpected reader census schema or source list.')
    return data['sites']


def tally(mapped: dict[str, dict[str, str]]) -> Counter[str]:
    """Count the census's sites by mapping."""
    return Counter(entry['mapping'] for entry in mapped.values())


def check(book: Path) -> dict[str, int]:
    """Require the complete registry and a Python witness for each reachable site."""
    from reader_refusal_census_cases import PROBES, prove_python

    mapped = census()
    source = sites()
    if len(source) != len(set(source)) or {key: item['count'] for key, item in mapped.items()} != Counter(source):
        raise ValueError('The reader refusal inventory changed.')
    unmatched = [key for key, item in mapped.items() if item['mapping'] not in MAPPINGS - {'unmatched'}]
    if unmatched:
        raise ValueError(f'{len(unmatched)} unmatched reader refusals: {unmatched}')
    witnessed = prove_python(book)
    cases = {case.name: case for case in PROBES}
    if len(cases) != len(PROBES):
        raise ValueError('Duplicate reader probe names.')
    for site, item in mapped.items():
        if item['mapping'] == 'unreachable':
            if not item['reason'].strip() or 'case' in item:
                raise ValueError(f'Unexplained exclusion: {site}')
            continue
        name = item['case']
        if site not in witnessed[name] or item['mapping'] != cases[name].mapping:
            raise ValueError(f'{name} did not prove {site}.')
    return {'sites': len(mapped), **tally(mapped), 'unmatched': 0, 'probes': len(PROBES)}


def run(book: Path, folder: Path) -> dict[str, int]:
    """Strict gate for the product state suite. Partial pilot runs cannot create this receipt."""
    from reader_refusal_census_live import exercise

    counts = check(book)
    exercise(book, folder)
    (folder / 'reader.json').write_text(json.dumps(counts, indent=2) + '\n', encoding='ascii')
    return counts


def collect(book: Path, groups: Sequence[Path]) -> dict[str, int]:
    """Verify a partitioned host run against the same package and Python guards as the serial run."""
    from reader_refusal_census_live import validate_groups

    counts = check(book)
    validate_groups(book, groups)
    return counts


def main(arguments: Sequence[str]) -> int:
    """Print the census, or with ``--write`` keep the committed mappings and add new sites as unmatched."""
    found = Counter(sites())
    if '--write' in arguments:
        kept = census() if CENSUS.exists() else {}
        written = {site: {'count': count, **{key: value for key, value in kept.get(site, {}).items() if key != 'count'}}
                   for site, count in found.items()}
        for entry in written.values():
            entry.setdefault('mapping', 'unmatched')
            entry.setdefault('reason', 'Requires a B7b witness or a specific exclusion.')
        CENSUS.write_text(json.dumps({'schema': 2, 'modules': list(MODULES), 'sites': written}, indent=1,
                                     sort_keys=False) + '\n', encoding='utf-8')
    for site, count in found.items():
        print(count, site)
    mapped = census()
    unmatched = [site for site in found if site not in mapped or mapped[site]['mapping'] == 'unmatched']
    print(f'{len(found)} sites, {dict(tally(mapped))}. Unmatched ({len(unmatched)}): {unmatched}')
    return int(bool(unmatched or set(mapped) != set(found)))


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
