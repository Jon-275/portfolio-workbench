"""Compile base-plan sources with observable numerical call sites for K9-1."""

from __future__ import annotations

import ast
from types import CodeType

# Keep this explicit. A new library call needs a review before the next run.
KNOWN = frozenset({
    'math.ceil', 'math.copysign', 'math.cos', 'math.exp', 'math.expm1', 'math.floor',
    'math.fsum', 'math.isclose', 'math.isfinite', 'math.log', 'math.nextafter',
    'math.pow', 'math.sin', 'math.sqrt', 'math.ulp', 'statistics.median', 'pow', '**',
})
_CONSTANTS = {'math.e', 'math.inf', 'math.nan', 'math.pi', 'math.tau'}
_MODULES = {'math', 'statistics', 'builtins'}
_PROBE = '__fm_probe__'
_PARTIAL = '__fm_partial__'
_POWER = '__fm_power__'


class _Bindings(ast.NodeVisitor):
    """Find imports and shadowed names in a single lexical scope."""

    def __init__(self, filename: str) -> None:
        """Keep each alias local to the block that imported it."""
        self.filename = filename
        self.names: dict[str, str | None] = {}

    def bind(self, key: str, target: str | None = None) -> None:
        """Reject ambiguous rebindings instead of silently losing a library call."""
        if key in (_PROBE, _PARTIAL, _POWER) or self.names.get(key, target) != target:
            raise ValueError(f'{self.filename} ambiguous probe binding {key}')
        self.names[key] = target

    def visit_Import(self, node: ast.Import) -> None:
        """Recognize module aliases."""
        for item in node.names:
            name = item.name.split('.')[0]
            self.bind(item.asname or name, name if name in _MODULES else None)

    def visit_ImportFrom(self, node: ast.ImportFrom) -> None:
        """Classify direct imports, including aliased built-in pow."""
        for item in node.names:
            target = None
            if not node.level and node.module in _MODULES:
                qualified = f'{node.module}.{item.name}'
                if item.name == '*':
                    raise ValueError(f'{self.filename}:{node.lineno} unsupported {qualified}')
                if node.module != 'builtins':
                    if qualified not in KNOWN and qualified not in _CONSTANTS:
                        raise ValueError(f'{self.filename}:{node.lineno} unlisted {qualified}')
                    target = qualified
                elif item.name == 'pow':
                    target = 'pow'
            self.bind(item.asname or item.name, target)

    def visit_Name(self, node: ast.Name) -> None:
        """An assignment can shadow a callable inherited from an enclosing scope."""
        if not isinstance(node.ctx, ast.Load):
            self.bind(node.id)

    def visit_arg(self, node: ast.arg) -> None:
        """Account for local parameters before visiting the function body."""
        self.bind(node.arg)

    def visit_FunctionDef(self, node: ast.FunctionDef | ast.ClassDef | ast.AsyncFunctionDef) -> None:
        """Nested definitions own their own imports."""
        self.bind(node.name)

    visit_ClassDef = visit_AsyncFunctionDef = visit_FunctionDef

    def visit_Lambda(self, node: ast.AST) -> None:
        """Do not leak parameters or comprehension targets into the enclosing function."""

    visit_GeneratorExp = visit_DictComp = visit_ListComp = visit_SetComp = visit_Lambda


class _Calls(ast.NodeTransformer):
    """Route direct calls and first-class function arguments through the same observer."""

    def __init__(self, filename: str) -> None:
        """The injected observer owns rounding and the sqrt exception."""
        self.filename = filename
        self.names: dict[str, str | None] = {'pow': 'pow'}
        self.helpers: set[str] = set()

    def site(self, node: ast.expr) -> str:
        """Use Python's original one-based line and zero-based UTF-8 column."""
        return f'{self.filename}:{node.lineno}:{node.col_offset}'

    def scope(self, body: list[ast.stmt], args: ast.arguments | None = None) -> list[ast.stmt]:
        """Apply local aliases only while rewriting their lexical scope."""
        local = _Bindings(self.filename)
        if args is not None:
            local.visit(args)
        for statement in body:
            local.visit(statement)
        previous = self.names
        self.names = previous | local.names
        result = [self.visit(statement) for statement in body]
        self.names = previous
        return result

    def visit_FunctionDef(self, node: ast.FunctionDef | ast.AsyncFunctionDef | ast.ClassDef) -> ast.stmt:
        """Keep decorators and default arguments in the defining scope."""
        body, node.body = node.body, []
        self.generic_visit(node)
        node.body = self.scope(body, None if isinstance(node, ast.ClassDef) else node.args)
        return node

    visit_AsyncFunctionDef = visit_ClassDef = visit_FunctionDef

    def visit_Lambda(self, node: ast.Lambda) -> ast.expr:
        """Lambda parameters can shadow imports in the body but not the defaults."""
        self.visit(node.args)
        local = _Bindings(self.filename)
        local.visit(node.args)
        previous = self.names
        self.names = previous | local.names
        node.body = self.visit(node.body)
        self.names = previous
        return node

    def visit_ListComp(self, node: ast.ListComp | ast.SetComp | ast.DictComp | ast.GeneratorExp) -> ast.expr:
        """Comprehension targets shadow imports only after their iterable."""
        previous = self.names
        for generator in node.generators:
            generator.iter = self.visit(generator.iter)
            local = _Bindings(self.filename)
            local.visit(generator.target)
            self.names = self.names | local.names
            generator.ifs = [self.visit(condition) for condition in generator.ifs]
        if isinstance(node, ast.DictComp):
            node.key, node.value = self.visit(node.key), self.visit(node.value)
        else:
            node.elt = self.visit(node.elt)
        self.names = previous
        return node

    visit_GeneratorExp = visit_SetComp = visit_DictComp = visit_ListComp

    def target(self, node: ast.expr) -> str | None:
        """Resolve only known imports and the unshadowed built-in."""
        if isinstance(node, ast.Name):
            name = self.names.get(node.id)
            if name in ('math', 'statistics'):
                raise ValueError(f'{self.site(node)} indirect use of {name}')
            return name if name in KNOWN else None
        if isinstance(node, ast.Attribute) and isinstance(node.value, ast.Name):
            module = self.names.get(node.value.id)
            if module == 'builtins' and node.attr == 'pow':
                return 'pow'
            if module in ('math', 'statistics'):
                name = f'{module}.{node.attr}'
                if name not in KNOWN and name not in _CONSTANTS:
                    raise ValueError(f'{self.site(node)} unlisted {name}')
                return name
        return None

    def probe(self, node: ast.expr, name: str, function: ast.expr, args: list[ast.expr] | None = None,
              keywords: list[ast.keyword] | None = None) -> ast.Call:
        """Preserve the original function object and single evaluation of its arguments."""
        fn = ast.Name(_PROBE, ast.Load())
        values = [ast.Constant(self.site(node)), ast.Constant(name), function]
        if args is None:
            self.helpers.add(_PARTIAL)
            values.insert(0, fn)
            fn = ast.Name(_PARTIAL, ast.Load())
        else:
            values.extend(args)
        return ast.copy_location(ast.Call(fn, values, keywords or []), node)

    def visit_Name(self, node: ast.Name | ast.Attribute) -> ast.expr:
        """Observe callbacks such as map(isfinite, values) lazily, on each invocation."""
        name = self.target(node)
        if name in _CONSTANTS:
            return node
        if name is not None:
            if not isinstance(node.ctx, ast.Load):
                raise ValueError(f'{self.site(node)} assignment to {name}')
            return self.probe(node, name, node)
        return self.generic_visit(node)

    visit_Attribute = visit_Name

    def visit_Call(self, node: ast.Call) -> ast.expr:
        """Pass positional, unpacked and keyword arguments through unchanged."""
        name = self.target(node.func)
        if name is None:
            return self.generic_visit(node)
        if name in _CONSTANTS:
            raise ValueError(f'{self.site(node)} unsupported call to {name}')
        return self.probe(node, name, node.func, [self.visit(arg) for arg in node.args],
                          [self.visit(arg) for arg in node.keywords])

    def visit_BinOp(self, node: ast.BinOp) -> ast.expr:
        """Observe ** independently of any shadowed built-in pow."""
        self.generic_visit(node)
        if not isinstance(node.op, ast.Pow):
            return node
        self.helpers.add(_POWER)
        return self.probe(node, '**', ast.Name(_POWER, ast.Load()), [node.left, node.right])

    def visit_AugAssign(self, node: ast.AugAssign) -> ast.stmt:
        """Do not silently skip an in-place power with different dispatch semantics."""
        if isinstance(node.op, ast.Pow):
            raise ValueError(f'{self.filename}:{node.lineno} unsupported **=')
        return self.generic_visit(node)


def transform(source: str, filename: str) -> CodeType:
    """Compile a module for execution with __fm_probe__ in its globals."""
    tree = ast.parse(source, filename)
    calls = _Calls(filename)
    tree.body = calls.scope(tree.body)
    index = int(ast.get_docstring(tree) is not None)
    for statement in tree.body[index:]:
        if not isinstance(statement, ast.ImportFrom) or statement.module != '__future__':
            break
        index += 1
    for alias, module, name in ((_POWER, 'operator', 'pow'), (_PARTIAL, 'functools', 'partial')):
        if alias in calls.helpers:
            tree.body.insert(index, ast.ImportFrom(module, [ast.alias(name, alias)], 0))
    return compile(ast.fix_missing_locations(tree), filename, 'exec', dont_inherit=True)
