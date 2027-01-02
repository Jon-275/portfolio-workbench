"""Hold the product version to one source (design K-6, unit K-6a).

P1. ``tools/product_version.PRODUCT_VERSION`` is the release being built, ``1.9.0``, in the
    plain ``MAJOR.MINOR.PATCH`` form, and no other module under ``tools`` defines a constant
    of that name. The candidate checks cover document and cell agreement.
"""

from __future__ import annotations

import ast
import re
from pathlib import Path
from unittest import TestCase

from product_version import PRODUCT_VERSION

ROOT = Path(__file__).resolve().parents[1]


class ProductVersionTests(TestCase):
    """P1."""

    def test_the_version_is_the_release_in_plain_form(self) -> None:
        self.assertEqual(PRODUCT_VERSION, '1.9.0')
        self.assertRegex(PRODUCT_VERSION, r'^\d+\.\d+\.\d+$')

    def test_no_other_tools_module_defines_it(self) -> None:
        defining = []
        for path in sorted((ROOT / 'tools').rglob('*.py')):
            for node in ast.walk(ast.parse(path.read_text(encoding='utf-8'))):
                if isinstance(node, ast.Assign) and any(
                        isinstance(target, ast.Name) and target.id == 'PRODUCT_VERSION' for target in node.targets):
                    defining.append(path.relative_to(ROOT).as_posix())
        self.assertEqual(defining, ['tools/product_version.py'])

    def test_the_generated_engine_uses_the_product_version(self) -> None:
        source = (ROOT / 'tools' / 'vba' / 'engine' / 'EngineTypes.bas').read_text(encoding='utf-8')
        found = re.findall(r'Public Const ENGINE_VERSION As String = "([^"]*)"', source)
        self.assertEqual(found, [PRODUCT_VERSION])

    def test_stale_and_duplicate_constants_stop_the_build(self) -> None:
        from product_version import generated_source

        line = f'Public Const ENGINE_VERSION As String = "{PRODUCT_VERSION}"'
        self.assertEqual(generated_source(line.replace(PRODUCT_VERSION, '0.0.1')), line)
        for broken in ('', line + '\n' + line):
            with self.assertRaises(ValueError):
                generated_source(broken)
        from unittest.mock import patch
        import engine_context
        with patch.object(Path, 'read_text', return_value=line.replace(PRODUCT_VERSION, '0.0.1')):
            with self.assertRaises(ValueError):
                engine_context.engine_version()
