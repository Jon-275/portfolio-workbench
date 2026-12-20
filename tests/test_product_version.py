"""Hold the product version to one source (design K-6, unit K-6a).

P1. ``tools/product_version.PRODUCT_VERSION`` is the release being built, ``1.8.0``, in the
    plain ``MAJOR.MINOR.PATCH`` form, and no other module under ``tools`` defines a constant
    of that name. K-6c and K-6d make the ``Engine_Version`` cell, the candidate's version and
    ``EngineTypes.ENGINE_VERSION`` read it; until then the VBA skeleton keeps its own text,
    counted here so the change is seen when it lands.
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
        self.assertEqual(PRODUCT_VERSION, '1.8.0')
        self.assertRegex(PRODUCT_VERSION, r'^\d+\.\d+\.\d+$')

    def test_no_other_tools_module_defines_it(self) -> None:
        defining = []
        for path in sorted((ROOT / 'tools').rglob('*.py')):
            for node in ast.walk(ast.parse(path.read_text(encoding='utf-8'))):
                if isinstance(node, ast.Assign) and any(
                        isinstance(target, ast.Name) and target.id == 'PRODUCT_VERSION' for target in node.targets):
                    defining.append(path.relative_to(ROOT).as_posix())
        self.assertEqual(defining, ['tools/product_version.py'])

    def test_the_skeleton_still_holds_its_own_text_until_k6d(self) -> None:
        source = (ROOT / 'tools' / 'vba' / 'engine' / 'EngineTypes.bas').read_text(encoding='utf-8')
        found = re.findall(r'Public Const ENGINE_VERSION As String = "([^"]*)"', source)
        self.assertEqual(found, ['1.8.0-skeleton'])
