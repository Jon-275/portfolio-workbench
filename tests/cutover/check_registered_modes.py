"""Focused offline checks for the provisional C0 mode map. Run directly with Python -I -B.

The map reads the workflow with PyYAML, which the jobs' locked requirements do not hold. Where it is absent
the tests are skipped by name.
"""
from __future__ import annotations

from dataclasses import replace
import json
from pathlib import Path
import sys
from unittest import TestCase, main
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[2]
sys.path[:0] = [str(ROOT / 'tools'), str(ROOT / 'tests')]
try:
    from cutover import registered_modes as modes  # noqa: E402
except ModuleNotFoundError as missing:
    if missing.name != 'yaml':
        raise
    NO_YAML = 'PyYAML is not installed (the locked test requirements hold none): run this check on a development host'
else:
    NO_YAML = ''


class Registration(TestCase):
    """Refuse missing definitions instead of treating a generic field list as evidence."""

    def setUp(self) -> None:
        """Skip by name where the workflow cannot be read."""
        if NO_YAML:
            self.skipTest(NO_YAML)

    def test_current_checkout(self) -> None:
        """Map the two actual owners and the complete positive field set."""
        result = modes.registered_modes(ROOT)
        self.assertEqual(json.loads(json.dumps(result, allow_nan=False)), result)
        self.assertEqual(set(result['fields']), set(
            'facts quote policy legal funding table base audit full conversion draws exact words record '
            'written_view walk'.split()))
        self.assertEqual(result['fields']['written_view']['count'], 414)
        self.assertEqual(result['legacy']['paths']['error'], 20702)
        self.assertEqual(result['nightly']['shards'], 62)
        self.assertEqual(len(result['nightly']['kernel_tests']), 3)
        self.assertEqual(result['workflow']['kernel']['job'], 'published_workbook_calc')
        self.assertEqual(result['workflow']['market-paths']['job'], 'engine_base_calc')
        self.assertIn('test_market_path_run.RecordInCalc',
                      result['workflow']['market-paths']['commands'][0]['command'])

    def test_registry_adapter_and_kernel_ownership(self) -> None:
        """The registry hash does not by itself identify a callback or the three methods."""
        suites = modes.nightly.REGISTRY
        for field, altered in (
            ('LEDGER_TESTS', (*modes.nightly.LEDGER_TESTS[:2], 'test_legacy_paths_hint_is_never_a_successful_review')),
            ('REGISTRY', tuple(replace(s, run=modes.nightly.market_pairs) if s.id == 'full' else s for s in suites)),
            ('REGISTRY', tuple(s for s in suites if s.id != 'pairs')),
            ('REGISTRY', tuple(replace(s, known_failures=('broken',)) if s.id == 'kernel' else s for s in suites)),
        ):
            with self.subTest(field=field), patch.object(modes.nightly, field, altered), self.assertRaises(ValueError):
                modes.registered_modes(ROOT)

    def test_no_default_or_shifted_field_schema(self) -> None:
        """Reject missing, generic and re-ordered market fields even when their count is unchanged."""
        for values in ((), modes.fields.FIELDS, modes.fields.STUB_FIELDS, modes.fields.FULL_FIELDS[::-1]):
            with self.subTest(count=len(values)), patch.dict(modes.fields.MARKET_MODES, full=values):
                with self.assertRaises(ValueError):
                    modes.registered_modes(ROOT)
        with patch.dict(modes.fields.MARKET_MODES, paths=modes.fields.FIELDS), self.assertRaises(ValueError):
            modes.registered_modes(ROOT)

    def test_source_controls(self) -> None:
        """Check the active guard, field constants, matrix ownership and live test filters."""
        original = Path.read_text
        for name, before, after in (
            ('test_engine_kernel_parity.py', 'Error 20702: Parity mode paths', 'Error 20703: Parity mode paths'),
            ('test_engine_kernel_parity.py', 'compared = kernel_review.run(self.profile)', 'compared = 4779'),
            ('test_engine_kernel_parity.py', "self.checked_base('base')", "return\n        self.checked_base('base')"),
            ('ParityMarket.bas', 'FULL_FIELDS_DIGEST As String = "', 'FULL_FIELDS_DIGEST As String = "0'),
            ('workbook-checks.yml', 'market-kernel, market-paths, recovery', 'market-kernel, recovery'),
            ('workbook-checks.yml', 'test_market_path_run.RecordInCalc', 'test_market_path_run.MarketContract'),
            ('workbook-checks.yml', '-k ConversionInCalc', '-k Offline'),
        ):
            def changed(path: Path, *args: str, **kwargs: str) -> str:
                """Supply one changed file in memory only."""
                text = original(path, *args, **kwargs)
                if path.name == name:
                    self.assertIn(before, text)
                    return text.replace(before, after)
                return text
            with self.subTest(before=before), patch.object(Path, 'read_text', changed), self.assertRaises(ValueError):
                modes.registered_modes(ROOT)


if __name__ == '__main__':
    main()
